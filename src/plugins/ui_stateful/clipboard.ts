import { ClipboardHandler } from "../../clipboard_handlers/abstract_clipboard_handler";
import { convertImageToPng } from "../../components/helpers/convert_image_to_png";
import { cellStyleToCss, cssPropertiesToCss } from "../../components/helpers/css";
import { SELECTION_BORDER_COLOR } from "../../constants";
import {
  applyClipboardHandlersPaste,
  getClipboardDataPositions,
  getPasteTargetFromHandlers,
  selectPastedZone,
} from "../../helpers/clipboard/clipboard_helpers";
import { getMaxFigureSize } from "../../helpers/figures/figure/figure";
import { UuidGenerator } from "../../helpers/uuid";
import { isZoneValid } from "../../helpers/zones";
import { getCurrentVersion } from "../../migrations/data";
import { clipboardHandlersRegistries } from "../../registries/clipboardHandlersRegistries";
import { _t } from "../../translation";
import {
  ClipboardCF,
  ClipboardCopyOptions,
  ClipboardData,
  ClipboardDV,
  ClipboardMIMEType,
  ClipboardOptions,
  ClipboardTable,
  CompactCellHandlerData,
  CompactClipboardCell,
  CompactEvaluatedCell,
  CompactSparse2DArray,
  MinimalClipboardData,
  OSClipboardContent,
  SparseCellHandlerData,
  SpreadsheetClipboardData,
} from "../../types/clipboard";
import { Command, CommandResult, isCoreCommand, LocalCommand } from "../../types/commands";
import { FileStore } from "../../types/files";
import { Format } from "../../types/format";
import {
  Border,
  ClipboardCell,
  Dimension,
  HeaderIndex,
  Maybe,
  Merge,
  Style,
  UID,
  Zone,
} from "../../types/misc";
import { GridRenderingContext } from "../../types/rendering";
import { xmlEscape } from "../../xlsx/helpers/xml_helpers";
import { UIPlugin, UIPluginConfig } from "../ui_plugin";

export const MAX_FILE_SIZE = 5 * 1024 * 1024; // 5 MB

interface InsertDeleteCellsTargets {
  cut: Zone[];
  paste: Zone[];
}

/**
 * Clipboard Plugin
 *
 * This clipboard manages all cut/copy/paste interactions internal to the
 * application, and with the OS clipboard as well.
 */
export class ClipboardPlugin extends UIPlugin {
  static layers = ["Clipboard"] as const;
  static getters = [
    "getClipboardTextAndImageContent",
    "getClipboardId",
    "getClipboardTextContent",
    "isCutOperation",
  ] as const;

  private status: "visible" | "invisible" = "invisible";
  private originSheetId?: UID;
  private copiedData?: MinimalClipboardData;
  private _isCutOperation: boolean = false;
  private clipboardId = UuidGenerator.uuidv4();
  private fileStore?: FileStore;

  constructor(config: UIPluginConfig) {
    super(config);
    this.fileStore = config.external.fileStore;
  }

  // ---------------------------------------------------------------------------
  // Command Handling
  // ---------------------------------------------------------------------------

  allowDispatch(cmd: LocalCommand): CommandResult {
    switch (cmd.type) {
      case "CUT":
        const zones = this.getters.getSelectedZones();
        return this.isCutAllowedOn(zones);
      case "PASTE_FROM_OS_CLIPBOARD": {
        const copiedData = this.convertTextToClipboardData(cmd.clipboardContent.text ?? "");
        const pasteOption = cmd.pasteOption;
        return this.isPasteAllowed(cmd.target, copiedData, { pasteOption, isCutOperation: false });
      }
      case "PASTE": {
        if (!this.copiedData) {
          return CommandResult.EmptyClipboard;
        }
        const pasteOption = cmd.pasteOption;
        return this.isPasteAllowed(cmd.target, this.copiedData, {
          pasteOption: pasteOption,
          isCutOperation: this._isCutOperation,
        });
      }
      case "COPY_PASTE_CELLS_ABOVE": {
        const zones = this.getters.getSelectedZones();
        if (zones.length > 1 || (zones[0].top === 0 && zones[0].bottom === 0)) {
          return CommandResult.InvalidCopyPasteSelection;
        }
        const zone = this.getters.getSelectedZone();
        const copiedData = this.getCopiedDataAbove(zone);
        return this.isPasteAllowed(zones, copiedData, {
          isCutOperation: false,
        });
      }
      case "COPY_PASTE_CELLS_ON_LEFT": {
        const zones = this.getters.getSelectedZones();
        if (zones.length > 1 || (zones[0].left === 0 && zones[0].right === 0)) {
          return CommandResult.InvalidCopyPasteSelection;
        }
        const zone = this.getters.getSelectedZone();
        const copiedData = this.getCopiedDataOnLeft(zone);
        return this.isPasteAllowed(zones, copiedData, {
          isCutOperation: false,
        });
      }
      case "COPY_PASTE_CELLS_ON_ZONE": {
        const zones = this.getters.getSelectedZones();
        if (zones.length > 1) {
          return CommandResult.InvalidCopyPasteSelection;
        }
        const zone = this.getters.getSelectedZone();
        const copiedData = this.getCopiedDataOnLeft(zone);
        return this.isPasteAllowed(zones, copiedData, {
          isCutOperation: false,
        });
      }
      case "INSERT_CELL": {
        const { cut, paste } = this.getInsertCellsTargets(cmd.zone, cmd.shiftDimension);
        const copiedData = this.copy(cut, "shiftCells");
        return this.isPasteAllowed(paste, copiedData, { isCutOperation: true });
      }
      case "DELETE_CELL": {
        const { cut, paste } = this.getDeleteCellsTargets(cmd.zone, cmd.shiftDimension);
        const copiedData = this.copy(cut, "shiftCells");
        return this.isPasteAllowed(paste, copiedData, { isCutOperation: true });
      }
    }
    return CommandResult.Success;
  }

  handle(cmd: Command) {
    switch (cmd.type) {
      case "COPY":
      case "CUT":
        const zones = this.getters.getSelectedZones();
        this.status = "visible";
        this.originSheetId = this.getters.getActiveSheetId();
        this._isCutOperation = cmd.type === "CUT";
        this.copiedData = this.copy(zones);
        break;
      case "PASTE_FROM_OS_CLIPBOARD": {
        this._isCutOperation = false;

        let contentToPaste = cmd.clipboardContent;

        // Only paste the spreadsheet data in the clipboard if the versions match
        if (contentToPaste.data?.version !== getCurrentVersion()) {
          contentToPaste = { ...contentToPaste };
          delete contentToPaste.data;
        }

        // TODO: support multiple image import
        if (contentToPaste.imageData) {
          const sheetId = this.getters.getActiveSheetId();
          const figureId = UuidGenerator.uuidv4();
          const definition = contentToPaste.imageData;

          const size = getMaxFigureSize(this.getters, definition.size);
          this.dispatch("CREATE_IMAGE", {
            definition,
            size,
            col: cmd.target[0].left,
            row: cmd.target[0].top,
            offset: { x: 0, y: 0 },
            sheetId,
            figureId,
          });
        }
        if (contentToPaste.data) {
          this.copiedData = contentToPaste.data;
        } else {
          this.copiedData = this.convertTextToClipboardData(contentToPaste.text ?? "");
        }
        const pasteOption = cmd.pasteOption;
        this.paste(cmd.target, this.copiedData, {
          pasteOption,
          selectTarget: true,
          isCutOperation: false,
        });
        this.status = "invisible";
        this.copiedData = undefined;
        break;
      }
      case "PASTE": {
        const pasteOption = cmd.pasteOption;
        this.paste(cmd.target, this.copiedData, {
          pasteOption,
          selectTarget: true,
          isCutOperation: this._isCutOperation,
        });
        this.status = "invisible";
        if (this._isCutOperation) {
          this.copiedData = undefined;
          this._isCutOperation = false;
        }
        break;
      }
      case "COPY_PASTE_CELLS_ABOVE":
        {
          const zone = this.getters.getSelectedZone();
          this.originSheetId = this.getters.getActiveSheetId();
          const copiedData = this.getCopiedDataAbove(zone);
          this.paste([zone], copiedData, {
            isCutOperation: false,
            selectTarget: true,
          });
        }
        break;
      case "COPY_PASTE_CELLS_ON_LEFT":
        {
          const zone = this.getters.getSelectedZone();
          this.originSheetId = this.getters.getActiveSheetId();
          const copiedData = this.getCopiedDataOnLeft(zone);
          this.paste([zone], copiedData, {
            isCutOperation: false,
            selectTarget: true,
          });
        }
        break;
      case "COPY_PASTE_CELLS_ON_ZONE":
        {
          const zone = this.getters.getSelectedZone();
          this.originSheetId = this.getters.getActiveSheetId();
          const copiedData = this.getCopiedDataAboveOnLeft(zone);
          this.paste([zone], copiedData, {
            isCutOperation: false,
            selectTarget: true,
          });
        }
        break;
      case "CLEAN_CLIPBOARD_HIGHLIGHT":
        this.status = "invisible";
        break;
      case "DELETE_CELL": {
        const { cut, paste } = this.getDeleteCellsTargets(cmd.zone, cmd.shiftDimension);
        if (!isZoneValid(cut[0])) {
          this.dispatch("CLEAR_CELLS", {
            target: [cmd.zone],
            sheetId: this.getters.getActiveSheetId(),
          });
          break;
        }
        const copiedData = this.copy(cut, "shiftCells");
        this.paste(paste, copiedData, { isCutOperation: true });
        break;
      }
      case "INSERT_CELL": {
        const { cut, paste } = this.getInsertCellsTargets(cmd.zone, cmd.shiftDimension);
        const copiedData = this.copy(cut, "shiftCells");
        this.paste(paste, copiedData, { isCutOperation: true });
        break;
      }
      case "ADD_COLUMNS_ROWS": {
        this.status = "invisible";

        // If we add a col/row inside or before the cut area, we invalidate the clipboard
        if (!this._isCutOperation || cmd.sheetId !== this.copiedData?.sheetId) {
          return;
        }
        const isClipboardDirty = this.isColRowDirtyingClipboard(
          cmd.position === "before" ? cmd.base : cmd.base + 1,
          cmd.dimension
        );
        if (isClipboardDirty) {
          this.copiedData = undefined;
        }
        break;
      }
      case "REMOVE_COLUMNS_ROWS": {
        this.status = "invisible";

        // If we remove a col/row inside or before the cut area, we invalidate the clipboard
        if (!this._isCutOperation || cmd.sheetId !== this.copiedData?.sheetId) {
          return;
        }
        for (const el of cmd.elements) {
          const isClipboardDirty = this.isColRowDirtyingClipboard(el, cmd.dimension);
          if (isClipboardDirty) {
            this.copiedData = undefined;
            break;
          }
        }
        this.status = "invisible";
        break;
      }
      case "REPEAT_PASTE": {
        this.paste(cmd.target, this.copiedData, {
          isCutOperation: false,
          pasteOption: cmd.pasteOption,
          selectTarget: true,
        });
        break;
      }
      case "DELETE_SHEET":
        if (!this._isCutOperation) {
          return;
        }
        if (this.originSheetId === cmd.sheetId) {
          this.copiedData = undefined;
          this.status = "invisible";
        }
        break;
      default:
        if (isCoreCommand(cmd)) {
          this.status = "invisible";
        }
    }
  }

  private getCopiedDataAbove(zone: Zone) {
    const multipleRowsInSelection = zone.top !== zone.bottom;
    const copyTarget = {
      ...zone,
      bottom: multipleRowsInSelection ? zone.top : zone.top - 1,
      top: multipleRowsInSelection ? zone.top : zone.top - 1,
    };
    return this.copy([copyTarget]);
  }

  private getCopiedDataOnLeft(zone: Zone) {
    const multipleColsInSelection = zone.left !== zone.right;
    const copyTarget = {
      ...zone,
      right: multipleColsInSelection ? zone.left : zone.left - 1,
      left: multipleColsInSelection ? zone.left : zone.left - 1,
    };
    return this.copy([copyTarget]);
  }

  private getCopiedDataAboveOnLeft(zone: Zone) {
    const copyTarget = {
      ...zone,
      right: zone.left,
      bottom: zone.top,
    };
    return this.copy([copyTarget]);
  }

  private convertTextToClipboardData(clipboardData: string): {} {
    const handlers = this.selectClipboardHandlers({ figureId: true }).concat(
      this.selectClipboardHandlers({})
    );
    const copiedData = {};
    for (const { handlerName, handler } of handlers) {
      const data = handler.convertTextToClipboardData(clipboardData);
      copiedData[handlerName] = data;
      const minimalKeys = ["figureId"];
      for (const key of minimalKeys) {
        if (data && key in data) {
          copiedData[key] = data[key];
        }
      }
    }
    return copiedData;
  }

  private selectClipboardHandlers(data: {}): {
    handlerName: string;
    handler: ClipboardHandler<any>;
  }[] {
    if ("figureId" in data) {
      return clipboardHandlersRegistries.figureHandlers.getKeys().map((handlerName) => {
        const Handler = clipboardHandlersRegistries.figureHandlers.get(handlerName);
        return { handlerName, handler: new Handler(this.getters, this.dispatch) };
      });
    }
    const cellEntries = clipboardHandlersRegistries.cellHandlers.getKeys().map((handlerName) => {
      const Handler = clipboardHandlersRegistries.cellHandlers.get(handlerName);
      return {
        handlerName,
        handler: new Handler(this.getters, this.dispatch) as ClipboardHandler<any>,
      };
    });
    const sheetEntries = clipboardHandlersRegistries.sheetHandlers.getKeys().map((handlerName) => {
      const Handler = clipboardHandlersRegistries.sheetHandlers.get(handlerName);
      return { handlerName, handler: new Handler(this.getters, this.dispatch) };
    });
    return [...cellEntries, ...sheetEntries];
  }

  private isCutAllowedOn(zones: Zone[]) {
    const clipboardData = this.getClipboardData(zones);
    for (const { handler } of this.selectClipboardHandlers(clipboardData)) {
      const result = handler.isCutAllowed(clipboardData);
      if (result !== CommandResult.Success) {
        return result;
      }
    }
    return CommandResult.Success;
  }

  private isPasteAllowed(target: Zone[], copiedData: {}, options: ClipboardOptions) {
    for (const { handlerName, handler } of this.selectClipboardHandlers(copiedData)) {
      const handlerData = copiedData[handlerName];
      if (!handlerData) {
        continue;
      }
      const result = handler.isPasteAllowed(this.getters.getActiveSheetId(), target, handlerData, {
        ...options,
      });
      if (result !== CommandResult.Success) {
        return result;
      }
    }
    return CommandResult.Success;
  }

  private isColRowDirtyingClipboard(position: HeaderIndex, dimension: Dimension): boolean {
    if (!this.copiedData || !this.copiedData.zones) {
      return false;
    }
    const zones = this.copiedData.zones as Zone[];
    for (const zone of zones) {
      if (dimension === "COL" && position <= zone.right) {
        return true;
      }
      if (dimension === "ROW" && position <= zone.bottom) {
        return true;
      }
    }
    return false;
  }

  private copy(zones: Zone[], mode: ClipboardCopyOptions = "copyPaste"): MinimalClipboardData {
    const copiedData = {};
    const clipboardData = this.getClipboardData(zones);
    for (const { handlerName, handler } of this.selectClipboardHandlers(clipboardData)) {
      const data = handler.copy(clipboardData, this._isCutOperation, mode);
      copiedData[handlerName] = data;
    }
    if ("sheetId" in clipboardData) {
      copiedData["sheetId"] = clipboardData.sheetId;
    }
    if ("figureId" in clipboardData) {
      copiedData["figureId"] = clipboardData.figureId;
    }
    return copiedData;
  }

  private paste(
    zones: Zone[],
    copiedData: MinimalClipboardData | undefined,
    options: ClipboardOptions
  ) {
    if (!copiedData) {
      return;
    }
    const sheetId = this.getters.getActiveSheetId();
    const handlers = this.selectClipboardHandlers(copiedData);
    const { target, zone, selectedZones } = getPasteTargetFromHandlers(
      sheetId,
      zones,
      copiedData,
      handlers,
      options
    );
    if (zone !== undefined) {
      this.addMissingDimensions(
        sheetId,
        zone.right - zone.left + 1,
        zone.bottom - zone.top + 1,
        zone.left,
        zone.top
      );
    }
    applyClipboardHandlersPaste(handlers, copiedData, target, {
      ...options,
      originSheetId: copiedData.sheetId,
      originZones: copiedData.zones as Zone[],
    });
    if (!options?.selectTarget) {
      return;
    }
    selectPastedZone(this.selection, zones, selectedZones);
  }

  /**
   * Add columns and/or rows to ensure that col + width and row + height are still
   * in the sheet
   */
  private addMissingDimensions(
    sheetId: UID,
    width: number,
    height: number,
    col: number,
    row: number
  ) {
    const missingRows = height + row - this.getters.getNumberRows(sheetId);
    if (missingRows > 0) {
      this.dispatch("ADD_COLUMNS_ROWS", {
        dimension: "ROW",
        base: this.getters.getNumberRows(sheetId) - 1,
        sheetId,
        sheetName: this.getters.getSheetName(sheetId),
        quantity: missingRows,
        position: "after",
      });
    }
    const missingCols = width + col - this.getters.getNumberCols(sheetId);
    if (missingCols > 0) {
      this.dispatch("ADD_COLUMNS_ROWS", {
        dimension: "COL",
        base: this.getters.getNumberCols(sheetId) - 1,
        sheetId,
        sheetName: this.getters.getSheetName(sheetId),
        quantity: missingCols,
        position: "after",
      });
    }
  }

  // ---------------------------------------------------------------------------
  // Getters
  // ---------------------------------------------------------------------------

  /**
   * Format the current clipboard to a string suitable for being pasted in other
   * programs.
   *
   * - add a tab character between each consecutive cells
   * - add a newline character between each line
   *
   * Note that it returns \t if the clipboard is empty. This is necessary for the
   * clipboard copy event to add it as data, otherwise an empty string is not
   * considered as a copy content.
   */
  getClipboardTextContent(): string {
    return this.getPlainTextContent();
  }

  getClipboardId(): string {
    return this.clipboardId;
  }

  async getClipboardTextAndImageContent(): Promise<OSClipboardContent> {
    const file = await this.getImageContent();
    const mime = file?.type;
    const content: OSClipboardContent = {
      [ClipboardMIMEType.PlainText]: "",
      [ClipboardMIMEType.Html]: "",
    };
    try {
      content[ClipboardMIMEType.PlainText] = this.getPlainTextContent();
      content[ClipboardMIMEType.Html] = await this.getHTMLContent();
    } catch (error) {
      this.ui.notifyUI({
        type: "danger",
        text: "Your selection was too large for the browser to copy it.\nPlease select a smaller zone.",
        sticky: true,
      });
    }
    if (mime && file) {
      content[mime] = file;
    }
    return content;
  }

  private getSheetData(): SpreadsheetClipboardData {
    const data: SpreadsheetClipboardData = {
      version: getCurrentVersion(),
    };
    if (this.copiedData && "figureId" in this.copiedData) {
      return data;
    }
    return {
      ...data,
      ...compactData(this.copiedData || {}),
    };
  }

  private getPlainTextContent(): string {
    const cells = this.copiedData?.cell as ClipboardCell[][] | undefined;
    if (!cells) {
      return "\t";
    }
    return (
      cells
        .map((row) => {
          return row
            .map((c) =>
              this.getters.shouldShowFormulas() && c?.compiledFormula
                ? c.compiledFormula.toFormulaString(this.getters)
                : c.evaluatedCell?.formattedValue || ""
            )
            .join("\t");
        })
        .join("\n") || "\t"
    );
  }

  private async getHTMLContent(): Promise<string> {
    let innerHTML: string = "";
    const cells = this.copiedData?.cell as ClipboardCell[][] | undefined;
    if (!cells) {
      if (this.copiedData?.figureId) {
        const figureId = this.copiedData.figureId;
        const figureSheetId = this.getters.getFigureSheetId(figureId)!;
        const figure = this.getters.getFigure(figureSheetId, figureId)!;
        if (figure.tag === "image") {
          innerHTML = await this.craftImageHTML(figureId);
        } else {
          innerHTML = "\t";
        }
      } else {
        innerHTML = "\t";
      }
    } else if (cells.length === 1 && cells[0].length === 1) {
      const zone = (this.copiedData!.zones as Zone[])[0];
      const pos = {
        sheetId: this.copiedData!.sheetId!,
        col: zone.left,
        row: zone.top,
      };
      innerHTML = `${this.getters.getCellText(pos)}`;
    } else if (!cells[0][0]) {
      return "";
    } else {
      const originZone = (this.copiedData!.zones as Zone[])[0];
      const originSheetId = this.copiedData!.sheetId!;
      let htmlTable = `<table border="1" style="border-collapse:collapse">`;
      for (const [r, row] of cells.entries()) {
        htmlTable += "<tr>";
        for (const [c, cell] of row.entries()) {
          if (!cell) {
            continue;
          }
          const position = {
            sheetId: originSheetId,
            col: originZone.left + c,
            row: originZone.top + r,
          };
          const cssStyle = cssPropertiesToCss(
            cellStyleToCss(this.getters.getCellComputedStyle(position))
          );
          const cellText = this.getters.getCellText(position);
          htmlTable += `<td style=\"${cssStyle}\">` + xmlEscape(cellText) + "</td>";
        }
        htmlTable += "</tr>";
      }
      htmlTable += "</table>";
      innerHTML = htmlTable;
    }
    const serializedData = JSON.stringify(this.getSheetData());
    return `<div data-osheet-clipboard-id='${this.clipboardId}' data-osheet-clipboard='${xmlEscape(
      serializedData
    )}'>${innerHTML}</div>`;
  }

  private readFileAsDataURL(blob: Blob) {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.readAsDataURL(blob);
    });
  }

  private async craftImageHTML(figureId: UID): Promise<string> {
    if (!this.fileStore) {
      return "\t";
    }
    const imageUrl = this.getters.getImage(figureId).path;
    const file = (await this.fileStore?.getFile(imageUrl)) || null;

    if (file) {
      const imageUrl = (await this.readFileAsDataURL(file)) as string;
      return `<img src="${xmlEscape(imageUrl)}" />`;
    } else {
      return "\t";
    }
  }

  private async getImageContent(): Promise<File | undefined> {
    const figureId = this.copiedData?.figureId;
    if (!figureId) {
      return;
    }

    const figureSheetId = this.getters.getFigureSheetId(figureId)!;
    const figure = this.getters.getFigure(figureSheetId, figureId)!;
    let file: File | Blob | null | undefined;
    if (figure.tag === "image") {
      if (!this.fileStore) {
        return;
      }
      const imageUrl = this.getters.getImage(figureId).path;
      file = await this.fileStore?.getFile(imageUrl);

      // we can only write on image/png format in the clipboard
      // So we convert the image to png if it's not already
      if (file.type !== "image/png") {
        if (file.size > MAX_FILE_SIZE) {
          this.ui.notifyUI({
            text: _t(
              "The file you are trying to copy is too large (>%sMB).\nIt will not be added to your OS clipboard.\nYou can download it directly instead.",
              Math.round(MAX_FILE_SIZE / (1024 * 1024))
            ),
            sticky: false,
            type: "warning",
          });
          return undefined;
        }
        file = await convertImageToPng(imageUrl);
      }
    }
    if (!file) {
      return undefined;
    } else {
      return file instanceof File ? file : new File([file], "image.png", { type: "image/png" });
    }
  }

  isCutOperation(): boolean {
    return this._isCutOperation ?? false;
  }

  // ---------------------------------------------------------------------------
  // Private methods
  // ---------------------------------------------------------------------------

  private getDeleteCellsTargets(zone: Zone, dimension: Dimension): InsertDeleteCellsTargets {
    const sheetId = this.getters.getActiveSheetId();
    let cut: Zone;
    if (dimension === "COL") {
      cut = {
        ...zone,
        left: zone.right + 1,
        right: this.getters.getNumberCols(sheetId) - 1,
      };
    } else {
      cut = {
        ...zone,
        top: zone.bottom + 1,
        bottom: this.getters.getNumberRows(sheetId) - 1,
      };
    }
    return { cut: [cut], paste: [zone] };
  }

  private getInsertCellsTargets(zone: Zone, dimension: Dimension): InsertDeleteCellsTargets {
    const sheetId = this.getters.getActiveSheetId();
    let cut: Zone;
    let paste: Zone;
    if (dimension === "COL") {
      cut = {
        ...zone,
        right: this.getters.getNumberCols(sheetId) - 1,
      };
      paste = {
        ...zone,
        left: zone.right + 1,
        right: zone.right + 1,
      };
    } else {
      cut = {
        ...zone,
        bottom: this.getters.getNumberRows(sheetId) - 1,
      };
      paste = { ...zone, top: zone.bottom + 1, bottom: this.getters.getNumberRows(sheetId) - 1 };
    }
    return { cut: [cut], paste: [paste] };
  }

  private getClipboardData(zones: Zone[]): ClipboardData {
    const sheetId = this.getters.getActiveSheetId();
    const selectedFigureId = this.getters.getSelectedFigureId();
    if (selectedFigureId) {
      return { figureId: selectedFigureId, sheetId };
    }
    const data = getClipboardDataPositions(sheetId, zones);
    if (!this._isCutOperation) {
      data.rowsIndexes = data.rowsIndexes.filter((r) => !this.getters.isRowFiltered(sheetId, r));
    }
    return data;
  }

  // ---------------------------------------------------------------------------
  // Grid rendering
  // ---------------------------------------------------------------------------

  drawLayer(renderingContext: GridRenderingContext) {
    if (this.status !== "visible" || !this.copiedData) {
      return;
    }
    const { sheetId: copiedSheetId, zones } = this.copiedData;
    const { ctx, thinLineWidth, viewports, sheetId } = renderingContext;
    if (sheetId !== copiedSheetId || !zones || !(zones as Zone[]).length) {
      return;
    }
    ctx.setLineDash([8, 5]);
    ctx.strokeStyle = SELECTION_BORDER_COLOR;
    ctx.lineWidth = 3.3 * thinLineWidth;
    for (const zone of zones as Zone[]) {
      const { x, y, width, height } = viewports.getVisibleRect(sheetId, zone);
      if (width > 0 && height > 0) {
        ctx.strokeRect(x, y, width, height);
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Clipboard data compaction helpers
// ---------------------------------------------------------------------------

/** Sparse 2D array field descriptors for each handler */
const SPARSE_FIELDS: Record<string, { isNonEmpty: (v: SparseCellHandlerData) => boolean }> = {
  border: { isNonEmpty: (v: Border | null) => v !== null },
  merge: { isNonEmpty: (v: Maybe<Merge>) => v !== undefined },
  conditionalFormat: { isNonEmpty: (v: ClipboardCF) => (v?.rules?.length ?? 0) > 0 },
  dataValidation: { isNonEmpty: (v: ClipboardDV) => v?.rule !== undefined },
  table: { isNonEmpty: (v: ClipboardTable) => v !== null },
};

/**
 * Create a compact version of clipboard data for HTML serialization.
 *
 * This method:
 * - Strips heavy/redundant fields from cell handler data
 * - Converts sparse 2D arrays to compact representations (borders, merges, etc.)
 */

function compactData(copiedData: MinimalClipboardData) {
  const result: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(copiedData)) {
    if (value === undefined) {
      continue;
    }
    result[key] = compactHandlerData(key, value);
  }
  return result;
}

function compactHandlerData(handlerName: string, data: unknown) {
  if (handlerName === "cell") {
    return compactCellData(data as ClipboardCell[][]);
  }
  const sparseDescriptor = SPARSE_FIELDS[handlerName];
  if (sparseDescriptor) {
    return compactSparse2DArray(data as SparseCellHandlerData[][], sparseDescriptor.isNonEmpty);
  }
  return data;
}

/**
 * Strip evaluatedCell.formattedValue, position, and compiledFormula from cells —
 * they are only needed in-memory. compiledFormula is a large object (tokens,
 * rangeDependencies, …) that can be reconstructed via the Unsquisher from the
 * squished `content` field on paste.
 *
 * Additionally:
 * - evaluatedCell.value is stripped for plain literal cells (non-formula, non-squished)
 *   because the value can be reconstructed from the content string on paste.
 * - evaluatedCell.format is stripped when identical to the cell's own format field (redundant).
 * - style and format values are deduplicated: the cell stores an integer index into
 *   a shared table instead of repeating the full object/string for every cell.
 */
function compactCellData(cells: ClipboardCell[][]): CompactCellHandlerData {
  // Build deduplication tables for style and format.
  const styleTable: Style[] = [];
  const formatTable: Format[] = [];

  const styleIndex = (style: Style): number => {
    const stringifiedStyle = JSON.stringify(style);
    const idx = styleTable.findIndex((s) => JSON.stringify(s) === stringifiedStyle);
    if (idx !== -1) {
      return idx;
    }
    styleTable.push(style);
    return styleTable.length - 1;
  };

  const formatIndex = (format: Format): number => {
    const idx = formatTable.indexOf(format);
    if (idx !== -1) {
      return idx;
    }
    formatTable.push(format);
    return formatTable.length - 1;
  };

  const compactedCells: (CompactClipboardCell | null)[][] = cells.map((row) =>
    row.map((cell) => {
      if (!cell) {
        return null;
      }
      const { formattedValue, format: ecFormat, ...ecRest } = cell.evaluatedCell;
      const { compiledFormula, style, format, ...rest } = cell;

      // evaluatedCell.value: drop for plain literal cells (non-formula, non-squished).
      // These are cells whose content is a plain string not starting with "=".
      const isPlainLiteral = typeof cell.content === "string" && !cell.content.startsWith("=");
      const evaluatedCell: CompactEvaluatedCell = isPlainLiteral ? {} : { ...ecRest };

      // evaluatedCell.format: drop when identical to the cell's own format (redundant).
      if (ecFormat !== undefined && ecFormat !== format) {
        evaluatedCell.format = ecFormat;
      }

      const result: CompactClipboardCell = { ...rest, evaluatedCell };

      // Deduplicate style and format.
      if (style !== undefined && style !== null) {
        result.styleIdx = styleIndex(style);
      }
      if (format !== undefined) {
        result.formatIdx = formatIndex(format);
      }

      return result;
    })
  );

  return { cells: compactedCells, styleTable, formatTable };
}

/**
 * Replace a 2D array with a compact { rows, cols, items } object
 * that only stores non-empty entries.
 */
function compactSparse2DArray<T extends SparseCellHandlerData>(
  array2D: T[][],
  isNonEmpty: (entry: T) => boolean
): CompactSparse2DArray<T> {
  if (!array2D?.length) {
    return { rows: 0, cols: 0, items: [] };
  }
  const rows = array2D.length;
  const cols = array2D[0]?.length ?? 0;
  const items: { r: number; c: number; v: T }[] = [];
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < array2D[r].length; c++) {
      if (isNonEmpty(array2D[r][c])) {
        items.push({ r, c, v: array2D[r][c] });
      }
    }
  }
  return { rows, cols, items };
}
