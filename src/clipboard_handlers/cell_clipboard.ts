import { getPasteZones } from "../helpers/clipboard/clipboard_helpers";
import { formatValue } from "../helpers/format/format";
import { canonicalizeNumberValue } from "../helpers/locale";
import { deepEquals } from "../helpers/misc";
import { createPivotFormula } from "../helpers/pivot/pivot_helpers";
import { isZoneInside } from "../helpers/zones";
import {
  ClipboardCellData,
  ClipboardCopyOptions,
  ClipboardOptions,
  ClipboardPasteTarget,
} from "../types/clipboard";
import { CommandResult } from "../types/commands";
import { CellPosition, ClipboardCell, HeaderIndex, UID, Zone } from "../types/misc";
import { AbstractCellClipboardHandler } from "./abstract_cell_clipboard_handler";

export class CellClipboardHandler extends AbstractCellClipboardHandler<ClipboardCell> {
  isCutAllowed(data: ClipboardCellData) {
    if (data.zones.length !== 1) {
      return CommandResult.WrongCutSelection;
    }
    return CommandResult.Success;
  }

  copy(
    data: ClipboardCellData,
    isCutOperation: boolean,
    mode: ClipboardCopyOptions = "copyPaste"
  ): ClipboardCell[][] | undefined {
    const sheetId = data.sheetId;
    const { rowsIndexes, columnsIndexes } = data;
    const clippedCells: ClipboardCell[][] = [];
    const isCopyingOneCell = rowsIndexes.length === 1 && columnsIndexes.length === 1;
    for (const row of rowsIndexes) {
      const cellsInRow: ClipboardCell[] = [];
      for (const col of columnsIndexes) {
        const position = { col, row, sheetId };
        let cell = this.getters.getCell(position);
        const evaluatedCell = this.getters.getEvaluatedCell(position);
        const pivotId = this.getters.getPivotIdFromPosition(position);
        const spreader = this.getters.getArrayFormulaSpreadingOn(position);
        if (mode !== "shiftCells" && pivotId && spreader) {
          const pivotZone = this.getters.getSpreadZone(spreader);
          if (
            (!deepEquals(spreader, position) || !isCopyingOneCell) &&
            pivotZone &&
            !data.zones.some((z) => isZoneInside(pivotZone, z))
          ) {
            const pivotCell = this.getters.getPivotCellFromPosition(position);
            const formulaPivotId = this.getters.getPivotFormulaId(pivotId);
            const pivotFormula = createPivotFormula(formulaPivotId, pivotCell);
            cell = {
              id: cell?.id ?? 0,
              style: cell?.style,
              format: cell?.format,
              content: pivotFormula,
              isFormula: false,
              parsedValue: evaluatedCell.value,
            };
          }
        } else if (mode !== "shiftCells") {
          if (spreader && !deepEquals(spreader, position)) {
            const isSpreaderCopied =
              rowsIndexes.includes(spreader.row) && columnsIndexes.includes(spreader.col);
            const content = isSpreaderCopied
              ? ""
              : formatValue(evaluatedCell.value, { locale: this.getters.getLocale() });
            cell = {
              id: cell?.id ?? 0,
              style: cell?.style,
              format: evaluatedCell.format,
              content,
              isFormula: false,
              parsedValue: evaluatedCell.value,
            };
          }
        }
        cellsInRow.push({
          content: !cell?.isFormula
            ? cell?.content ?? ""
            : cell.compiledFormula.toFormulaString(this.getters),
          style: cell?.style,
          format: cell?.format,
          compiledFormula: cell?.isFormula ? cell?.compiledFormula : undefined,
          evaluatedCell: {
            value: evaluatedCell.value,
            format: evaluatedCell.format,
            formattedValue: evaluatedCell.formattedValue,
          },
        });
      }
      clippedCells.push(cellsInRow);
    }

    return clippedCells;
  }

  isPasteAllowed(
    sheetId: UID,
    target: Zone[],
    content: ClipboardCell[][],
    clipboardOptions: ClipboardOptions
  ): CommandResult {
    if (clipboardOptions?.isCutOperation && clipboardOptions?.pasteOption !== undefined) {
      // cannot paste only format or only value if the previous operation is a CUT
      return CommandResult.WrongPasteOption;
    }
    if (target.length > 1) {
      // cannot paste if we have a clipped zone larger than a cell and multiple
      // zones selected
      if (content.length > 1 || content[0].length > 1) {
        return CommandResult.WrongPasteSelection;
      }
    }
    const clipboardHeight = content.length;
    const clipboardWidth = content[0].length;
    for (const zone of getPasteZones(target, content)) {
      if (this.getters.doesIntersectMerge(sheetId, zone)) {
        if (
          target.length > 1 ||
          !this.getters.isSingleCellOrMerge(sheetId, target[0]) ||
          clipboardHeight * clipboardWidth !== 1
        ) {
          return CommandResult.WillRemoveExistingMerge;
        }
      }
    }
    return CommandResult.Success;
  }

  /**
   * Paste the clipboard content in the given target
   */
  paste(target: ClipboardPasteTarget, content: ClipboardCell[][], options: ClipboardOptions) {
    const zones = target.zones;
    const sheetId = target.sheetId;
    if (!options.isCutOperation) {
      this.pasteFromCopy(sheetId, zones, content, options);
    } else {
      this.pasteFromCut(sheetId, zones, content, options);
    }
  }

  getPasteTarget(
    sheetId: UID,
    target: Zone[],
    content: ClipboardCell[][],
    options?: ClipboardOptions
  ): ClipboardPasteTarget {
    const width = content[0].length;
    const height = content.length;
    if (options?.isCutOperation) {
      return {
        sheetId,
        zones: [
          {
            left: target[0].left,
            top: target[0].top,
            right: target[0].left + width - 1,
            bottom: target[0].top + height - 1,
          },
        ],
      };
    }
    if (width === 1 && height === 1) {
      return { zones: [], sheetId };
    }
    return { sheetId, zones: getPasteZones(target, content) };
  }

  private pasteFromCut(
    sheetId: UID,
    target: Zone[],
    content: ClipboardCell[][],
    options: ClipboardOptions
  ) {
    this.clearClippedZones(options);
    const selection = target[0];
    this.pasteZone(sheetId, selection.left, selection.top, content, options);
  }

  /**
   * Clear the clipped zones: remove the cells and clear the formatting
   */
  private clearClippedZones(options: ClipboardOptions) {
    if (options.originSheetId && options.originZones) {
      this.dispatch("CLEAR_CELLS", {
        sheetId: options.originSheetId,
        target: options.originZones,
      });
      this.dispatch("CLEAR_FORMATTING", {
        sheetId: options.originSheetId,
        target: options.originZones,
      });
    }
  }

  pasteZone(
    sheetId: UID,
    col: HeaderIndex,
    row: HeaderIndex,
    cells: ClipboardCell[][],
    clipboardOptions?: ClipboardOptions
  ) {
    const { originRows, originCols } = this.getOriginIndices(clipboardOptions?.originZones);
    for (const [r, rowCells] of cells.entries()) {
      const originRow = originRows?.[r];
      const deltaRow = originRow !== undefined ? row + r - originRow : 0;
      for (const [c, origin] of rowCells.entries()) {
        if (!origin) {
          continue;
        }
        const originCol = originCols?.[c];
        const deltaCol = originCol !== undefined ? col + c - originCol : 0;
        const position = { col: col + c, row: row + r, sheetId };
        this.pasteCell(origin, position, deltaCol, deltaRow, clipboardOptions);
      }
    }
  }

  /**
   * Compute the sorted row/col indices from origin zones.
   * Matrix position (r, c) maps to (originRows[r], originCols[c]).
   * We need to ensure we will take all the zones into account but
   * without any duplicate index => storing rows/cols index in a set
   * before sorting them and returning them as an array.
   */
  private getOriginIndices(originZones?: Zone[]): {
    originRows: number[] | undefined;
    originCols: number[] | undefined;
  } {
    if (!originZones?.length) {
      return { originRows: undefined, originCols: undefined };
    }
    const rows = new Set<number>();
    const cols = new Set<number>();
    for (const zone of originZones) {
      for (let r = zone.top; r <= zone.bottom; r++) {
        rows.add(r);
      }
      for (let c = zone.left; c <= zone.right; c++) {
        cols.add(c);
      }
    }
    return {
      originRows: [...rows].sort((a, b) => a - b),
      originCols: [...cols].sort((a, b) => a - b),
    };
  }

  /**
   * Paste the cell at the given position to the target position
   */
  private pasteCell(
    origin: ClipboardCell,
    target: CellPosition,
    deltaCol: number,
    deltaRow: number,
    clipboardOption?: ClipboardOptions
  ) {
    const { sheetId } = target;
    const targetCell = this.getters.getEvaluatedCell(target);
    const originFormat = origin?.format || origin.evaluatedCell.format;

    if (clipboardOption?.pasteOption === "asValue") {
      this.dispatch("UPDATE_CELL", {
        ...target,
        content: origin.evaluatedCell.value?.toString() || "",
      });
      return;
    }

    if (clipboardOption?.pasteOption === "onlyFormat") {
      this.dispatch("UPDATE_CELL", {
        ...target,
        style: origin?.style ?? null,
        format: originFormat ?? targetCell.format,
      });
      return;
    }

    let content = origin?.content;
    if (origin?.compiledFormula?.hasDependencies && !clipboardOption?.isCutOperation) {
      content = this.getters.getTranslatedCellFormula(
        sheetId,
        deltaCol,
        deltaRow,
        origin.compiledFormula
      );
    } else if (origin?.compiledFormula?.hasDependencies) {
      content = this.getters.getFormulaMovedInSheet(sheetId, origin.compiledFormula);
    }
    if (content !== "" || origin?.format || origin?.style) {
      this.dispatch("UPDATE_CELL", {
        ...target,
        content,
        style: origin?.style || null,
        format: origin?.format,
      });
    } else if (targetCell) {
      this.dispatch("CLEAR_CELL", target);
    }
  }

  convertTextToClipboardData(text: string): ClipboardCell[][] {
    const locale = this.getters.getLocale();
    const cells: ClipboardCell[][] = [];
    const values: string[][] = [];
    let rowLength = 0;
    for (const [i, row] of text.replace(/\r/g, "").split("\n").entries()) {
      values.push(row.split("\t"));
      if (values[i].length > rowLength) {
        rowLength = values[i].length;
      }
    }
    for (const row of values) {
      const rowCells: ClipboardCell[] = [];
      for (let i = 0; i < rowLength; i++) {
        const content = canonicalizeNumberValue(row[i] || "", locale);
        rowCells.push({
          content: content,
          evaluatedCell: {
            formattedValue: content,
            value: row[i],
          },
        });
      }
      cells.push(rowCells);
    }
    return cells;
  }
}
