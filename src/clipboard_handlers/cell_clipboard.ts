import { CompiledFormula } from "../formulas/compiler";
import { getPasteZones } from "../helpers/clipboard/clipboard_helpers";
import { toXC } from "../helpers/coordinates";
import { formatValue } from "../helpers/format/format";
import { canonicalizeNumberValue } from "../helpers/locale";
import { deepEquals } from "../helpers/misc";
import { createPivotFormula } from "../helpers/pivot/pivot_helpers";
import { isZoneInside } from "../helpers/zones";
import { SquishedContent, Squisher } from "../plugins/core/squisher";
import { Unsquisher } from "../plugins/core/unsquisher";
import { Cell } from "../types/cells";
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
    const isCopyingOneCell = rowsIndexes.length === 1 && columnsIndexes.length === 1;

    // Pre-allocate the row-major result matrix so we can fill it directly
    // while iterating col-major (required by the squisher).
    const result: ClipboardCell[][] = rowsIndexes.map(() => new Array(columnsIndexes.length));
    const squisher = new Squisher(this.getters);

    for (let ci = 0; ci < columnsIndexes.length; ci++) {
      const col = columnsIndexes[ci];

      for (let ri = 0; ri < rowsIndexes.length; ri++) {
        const row = rowsIndexes[ri];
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

        let compiledFormula = cell?.isFormula ? cell.compiledFormula : undefined;
        const rawContent = !cell?.isFormula
          ? cell?.content ?? ""
          : cell.compiledFormula.toFormulaString(this.getters);

        let squishedContent: SquishedContent = "";
        if (rawContent) {
          let tempCell: Cell;
          if (compiledFormula) {
            tempCell = { id: -1, isFormula: true, compiledFormula };
          } else if (rawContent.startsWith("=")) {
            // Formula string without a compiledFormula (e.g. pivot substitution cells).
            // Compile it so the squisher treats it as a formula, not a plain number.
            compiledFormula = CompiledFormula.Compile(rawContent, sheetId, this.getters);
            tempCell = { id: -1, isFormula: true, compiledFormula };
          } else {
            const parsedValue = evaluatedCell.value;
            tempCell = {
              id: -1,
              isFormula: false,
              content: rawContent,
              parsedValue: parsedValue !== null && parsedValue !== undefined ? parsedValue : "",
            };
          }
          squishedContent = squisher.squish(tempCell, sheetId);
        }

        result[ri][ci] = {
          content: squishedContent,
          style: cell?.style,
          format: cell?.format,
          compiledFormula,
          evaluatedCell: {
            value: evaluatedCell.value,
            format: evaluatedCell.format,
            formattedValue: evaluatedCell.formattedValue,
          },
        };
      }
    }

    return result;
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
    const unsquishedCells = this.unsquishClipboardCells(cells, sheetId);
    const { originRows, originCols } = this.getOriginIndices(clipboardOptions?.originZones);
    for (const [r, rowCells] of unsquishedCells.entries()) {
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

    let content = typeof origin.content === "string" ? origin.content : undefined;
    if (clipboardOption?.pasteOption === "asValue") {
      // evaluatedCell.value may be absent for plain literal cells (stripped during HTML compaction).
      // In that case, fall back to the content string which holds the literal value.
      const value =
        origin.evaluatedCell.value !== null && origin.evaluatedCell.value !== undefined
          ? origin.evaluatedCell.value?.toString()
          : content;
      this.dispatch("UPDATE_CELL", {
        ...target,
        content: value || "",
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

    if (origin?.compiledFormula?.hasDependencies && !clipboardOption?.isCutOperation) {
      content = this.getters.getTranslatedCellFormula(
        sheetId,
        deltaCol,
        deltaRow,
        origin.compiledFormula
      );
    } else if (origin?.compiledFormula?.hasDependencies) {
      content = this.getters.getFormulaMovedInSheet(sheetId, origin.compiledFormula);
    } else if (
      !origin?.compiledFormula &&
      content?.startsWith("=") &&
      !clipboardOption?.isCutOperation
    ) {
      // No compiledFormula (e.g. OS clipboard paste where it was stripped for size).
      // Compile the formula string in the target context and apply the delta translation.
      const compiled = CompiledFormula.Compile(content, sheetId, this.getters);
      if (compiled.hasDependencies) {
        content = this.getters.getTranslatedCellFormula(sheetId, deltaCol, deltaRow, compiled);
      }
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

  /**
   * Unsquish clipboard cells. The cells are squished in col-major order during copy.
   * This reconstructs the full content for each cell before pasting.
   */
  private unsquishClipboardCells(cells: ClipboardCell[][], sourceSheetId: UID): ClipboardCell[][] {
    const numRows = cells.length;
    const numCols = cells[0]?.length ?? 0;

    const squishedMap: Record<string, SquishedContent> = {};
    for (let c = 0; c < numCols; c++) {
      for (let r = 0; r < numRows; r++) {
        const cell = cells[r][c];
        if (cell && cell.content !== "") {
          squishedMap[toXC(c, r)] = cell.content;
        }
      }
    }

    const unsquishedMap = new Map<string, { content?: string; compiled?: CompiledFormula }>();
    const unsquisher = new Unsquisher();
    for (const item of unsquisher.unsquishSheet(squishedMap, sourceSheetId, this.getters)) {
      unsquishedMap.set(toXC(item.position.col, item.position.row), {
        content: item.content,
        compiled: item.compiled,
      });
    }

    // Rebuild ClipboardCell[][] with unsquished (plain string) content.
    // We intentionally do NOT propagate `unsquished.compiled` into `compiledFormula`:
    // the unsquisher compiles formulas with the source sheetId, which may not exist in the
    // target model (cross-spreadsheet paste). pasteCell will handle translation by compiling
    // from the content string in the target context when needed.
    return cells.map((row, r) =>
      row.map((cell, c) => {
        const unsquished = unsquishedMap.get(toXC(c, r));
        const content = unsquished?.compiled
          ? unsquished.compiled.toFormulaString(this.getters)
          : unsquished?.content ?? "";
        return {
          ...cell,
          content,
          compiledFormula: cell.compiledFormula,
        };
      })
    );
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
