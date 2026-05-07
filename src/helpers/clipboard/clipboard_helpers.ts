import { ClipboardHandler } from "../../clipboard_handlers/abstract_clipboard_handler";
import { CellValue } from "../../types/cells";
import {
  ClipboardCellData,
  ClipboardMIMEType,
  ClipboardOptions,
  ClipboardPasteTarget,
  CompactCellHandlerData,
  CompactClipboardCell,
  MinimalClipboardData,
  OSClipboardContent,
  ParsedOSClipboardContent,
  SparseCellHandlerData,
  SpreadsheetClipboardData,
} from "../../types/clipboard";
import { Format, FormattedValue } from "../../types/format";
import { AllowedImageMimeTypes } from "../../types/image";
import { Style, UID, Zone } from "../../types/misc";
import { SelectionStreamProcessor } from "../../types/selection_stream_processor";
import { mergeOverlappingZones, positions, union } from "../zones";

export function getClipboardDataPositions(sheetId: UID, zones: Zone[]): ClipboardCellData {
  const lefts = new Set(zones.map((z) => z.left));
  const rights = new Set(zones.map((z) => z.right));
  const tops = new Set(zones.map((z) => z.top));
  const bottoms = new Set(zones.map((z) => z.bottom));

  const areZonesCompatible =
    (tops.size === 1 && bottoms.size === 1) || (lefts.size === 1 && rights.size === 1);

  // In order to don't paste several times the same cells in intersected zones
  // --> we merge zones that have common cells
  const clippedZones = areZonesCompatible
    ? mergeOverlappingZones(zones)
    : [zones[zones.length - 1]];

  const cellsPosition = clippedZones.map((zone) => positions(zone)).flat();
  const columnsIndexes = [...new Set(cellsPosition.map((p) => p.col))].sort((a, b) => a - b);
  const rowsIndexes = [...new Set(cellsPosition.map((p) => p.row))].sort((a, b) => a - b);
  return { sheetId, zones, clippedZones, columnsIndexes, rowsIndexes };
}

/**
 * The clipped zone is copied as many times as it fits in the target.
 * This returns the list of zones where the clipped zone is copy-pasted.
 */
export function splitZoneForPaste(
  selection: Zone,
  splitWidth: number,
  splitHeight: number
): Zone[] {
  const right = Math.max(selection.right - splitWidth + 1, selection.left);
  const bottom = Math.max(selection.bottom - splitHeight + 1, selection.top);
  const zones: Zone[] = [];
  for (let left = selection.left; left <= right; left += splitWidth) {
    for (let top = selection.top; top <= bottom; top += splitHeight) {
      zones.push({
        left,
        top,
        bottom: top + splitHeight - 1,
        right: left + splitWidth - 1,
      });
    }
  }
  return zones;
}

/**
 * Compute the complete zones where to paste the current clipboard
 */
export function getPasteZones<T>(target: Zone[], content: T[][]): Zone[] {
  if (!content.length || !content[0].length) {
    return target;
  }
  const width = content[0].length,
    height = content.length;
  return target.map((t) => splitZoneForPaste(t, width, height)).flat();
}

export function parseOSClipboardContent(content: OSClipboardContent): ParsedOSClipboardContent {
  let spreadsheetContent: SpreadsheetClipboardData | undefined = undefined;
  if (content[ClipboardMIMEType.Html]) {
    const htmlDocument = new DOMParser().parseFromString(
      content[ClipboardMIMEType.Html],
      "text/html"
    );
    spreadsheetContent = getOSheetDataFromHTML(htmlDocument);
  }
  const textContent = content[ClipboardMIMEType.PlainText] || "";

  let imageBlob: Blob | undefined = undefined;
  if (!textContent.trim()) {
    for (const type of AllowedImageMimeTypes) {
      if (content[type]) {
        imageBlob = content[type];
        break;
      }
    }
  }
  const osClipboardContent: ParsedOSClipboardContent = {
    text: textContent,
    data: spreadsheetContent,
    imageBlob,
  };
  return osClipboardContent;
}

/**
 * Fast-path extraction used to detect an internal o-spreadsheet paste without
 * instantiating a DOMParser on large HTML payloads. Reads the dedicated
 * `data-osheet-clipboard-id` marker instead of parsing the embedded JSON.
 */
export function getOSheetClipboardIdFromHTML(htmlContent: string | undefined): string | undefined {
  return htmlContent?.match(/<div data-osheet-clipboard-id=(['"])([^'"]+)\1/)?.[2];
}

function getOSheetDataFromHTML(htmlDocument: Document) {
  const attributes = [...htmlDocument.documentElement.attributes];
  // Check if it's a Microsoft Office clipboard data (it will have some namespaces defined in the root element)
  if (attributes.some((attr) => attr.value.includes("microsoft"))) {
    return undefined;
  }
  const oSheetClipboardData = htmlDocument
    .querySelector("div")
    ?.getAttribute("data-osheet-clipboard");
  const parsed = oSheetClipboardData && JSON.parse(oSheetClipboardData);
  return parsed && expandClipboardData(parsed);
}

/**
 * Expand compact clipboard data back to the full format expected by
 * clipboard handlers.
 */
function expandClipboardData(data: Record<string, any>): Record<string, any> {
  const sheetId = data.sheetId;
  if (data.cell) {
    return expandFlatClipboardData(data, sheetId);
  }
  return data;
}

/**
 * Expand new flat format where handler data is stored directly.
 * data.cell = [[cell, cell], ...], data.border = { rows, cols, items }, etc.
 */
function expandFlatClipboardData(data: Record<string, any>, sheetId: string): Record<string, any> {
  const cellData = data.cell as CompactCellHandlerData;
  const styleTable: Style[] = cellData.styleTable;
  const formatTable: Format[] = cellData.formatTable;
  const rawCells: (CompactClipboardCell | null)[][] = cellData.cells;

  data.cell = rawCells.map((row) =>
    row.map((cell) => {
      if (!cell) {
        return cell;
      }
      // Restore style and format from deduplication tables.
      const { styleIdx, formatIdx, ...dataToKeep } = cell;
      const style: Style | undefined = styleIdx !== undefined ? styleTable[styleIdx] : undefined;
      const format: Format | undefined =
        formatIdx !== undefined ? formatTable[formatIdx] : undefined;

      // Reconstruct evaluatedCell:
      // - value: may have been stripped for plain literal cells; derive from content.
      // - format: may have been stripped when equal to the cell format; fall back to format.
      const isPlainLiteral = typeof cell.content === "string" && !cell.content.startsWith("=");

      let ecValue: CellValue = null;
      if (cell.evaluatedCell?.value !== undefined) {
        ecValue = cell.evaluatedCell.value;
      } else if (isPlainLiteral) {
        ecValue = typeof cell.content === "string" ? cell.content : null;
      }
      const ecFormat: Format | undefined = cell.evaluatedCell?.format ?? format;
      let formattedValue: FormattedValue = "";
      if (ecValue !== null && ecValue !== undefined) {
        formattedValue = ecValue.toString();
      } else if (typeof cell.content === "string") {
        formattedValue = cell.content;
      }

      return {
        ...dataToKeep,
        style,
        format,
        evaluatedCell: {
          value: ecValue,
          format: ecFormat,
          formattedValue,
        },
      };
    })
  );

  // Expand sparse 2D arrays for handlers that use them
  const sparse2DHandlers = ["border", "merge", "conditionalFormat", "dataValidation", "table"];
  for (const handlerName of sparse2DHandlers) {
    const handlerData = data[handlerName];
    if (handlerData?.items !== undefined) {
      const defaultValue = getSparse2DDefaultValue(handlerName);
      data[handlerName] = expandSparse2DArray(handlerData, defaultValue);
    }
  }

  return data;
}

function getSparse2DDefaultValue(handlerName: string): SparseCellHandlerData {
  switch (handlerName) {
    case "border":
      return null;
    case "merge":
      return undefined;
    case "conditionalFormat":
      return { rules: [] };
    case "dataValidation":
      return { rule: undefined };
    case "table":
      return {};
    default:
      return undefined;
  }
}

/**
 * Reconstruct a full 2D array from a sparse { rows, cols, items } representation.
 */
function expandSparse2DArray<T>(
  sparse: { rows: number; cols: number; items: { r: number; c: number; v: T }[] },
  defaultValue: T
): T[][] {
  const array: T[][] = Array.from({ length: sparse.rows }, () =>
    Array.from({ length: sparse.cols }, () =>
      typeof defaultValue === "object" && defaultValue !== null ? { ...defaultValue } : defaultValue
    )
  );
  for (const { r, c, v } of sparse.items) {
    array[r][c] = v;
  }
  return array;
}

/**
 * Applies each clipboard handler to paste its corresponding data into the target.
 */
export const applyClipboardHandlersPaste = (
  handlers: { handlerName: string; handler: ClipboardHandler<any> }[],
  copiedData: MinimalClipboardData,
  target: ClipboardPasteTarget,
  options: ClipboardOptions
): void => {
  handlers.forEach(({ handlerName, handler }) => {
    const data = copiedData[handlerName];
    if (data) {
      handler.paste(target, data, options);
    }
  });
};

/**
 * Returns the paste target based on clipboard handlers.
 * Also includes the full affected zone and the list of pasted zones for selection.
 */
export function getPasteTargetFromHandlers(
  sheetId: string,
  zones: Zone[],
  copiedData: MinimalClipboardData,
  handlers: { handlerName: string; handler: ClipboardHandler<any> }[],
  options: ClipboardOptions
): {
  target: ClipboardPasteTarget;
  zone?: Zone;
  selectedZones: Zone[];
} {
  let zone: Zone | undefined = undefined;
  const selectedZones: Zone[] = [];
  const target: ClipboardPasteTarget = {
    sheetId,
    zones,
  };

  for (const { handlerName, handler } of handlers) {
    const handlerData = copiedData[handlerName];
    if (!handlerData) {
      continue;
    }
    const currentTarget = handler.getPasteTarget(sheetId, zones, handlerData, options);
    if (currentTarget.figureId) {
      target.figureId = currentTarget.figureId;
    }
    for (const targetZone of currentTarget.zones) {
      selectedZones.push(targetZone);
      if (zone === undefined) {
        zone = targetZone;
        continue;
      }
      zone = union(zone, targetZone);
    }
  }

  return {
    target,
    zone,
    selectedZones,
  };
}

/**
 * Updates the selection after a paste operation.
 */
export const selectPastedZone = (
  selection: SelectionStreamProcessor,
  sourceZones: Zone[],
  pastedZones: Zone[]
): void => {
  const anchorCell = {
    col: sourceZones[0].left,
    row: sourceZones[0].top,
  };
  selection.getBackToDefault();
  selection.selectZone(
    { cell: anchorCell, zone: union(...pastedZones) },
    { scrollIntoView: false }
  );
};
