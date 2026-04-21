import { ClipboardHandler } from "../../clipboard_handlers/abstract_clipboard_handler";
import {
  ClipboardCellData,
  ClipboardMIMEType,
  ClipboardOptions,
  ClipboardPasteTarget,
  MinimalClipboardData,
  OSClipboardContent,
  ParsedOSClipboardContent,
  SpreadsheetClipboardData,
} from "../../types/clipboard";
import { AllowedImageMimeTypes } from "../../types/image";
import { UID, Zone } from "../../types/misc";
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
 * clipboard handlers. The compact format (produced by ClipboardPlugin.getSheetData)
 * stores handler data directly (flattened) and uses sparse 2D arrays.
 *
 * Handles two formats:
 * - Old format: has top-level 'cells' key directly (won't be needed as soon as cross-version
 *   compitiblity is droppen (see ADRM task))
 * - New flat format: data.cell is an array (handler data is flat)
 */
function expandClipboardData(data: Record<string, any>): Record<string, any> {
  // Old format: has top-level 'cells' key directly
  if ("cells" in data && !data.cell) {
    return data;
  }

  const sheetId = data.sheetId;

  // New flat format: data.cell is an array (the cells directly)
  if (Array.isArray(data.cell)) {
    return expandFlatClipboardData(data, sheetId);
  }

  return data;
}

/**
 * Expand new flat format where handler data is stored directly.
 * data.cell = [[cell, cell], ...], data.border = { rows, cols, items }, etc.
 */
function expandFlatClipboardData(data: Record<string, any>, sheetId: string): Record<string, any> {
  data.cell = data.cell.map((row: any[]) =>
    row.map((cell: any) => {
      if (!cell) {
        return cell;
      }
      return {
        ...cell,
        evaluatedCell: {
          value: cell.evaluatedCell?.value ?? null,
          format: cell.evaluatedCell?.format,
          formattedValue: cell.evaluatedCell?.value?.toString?.() ?? cell.content ?? "",
        },
      };
    })
  );

  // Expand sparse 2D arrays for handlers that use them
  const sparse2DHandlers = ["border", "merge", "conditionalFormat", "dataValidation", "table"];
  for (const handlerName of sparse2DHandlers) {
    const handlerData = data[handlerName];
    if (handlerData?.items !== undefined) {
      const defaultValue = getSparse2DDefaultValue(handlerName, sheetId);
      data[handlerName] = expandSparse2DArray(handlerData, defaultValue);
    }
  }

  return data;
}

function getSparse2DDefaultValue(handlerName: string, sheetId: string): any {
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
