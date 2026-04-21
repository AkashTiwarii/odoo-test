import { ClipboardCellData, ClipboardOptions, ClipboardPasteTarget } from "../types/clipboard";
import { Zone } from "../types/misc";
import { ClipboardHandler } from "./abstract_clipboard_handler";

export class ZoneClipboardHandler extends ClipboardHandler<Zone[]> {
  copy(data: ClipboardCellData): Zone[] | undefined {
    return data.clippedZones;
  }

  paste(target: ClipboardPasteTarget, content: Zone[], options: ClipboardOptions) {
    if (options.isCutOperation && options.originSheetId) {
      const selection = target.zones[0];
      this.dispatch("MOVE_RANGES", {
        target: content,
        sheetId: options.originSheetId,
        sheetName: this.getters.getSheetName(options.originSheetId),
        targetSheetId: target.sheetId,
        col: selection.left,
        row: selection.top,
      });
    }
  }
}
