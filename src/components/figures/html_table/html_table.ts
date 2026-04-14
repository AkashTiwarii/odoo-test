import { Component, useState } from "@odoo/owl";
import { CellPosition, Zone } from "../../..";
import { SpreadsheetChildEnv } from "../../../types/spreadsheet_env";
import { cssPropertiesToCss } from "../../helpers/css";
import { HTMLCell } from "../html_cell/html_cell";
import { HTMLContentDescr } from "./html_content_store";

interface Props {
  content: HTMLContentDescr;
}

// const PADDING = 20;
const TITLE_HEIGHT = 18;
const TITLE_BOTTOM_PADDING = 16;
const TITLE_BOTTOM_MARGIN = 8;

interface State {
  hoveredRow: number | undefined;
}

export class HTMLGridContent extends Component<Props, SpreadsheetChildEnv> {
  static template = "o-spreadsheet-HTMLGridContent";
  static props = {
    content: Object,
  };
  static components = { HTMLCell };

  state = useState<State>({
    hoveredRow: undefined,
  });

  get containerStyle(): string {
    // const rect = this.env.model.getters.getRect(this.props.content.displayZone);
    return cssPropertiesToCss({
      // width: `${rect.width}px`,
      // height: `${rect.height}px`,
      // left: `${rect.x}px`,
      // top: `${rect.y}px`,
      // "z-index": "2",
      // padding: `${PADDING}px`,
    });
  }

  get titleStyle(): string {
    // ADRM TODO: do it in CSS
    return cssPropertiesToCss({
      height: `${TITLE_HEIGHT + TITLE_BOTTOM_PADDING}px`,
      "line-height": `${TITLE_HEIGHT}px`,
      "font-size": `${TITLE_HEIGHT}px`,
      "padding-bottom": `${TITLE_BOTTOM_PADDING}px`,
      "margin-bottom": `${TITLE_BOTTOM_MARGIN}px`,
    });
  }

  private getLastUsedRow(): number {
    const zone = this.props.content.contentZone;
    const sheetId = this.props.content.sheetId;
    let lastUsedRow = zone.top;

    for (let row = zone.top; row <= zone.bottom; row++) {
      for (let col = zone.left; col <= zone.right; col++) {
        const cell = this.env.model.getters.getEvaluatedCell({ sheetId, row, col });
        if (cell.formattedValue) {
          lastUsedRow = row;
          break;
        }
      }
    }

    return lastUsedRow;
  }

  get nonEmptyZone(): Zone {
    const zone = this.props.content.contentZone;
    const lastUsedRow = this.getLastUsedRow();
    return { ...zone, bottom: lastUsedRow };
  }

  get positions(): CellPosition[] {
    const sheetId = this.props.content.sheetId;
    const positions: CellPosition[] = [];
    const zone = this.nonEmptyZone;
    for (let row = zone.top; row <= zone.bottom; row++) {
      for (let col = zone.left; col <= zone.right; col++) {
        positions.push({ sheetId, row, col });
      }
    }
    return positions;
  }

  get gridStyle(): string {
    const sheetId = this.props.content.sheetId;
    const zone = this.nonEmptyZone;
    const width =
      this.env.model.getters.getColDimensions(sheetId, zone.right).end -
      this.env.model.getters.getColDimensions(sheetId, zone.left).start;

    const colPercentages: number[] = [];
    for (let col = zone.left; col <= zone.right; col++) {
      const colWidth = this.env.model.getters.getColSize(sheetId, col);
      colPercentages.push((colWidth / width) * 100);
    }

    return cssPropertiesToCss({
      "grid-template-columns": colPercentages.map((v) => `${Math.floor(v)}fr`).join(" "),
    });
  }

  isHovered(position: CellPosition): boolean {
    return this.state.hoveredRow === position.row;
  }

  onMouseEnter(position: CellPosition): void {
    this.state.hoveredRow = position.row;
  }

  onMouseLeave(position: CellPosition): void {
    this.state.hoveredRow = undefined;
  }
}
