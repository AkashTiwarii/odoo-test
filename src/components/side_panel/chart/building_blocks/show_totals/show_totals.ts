import { Component } from "@odoo/owl";
import { BarChartDefinition } from "../../../../../types/chart/bar_chart";
import { SpreadsheetChildEnv } from "../../../../../types/spreadsheet_env";
import { Checkbox } from "../../../components/checkbox/checkbox";
import { ChartSidePanelProps, ChartSidePanelPropsObject } from "../../common";

interface Props extends ChartSidePanelProps<BarChartDefinition<string>> {}

export class ChartShowTotals extends Component<Props, SpreadsheetChildEnv> {
  static template = "o-spreadsheet-ChartShowTotals";
  static components = {
    Checkbox,
  };
  static props = ChartSidePanelPropsObject;
}
