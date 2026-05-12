import { Component } from "@odoo/owl";

import { SpreadsheetChildEnv } from "../../types/spreadsheet_env";

interface Props {
  messages: string[];
  msgType: "warning" | "error" | "info";
}

export class ValidationMessages extends Component<Props, SpreadsheetChildEnv> {
  static template = "o-spreadsheet-ValidationMessages";
  static props = {
    messages: { type: Array, optional: true },
    msgType: String,
    slots: { type: Object, optional: true },
  };

  static defaultProps = {
    messages: [],
  };

  get divClasses() {
    if (this.props.msgType === "warning") {
      return "o-validation-warning";
    }
    if (this.props.msgType === "info") {
      return "o-validation-info";
    }
    return "o-validation-error";
  }
}
