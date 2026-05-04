import { Model } from "../model";
import { _t } from "../translation";
import { Getters } from "../types/getters";
import { UID } from "../types/misc";
import { Registry } from "./registry";

interface DataSourceType {
  type: string;
  unusedLabel: string;
  getAllIds: (getters: Getters) => UID[];
  isDataSourceUnused: (getters: Getters, id: UID) => boolean;
  getDisplayName: (getters: Getters, id: UID) => string;
  deleteItem: (dispatch: Model["dispatch"], id: UID) => void;
}

export const dataSourceRegistry = new Registry<DataSourceType>();

dataSourceRegistry.add("pivot", {
  type: "pivot",
  unusedLabel: _t("Unused pivots"),
  getAllIds: (getters) => getters.getPivotIds(),
  isDataSourceUnused: (getters, id) => getters.isPivotUnused(id),
  getDisplayName: (getters, id) => getters.getPivotDisplayName(id),
  deleteItem: (dispatch, id) => dispatch("REMOVE_PIVOT", { pivotId: id }),
});
