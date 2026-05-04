import { dataSourceRegistry } from "../../../registries/data_source_registry";
import { SpreadsheetStore } from "../../../stores/spreadsheet_store";
import { Command } from "../../../types/commands";
import { UID } from "../../../types/misc";

interface UnusedItem {
  label: string;
  id: UID;
}

interface UnusedItemsCategory {
  type: string;
  label: string;
  items: UnusedItem[];
}

export class DataSourcesCleanupStore extends SpreadsheetStore {
  protected handle(cmd: Command): void {
    switch (cmd.type) {
      case "DELETE_DATA_SOURCES":
        for (const item of cmd.items) {
          const dataSourceType = dataSourceRegistry.get(item.type);
          dataSourceType.deleteItem(this.model.dispatch, item.id);
        }
    }
  }

  get unusedItemsCategories(): UnusedItemsCategory[] {
    const unusedItemCategories: UnusedItemsCategory[] = [];
    for (const dataSourceType of dataSourceRegistry.getAll()) {
      const unusedDataSources: UID[] = [];

      for (const id of dataSourceType.getAllIds(this.getters)) {
        if (dataSourceType.isDataSourceUnused(this.getters, id)) {
          unusedDataSources.push(id);
        }
      }

      unusedItemCategories.push({
        type: dataSourceType.type,
        label: dataSourceType.unusedLabel,
        items: unusedDataSources.map((id) => ({
          id,
          label: dataSourceType.getDisplayName(this.getters, id),
        })),
      });
    }

    return unusedItemCategories;
  }
}
