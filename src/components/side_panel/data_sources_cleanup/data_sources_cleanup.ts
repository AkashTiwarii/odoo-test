import { Component, useState } from "@odoo/owl";
import { useLocalStore } from "../../../store_engine/store_hooks";
import { UID } from "../../../types/misc";
import { SpreadsheetChildEnv } from "../../../types/spreadsheet_env";
import { Store } from "../../../types/store_engine";
import { Checkbox } from "../components/checkbox/checkbox";
import { Section } from "../components/section/section";
import { DataSourcesCleanupStore } from "./data_sources_cleanup_store";

interface Props {
  onCloseSidePanel: () => void;
}

interface State {
  uncheckedItems: Record<UID, boolean>;
}

export class DataSourcesCleanup extends Component<Props, SpreadsheetChildEnv> {
  static template = "o-spreadsheet-DataSourcesCleanup";
  static components = { Section, Checkbox };
  static props = { onCloseSidePanel: Function };

  state = useState<State>({
    uncheckedItems: {},
  });

  store!: Store<DataSourcesCleanupStore>;

  setup() {
    this.store = useLocalStore(DataSourcesCleanupStore);
  }

  onToggleItem(type: string, id: UID, checked: boolean) {
    this.state.uncheckedItems[`${type}-${id}`] = !checked;
  }

  onRemoveUnusedItems() {
    const itemsToDelete: { type: string; id: UID }[] = [];
    for (const item of this.store.unusedItemsCategories) {
      for (const unusedItem of item.items) {
        const stateKey = `${item.type}-${unusedItem.id}`;
        if (!this.state.uncheckedItems[stateKey]) {
          itemsToDelete.push({ type: item.type, id: unusedItem.id });
        }
      }
    }

    this.env.model.dispatch("DELETE_DATA_SOURCES", { items: itemsToDelete });
  }
}
