import {
  ChartIcon,
  GearIcon,
  PivotTableIcon,
  SearchIcon,
} from "./icons";
import { ClearPicker } from "./toolbar-clear-picker";
import { DelimitedTextToolbarControls } from "./toolbar-delimited-text-controls";
import { FilterToolbarButton } from "./toolbar-filter-button";
import { FreezePanePicker } from "./toolbar-freeze-pane-picker";
import { MergePicker } from "./toolbar-merge-picker";
import { ToolbarTablePicker } from "./toolbar-table-picker";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { DelimitedTextFileCommands } from "./use-delimited-text-file-commands";
import type {
  ToolbarActionsModel,
  ToolbarClearModel,
  ToolbarFilterModel,
  ToolbarFreezePaneModel,
  ToolbarMergeModel,
  ToolbarTableModel,
} from "./use-toolbar-actions-model";

interface ToolbarActionsSectionProps {
  delimitedText: DelimitedTextFileCommands;
  model: ToolbarActionsModel;
  onCreateTable: () => void;
  onFind: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onOpenSettings: () => void;
}

export function ToolbarActionsSection({
  delimitedText,
  model,
  onCreateTable,
  onFind,
  onInsertChart,
  onInsertPivotTable,
  onOpenSettings,
}: ToolbarActionsSectionProps) {
  const { t } = useUiStrings();
  const {
    actions,
    viewModel,
  } = model;
  const {
    isEditing,
  } = viewModel;
  const clear: ToolbarClearModel = {
    ...viewModel.clear,
    ...actions.clear,
  };
  const filter: ToolbarFilterModel = {
    ...viewModel.filter,
    ...actions.filter,
  };
  const freeze: ToolbarFreezePaneModel = {
    ...viewModel.freeze,
    ...actions.freeze,
  };
  const merge: ToolbarMergeModel = {
    ...viewModel.merge,
    ...actions.merge,
  };
  const table: ToolbarTableModel = {
    ...viewModel.table,
    ...actions.table,
  };

  return (
    <>
      <MergePicker
        merge={merge}
      />
      <FilterToolbarButton
        filter={filter}
      />
      <ToolbarTablePicker
        disabled={isEditing}
        onCreateTable={onCreateTable}
        table={table}
      />
      <FreezePanePicker freeze={freeze} />
      <Separator />

      <ClearPicker
        clear={clear}
      />
      <Separator />
      <DelimitedTextToolbarControls commands={delimitedText} disabled={isEditing} />
      <Separator />
      <ToolButton title={t("toolbar.insertChart")} onClick={onInsertChart} disabled={isEditing}>
        <ChartIcon />
      </ToolButton>
      <ToolButton
        title={t("toolbar.insertPivotTable")}
        onClick={onInsertPivotTable}
        disabled={isEditing}
      >
        <PivotTableIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.find")} onClick={onFind} disabled={isEditing}>
        <SearchIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.settings")} onClick={onOpenSettings}>
        <GearIcon />
      </ToolButton>
    </>
  );
}
