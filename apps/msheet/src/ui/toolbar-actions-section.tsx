import { useState } from "react";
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
import { SettingsModal } from "./toolbar-settings-modal";
import { useUiStrings } from "./ui-i18n";
import type {
  ToolbarActionsModel,
  ToolbarClearModel,
  ToolbarFilterModel,
  ToolbarFreezePaneModel,
  ToolbarMergeModel,
  ToolbarSettingsModel,
  ToolbarTableModel,
} from "./use-toolbar-actions-model";

interface ToolbarActionsSectionProps {
  model: ToolbarActionsModel;
  onCreateTable: () => void;
  onFind: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
}

export function ToolbarActionsSection({
  model,
  onCreateTable,
  onFind,
  onInsertChart,
  onInsertPivotTable,
}: ToolbarActionsSectionProps) {
  const { t } = useUiStrings();
  const [settingsOpen, setSettingsOpen] = useState(false);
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
  const settings: ToolbarSettingsModel = {
    ...viewModel.settings,
    ...actions.settings,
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
      <DelimitedTextToolbarControls disabled={isEditing} />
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
      <ToolButton title={t("toolbar.settings")} onClick={() => setSettingsOpen(true)}>
        <GearIcon />
      </ToolButton>
      {settingsOpen ? (
        <SettingsModal
          initialSettings={settings.settings}
          initialDisplayLanguage={settings.displayLanguage}
          onCancel={() => setSettingsOpen(false)}
          onSave={(nextSettings, nextDisplayLanguage) => {
            settings.dispatchCommand(settings.createSetSettingsCommand(nextSettings));
            settings.setDisplayLanguage(nextDisplayLanguage);
            setSettingsOpen(false);
          }}
        />
      ) : null}
    </>
  );
}
