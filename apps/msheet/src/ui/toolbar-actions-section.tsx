import { useState } from "react";
import { GearIcon, SearchIcon } from "./icons";
import { ClearPicker } from "./toolbar-clear-picker";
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
  ToolbarActionsStoreBridge,
  ToolbarFilterStoreBridge,
  ToolbarFreezePaneStoreBridge,
  ToolbarMergeStoreBridge,
  ToolbarSettingsStoreBridge,
  ToolbarTableStoreBridge,
} from "./use-toolbar-actions-store-bridge";

interface ToolbarActionsSectionProps {
  model: ToolbarActionsStoreBridge;
  onCreateTable: () => void;
  onFind: () => void;
}

export function ToolbarActionsSection({
  model,
  onCreateTable,
  onFind,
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
  const clear = actions.clear;
  const filter: ToolbarFilterStoreBridge = {
    ...viewModel.filter,
    ...actions.filter,
  };
  const freeze: ToolbarFreezePaneStoreBridge = {
    ...viewModel.freeze,
    ...actions.freeze,
  };
  const merge: ToolbarMergeStoreBridge = {
    ...viewModel.merge,
    ...actions.merge,
  };
  const settings: ToolbarSettingsStoreBridge = {
    ...viewModel.settings,
    ...actions.settings,
  };
  const table: ToolbarTableStoreBridge = {
    ...viewModel.table,
    ...actions.table,
  };

  return (
    <>
      <MergePicker
        hasMerge={merge.hasMerge}
        hasSingleSelectionRange={merge.hasSingleSelectionRange}
        canMergeAll={merge.canMergeAll}
        canMergeHorizontally={merge.canMergeHorizontally}
        canMergeVertically={merge.canMergeVertically}
        onMergeAll={merge.mergeSelectedCells}
        onMergeHorizontally={merge.mergeSelectedCellsHorizontally}
        onMergeVertically={merge.mergeSelectedCellsVertically}
        onSplit={merge.splitSelectedCells}
      />
      <FilterToolbarButton
        disabled={isEditing}
        active={filter.canClearFilters}
        canCreateFilter={filter.canCreateFilter}
        canClearFilters={filter.canClearFilters}
        onCreateFilter={filter.createFilterFromSelection}
        onClearFilters={filter.clearRangeFilters}
      />
      <ToolbarTablePicker
        disabled={isEditing}
        onCreateTable={onCreateTable}
        table={table}
      />
      <FreezePanePicker disabled={isEditing} freeze={freeze} />
      <Separator />

      <ClearPicker
        onClearContent={clear.clearSelectedCells}
        onClearFormatting={clear.clearSelectedFormatting}
        onClearAll={clear.clearSelectedAll}
      />
      <Separator />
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
            settings.setSettings(nextSettings);
            settings.setDisplayLanguage(nextDisplayLanguage);
            setSettingsOpen(false);
          }}
        />
      ) : null}
    </>
  );
}
