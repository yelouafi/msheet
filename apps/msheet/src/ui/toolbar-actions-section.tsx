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
import type { ToolbarClearStoreBridge } from "./use-toolbar-clear-store-bridge";
import type { ToolbarFilterStoreBridge } from "./use-toolbar-filter-store-bridge";
import type { ToolbarFreezePaneStoreBridge } from "./use-toolbar-freeze-pane-store-bridge";
import type { ToolbarMergeStoreBridge } from "./use-toolbar-merge-store-bridge";
import type { ToolbarSettingsStoreBridge } from "./use-toolbar-settings-store-bridge";
import type { ToolbarTableStoreBridge } from "./use-toolbar-table-store-bridge";

interface ToolbarActionsSectionProps {
  clear: ToolbarClearStoreBridge;
  disabled: boolean;
  filter: ToolbarFilterStoreBridge;
  freeze: ToolbarFreezePaneStoreBridge;
  merge: ToolbarMergeStoreBridge;
  onCreateTable: () => void;
  onFind: () => void;
  settings: ToolbarSettingsStoreBridge;
  table: ToolbarTableStoreBridge;
}

export function ToolbarActionsSection({
  clear,
  disabled,
  filter,
  freeze,
  merge,
  onCreateTable,
  onFind,
  settings,
  table,
}: ToolbarActionsSectionProps) {
  const { t } = useUiStrings();
  const [settingsOpen, setSettingsOpen] = useState(false);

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
        disabled={disabled}
        active={filter.canClearFilters}
        canCreateFilter={filter.canCreateFilter}
        canClearFilters={filter.canClearFilters}
        onCreateFilter={filter.createFilterFromSelection}
        onClearFilters={filter.clearRangeFilters}
      />
      <ToolbarTablePicker
        disabled={disabled}
        onCreateTable={onCreateTable}
        table={table}
      />
      <FreezePanePicker disabled={disabled} freeze={freeze} />
      <Separator />

      <ClearPicker
        onClearContent={clear.clearSelectedCells}
        onClearFormatting={clear.clearSelectedFormatting}
        onClearAll={clear.clearSelectedAll}
      />
      <Separator />
      <ToolButton title={t("toolbar.find")} onClick={onFind} disabled={disabled}>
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
