import { useState } from "react";
import { GearIcon, TableCreateIcon } from "./icons";
import { ClearPicker } from "./toolbar-clear-picker";
import { FilterToolbarButton } from "./toolbar-filter-button";
import { MergePicker } from "./toolbar-merge-picker";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { SettingsModal } from "./toolbar-settings-modal";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarClearStoreBridge } from "./use-toolbar-clear-store-bridge";
import type { ToolbarFilterStoreBridge } from "./use-toolbar-filter-store-bridge";
import type { ToolbarMergeStoreBridge } from "./use-toolbar-merge-store-bridge";
import type { ToolbarSettingsStoreBridge } from "./use-toolbar-settings-store-bridge";

interface ToolbarActionsSectionProps {
  clear: ToolbarClearStoreBridge;
  disabled: boolean;
  filter: ToolbarFilterStoreBridge;
  merge: ToolbarMergeStoreBridge;
  onCreateTable: () => void;
  settings: ToolbarSettingsStoreBridge;
}

export function ToolbarActionsSection({
  clear,
  disabled,
  filter,
  merge,
  onCreateTable,
  settings,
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
      <ToolButton
        title={t("toolbar.createTable")}
        onClick={onCreateTable}
        disabled={disabled}
      >
        <TableCreateIcon />
      </ToolButton>
      <Separator />

      <ClearPicker
        onClearContent={clear.clearSelectedCells}
        onClearFormatting={clear.clearSelectedFormatting}
        onClearAll={clear.clearSelectedAll}
      />
      <Separator />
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
