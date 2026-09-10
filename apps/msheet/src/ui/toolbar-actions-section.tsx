import {
  ChartIcon,
  DeleteIcon,
  GearIcon,
  GridlinesIcon,
  PivotTableIcon,
  SearchIcon,
  TextToColumnsIcon,
  TrimWhitespaceIcon,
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
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";
import type { SpreadsheetCommandRegistryItem } from "./use-spreadsheet-command-registry";
import type {
  ToolbarActionsModel,
  ToolbarClearModel,
  ToolbarFilterModel,
  ToolbarFreezePaneModel,
  ToolbarGridlinesModel,
  ToolbarMergeModel,
  ToolbarTableModel,
} from "./use-toolbar-actions-model";

interface ToolbarActionsSectionProps {
  commands: readonly SpreadsheetCommandRegistryItem[];
  delimitedTextImportError: string | null;
  model: ToolbarActionsModel;
  onCreateTable: () => void;
  onFind: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onOpenSettings: () => void;
  onRemoveDuplicates: () => void;
  removeDuplicatesEnabled: boolean;
  onTrimWhitespace: () => void;
  trimWhitespaceEnabled: boolean;
  onTextToColumns: () => void;
  textToColumnsEnabled: boolean;
}

export function ToolbarActionsSection({
  commands,
  delimitedTextImportError,
  model,
  onCreateTable,
  onFind,
  onInsertChart,
  onInsertPivotTable,
  onOpenSettings,
  onRemoveDuplicates,
  removeDuplicatesEnabled,
  onTrimWhitespace,
  trimWhitespaceEnabled,
  onTextToColumns,
  textToColumnsEnabled,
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
  const gridlines: ToolbarGridlinesModel = {
    ...viewModel.gridlines,
    ...actions.gridlines,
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
      <ToolButton
        commandId="remove-duplicates"
        disabled={!removeDuplicatesEnabled}
        title={t("toolbar.removeDuplicates")}
        onClick={onRemoveDuplicates}
      >
        <DeleteIcon />
      </ToolButton>
      <ToolButton
        commandId="trim-whitespace"
        disabled={!trimWhitespaceEnabled}
        title={t("trimWhitespace.title")}
        onClick={onTrimWhitespace}
      >
        <TrimWhitespaceIcon />
      </ToolButton>
      <ToolButton
        commandId="text-to-columns"
        disabled={!textToColumnsEnabled}
        title={t("textToColumns.title")}
        onClick={onTextToColumns}
      >
        <TextToColumnsIcon />
      </ToolButton>
      <ToolbarTablePicker
        disabled={isEditing}
        onCreateTable={onCreateTable}
        table={table}
      />
      <ToolButton
        active={gridlines.checked}
        commandId={getSpreadsheetSemanticCommandId(gridlines.command)}
        disabled={!gridlines.enabled}
        pressed={gridlines.checked}
        title={t("toolbar.gridlines")}
        onClick={() => gridlines.dispatchCommand(gridlines.command)}
      >
        <GridlinesIcon />
      </ToolButton>
      <FreezePanePicker freeze={freeze} />
      <Separator />

      <ClearPicker
        clear={clear}
      />
      <Separator />
      <DelimitedTextToolbarControls
        t={t}
        commands={commands}
        disabled={isEditing}
        importError={delimitedTextImportError}
      />
      <Separator />
      <ToolButton title={t("toolbar.insertChart")} commandId="insert-chart" onClick={onInsertChart} disabled={isEditing}>
        <ChartIcon />
      </ToolButton>
      <ToolButton
        title={t("toolbar.insertPivotTable")}
        commandId="insert-pivot-table"
        onClick={onInsertPivotTable}
        disabled={isEditing}
      >
        <PivotTableIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.find")} commandId="find" onClick={onFind} disabled={isEditing}>
        <SearchIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.settings")} commandId="settings" onClick={onOpenSettings}>
        <GearIcon />
      </ToolButton>
    </>
  );
}
