import { useState } from "react";
import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableCommandErrorCode,
  SpreadsheetPivotTableFieldArea,
  SpreadsheetPivotTableFieldAreaItemReadModel,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
} from "./spreadsheet-ui-session";
import { ChangePivotTableSourceDialog } from "./ChangePivotTableSourceDialog";
import { FilterIcon, GearIcon, MoreIcon } from "./icons";
import { MovePivotTableDialog } from "./MovePivotTableDialog";
import { PivotTableCommandMenu } from "./PivotTableCommandMenu";
import { PivotTableFilterMenu } from "./PivotTableFilterMenu";
import {
  PivotTableValueFieldSettingsDialog,
} from "./PivotTableValueFieldSettingsDialog";
import { usePivotTableFieldListModel } from "./use-pivot-table-model";
import { useUiStrings } from "./ui-i18n";

function FieldAreaItem({
  item,
  onCommand,
  onOpenFilter,
  onOpenValueFieldSettings,
}: {
  item: SpreadsheetPivotTableFieldAreaItemReadModel;
  onCommand(command: SpreadsheetPivotTableFieldCommand): void;
  onOpenFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
    anchor: HTMLElement,
  ): void;
  onOpenValueFieldSettings(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
}) {
  const { t } = useUiStrings();
  return (
    <div
      data-testid={`pivot-area-item-${item.id}`}
      className="group space-y-1 rounded-md border border-gray-200 bg-white p-1.5 text-[12px] text-gray-800 shadow-sm"
    >
      <div className="relative flex min-w-0 items-center gap-1">
        <span className="min-w-0 flex-1 truncate px-1" title={item.label}>
          {item.label}
        </span>
        {item.filter ? (
          <button
            type="button"
            data-testid={`pivot-filter-${item.id}`}
            aria-label={t("pivotTable.filterField", { label: item.label })}
            title={t("pivotTable.filterField", { label: item.label })}
            className={`flex h-5 w-5 items-center justify-center rounded hover:bg-blue-50 hover:text-blue-700 ${
              item.filter.isActive ? "text-blue-700" : "text-gray-500"
            }`}
            onClick={(event) => onOpenFilter(item, event.currentTarget)}
          >
            <FilterIcon />
          </button>
        ) : null}
        {item.captionCommand ? (
          <button
            type="button"
            data-testid={`pivot-caption-${item.id}`}
            aria-label={t("pivotTable.valueFieldSettingsFor", {
              label: item.label,
            })}
            title={t("pivotTable.valueFieldSettings")}
            className="pointer-events-none absolute right-[64px] top-0 z-10 flex h-5 w-5 items-center justify-center rounded bg-white text-gray-500 opacity-0 shadow-sm transition-opacity hover:bg-gray-100 hover:text-gray-800 group-hover:pointer-events-auto group-hover:opacity-100 group-focus-within:pointer-events-auto group-focus-within:opacity-100"
            onClick={() => onOpenValueFieldSettings(item)}
          >
            <GearIcon />
          </button>
        ) : null}
        <button
          type="button"
          disabled={!item.moveUpCommand}
          aria-label={t("pivotTable.moveFieldUp", { label: item.label })}
          title={t("pivotTable.moveUp")}
          className="h-5 w-5 rounded text-[11px] text-gray-500 hover:bg-gray-100 disabled:cursor-default disabled:opacity-25"
          onClick={() => {
            if (item.moveUpCommand) onCommand(item.moveUpCommand);
          }}
        >
          ↑
        </button>
        <button
          type="button"
          disabled={!item.moveDownCommand}
          aria-label={t("pivotTable.moveFieldDown", { label: item.label })}
          title={t("pivotTable.moveDown")}
          className="h-5 w-5 rounded text-[11px] text-gray-500 hover:bg-gray-100 disabled:cursor-default disabled:opacity-25"
          onClick={() => {
            if (item.moveDownCommand) onCommand(item.moveDownCommand);
          }}
        >
          ↓
        </button>
        <button
          type="button"
          disabled={!item.removeCommand}
          aria-label={t("pivotTable.removeField", { label: item.label })}
          title={item.removeCommand
            ? t("pivotTable.remove")
            : t("pivotTable.error.minimumMeasure")}
          className="h-5 w-5 rounded text-[14px] leading-none text-gray-500 hover:bg-red-50 hover:text-red-700 disabled:cursor-default disabled:opacity-25"
          onClick={() => {
            if (item.removeCommand) onCommand(item.removeCommand);
          }}
        >
          ×
        </button>
      </div>

      {item.aggregationCommands ? (
        <select
          data-testid={`pivot-aggregation-${item.id}`}
          value={item.aggregation}
          aria-label={t("pivotTable.summarizeField", { label: item.label })}
          className="h-7 w-full rounded border border-gray-200 bg-white px-1.5 text-[11px] text-gray-700 outline-none focus:border-blue-400"
          onChange={(event) => {
            const option = item.aggregationCommands?.find(
              (candidate) => candidate.aggregation === event.currentTarget.value,
            );
            if (option) onCommand(option.command);
          }}
        >
          {item.aggregationCommands.map((option) => (
            <option key={option.aggregation} value={option.aggregation}>
              {t(`pivotTable.aggregation.${option.aggregation}`)}
            </option>
          ))}
        </select>
      ) : null}

      <select
        data-testid={`pivot-move-${item.id}`}
        defaultValue=""
        disabled={item.moveCommands.length === 0}
        aria-label={t("pivotTable.moveField", { label: item.label })}
        className="h-7 w-full rounded border border-gray-200 bg-white px-1.5 text-[11px] text-gray-700 outline-none focus:border-blue-400 disabled:bg-gray-50 disabled:text-gray-400"
        onChange={(event) => {
          const option = item.moveCommands.find(
            (candidate) => candidate.area === event.currentTarget.value,
          );
          event.currentTarget.value = "";
          if (option) onCommand(option.command);
        }}
      >
        <option value="">{t("pivotTable.moveTo")}</option>
        {item.moveCommands.map((option) => (
          <option key={option.area} value={option.area}>
            {t(`pivotTable.area.${option.area}`)}
          </option>
        ))}
      </select>
    </div>
  );
}

function FieldArea({
  area,
  items,
  onCommand,
  onOpenFilter,
  onOpenValueFieldSettings,
}: {
  area: SpreadsheetPivotTableFieldArea;
  items: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
  onCommand(command: SpreadsheetPivotTableFieldCommand): void;
  onOpenFilter(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
    anchor: HTMLElement,
  ): void;
  onOpenValueFieldSettings(
    item: SpreadsheetPivotTableFieldAreaItemReadModel,
  ): void;
}) {
  const { t } = useUiStrings();
  return (
    <section className="flex min-h-0 flex-col">
      <h3 className="mb-1 shrink-0 text-[12px] font-semibold text-gray-600">
        {t(`pivotTable.area.${area}`)}
      </h3>
      <div
        data-testid={`pivot-area-${area}`}
        className="min-h-0 flex-1 overflow-y-auto rounded-md border border-dashed border-gray-300 bg-gray-50/70 p-1.5"
      >
        {items.length > 0 ? (
          <div className="space-y-1">
            {items.map((item) => (
              <FieldAreaItem
                key={item.id}
                item={item}
                onCommand={onCommand}
                onOpenFilter={onOpenFilter}
                onOpenValueFieldSettings={onOpenValueFieldSettings}
              />
            ))}
          </div>
        ) : (
          <p className="px-1 py-1.5 text-[11px] text-gray-400">
            {t("pivotTable.noFields")}
          </p>
        )}
      </div>
    </section>
  );
}

function getPivotTableCommandErrorMessage(
  code:
    | SpreadsheetPivotTableCommandErrorCode
    | SpreadsheetPivotTableFieldCommandErrorCode,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  switch (code) {
    case "minimumMeasure":
      return t("pivotTable.error.minimumMeasure");
    case "duplicatePlacement":
      return t("pivotTable.error.duplicatePlacement");
    case "invalidCaption":
      return t("pivotTable.error.invalidCaption");
    case "refreshFailed":
      return t("pivotTable.error.refreshFailed");
    case "invalidDestination":
      return t("pivotTable.error.invalidDestination");
    case "moveFailed":
      return t("pivotTable.error.moveFailed");
    case "invalidSource":
      return t("pivotTable.error.invalidChangeSource");
    case "changeSourceFailed":
      return t("pivotTable.error.changeSourceFailed");
    case "deleteFailed":
      return t("pivotTable.error.deleteFailed");
    default:
      return t("pivotTable.error.fieldUpdateFailed");
  }
}

export function PivotTableFieldListPanel() {
  const { t } = useUiStrings();
  const { actions, viewModel } = usePivotTableFieldListModel();
  const [errorCode, setErrorCode] =
    useState<
      | SpreadsheetPivotTableCommandErrorCode
      | SpreadsheetPivotTableFieldCommandErrorCode
      | null
    >(null);
  const [commandMenuAnchor, setCommandMenuAnchor] = useState<DOMRect | null>(null);
  const [changeSourceDialogOpen, setChangeSourceDialogOpen] = useState(false);
  const [moveDialogOpen, setMoveDialogOpen] = useState(false);
  const [openValueFieldSettingsId, setOpenValueFieldSettingsId] =
    useState<string | null>(null);
  const [openFilter, setOpenFilter] = useState<{
    itemId: string;
    anchorRect: DOMRect;
  } | null>(null);
  if (!viewModel) return null;

  const dispatchCommand = (command: SpreadsheetPivotTableFieldCommand) => {
    const result = actions.dispatchFieldCommand(command);
    setErrorCode(result.ok ? null : result.code);
    return result;
  };
  const dispatchPivotTableCommand = (command: SpreadsheetPivotTableCommand) => {
    const result = actions.dispatchCommand(command);
    setErrorCode(result.ok ? null : result.code);
    return result;
  };
  const openFilterItem = openFilter
    ? viewModel.areas.filters.find((item) => item.id === openFilter.itemId)
    : null;
  const openValueFieldSettingsItem = openValueFieldSettingsId
    ? viewModel.areas.values.find(
        (item) => item.id === openValueFieldSettingsId,
      )
    : null;

  return (
    <aside
      role="complementary"
      aria-label={t("pivotTable.fieldListTitle")}
      data-testid="pivot-table-field-list"
      className="relative flex w-[360px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="flex items-start gap-2 border-b border-gray-200 px-3 py-2.5">
        <div className="min-w-0 flex-1">
          <h2 className="truncate text-[15px] font-semibold text-gray-900">
            {viewModel.name}
          </h2>
          <p className="mt-0.5 truncate text-[11px] text-gray-500">
            {viewModel.sourceLabel}
          </p>
        </div>
        <button
          type="button"
          aria-label={t("pivotTable.commands")}
          aria-haspopup="menu"
          aria-expanded={commandMenuAnchor !== null}
          data-testid="pivot-table-command-trigger"
          className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-gray-500 hover:bg-gray-100 hover:text-gray-800"
          onClick={(event) => {
            const anchorRect = event.currentTarget.getBoundingClientRect();
            setCommandMenuAnchor((current) => (
              current ? null : anchorRect
            ));
          }}
        >
          <MoreIcon />
        </button>
      </div>

      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden p-3">
        {errorCode ? (
          <p
            role="alert"
            className="rounded-md border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700"
          >
            {getPivotTableCommandErrorMessage(errorCode, t)}
          </p>
        ) : null}

        <div className="grid min-h-0 flex-1 grid-rows-[minmax(132px,0.7fr)_minmax(0,2fr)] gap-3">
          <section className="flex min-h-0 flex-col">
            <h3 className="mb-1 shrink-0 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
              {t("pivotTable.availableFields")}
            </h3>
            <div className="min-h-0 flex-1 overflow-y-auto rounded-md border border-gray-200 bg-white">
              {viewModel.fields.map((field) => (
                <div
                  key={field.id}
                  className="group relative flex h-7 items-center gap-1.5 border-b border-gray-100 px-1.5 text-[11px] text-gray-800 last:border-b-0 hover:bg-gray-50 focus-within:bg-gray-50"
                >
                  <span
                    className={`flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded text-[8px] font-semibold ${
                      field.isNumeric
                        ? "bg-blue-50 text-blue-700"
                        : "bg-gray-100 text-gray-600"
                    }`}
                  >
                    {field.isNumeric ? "#" : "Aa"}
                  </span>
                  <span className="min-w-0 flex-1 truncate" title={field.name}>
                    {field.name}
                  </span>
                  <select
                    data-testid={`pivot-add-${field.id}`}
                    defaultValue=""
                    aria-label={t("pivotTable.addField", { label: field.name })}
                    className="pointer-events-none absolute right-0.5 top-0.5 h-6 w-[104px] rounded border border-gray-200 bg-white px-1 text-[10px] text-gray-600 opacity-0 shadow-sm outline-none transition-opacity group-hover:pointer-events-auto group-hover:opacity-100 group-focus-within:pointer-events-auto group-focus-within:opacity-100 focus:border-blue-400"
                    onChange={(event) => {
                      const option = field.addCommands.find(
                        (candidate) => candidate.area === event.currentTarget.value,
                      );
                      event.currentTarget.value = "";
                      if (option) dispatchCommand(option.command);
                    }}
                  >
                    <option value="">{t("pivotTable.addTo")}</option>
                    {field.addCommands.map((option) => (
                      <option key={option.area} value={option.area}>
                        {t(`pivotTable.area.${option.area}`)}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          </section>

          <div className="grid min-h-0 grid-cols-2 grid-rows-2 gap-3">
            {(["filters", "columns", "rows", "values"] as const).map((area) => (
              <FieldArea
                key={area}
                area={area}
                items={viewModel.areas[area]}
                onCommand={dispatchCommand}
                onOpenFilter={(item, anchor) => {
                  setOpenFilter({
                    itemId: item.id,
                    anchorRect: anchor.getBoundingClientRect(),
                  });
                }}
                onOpenValueFieldSettings={(item) => {
                  setOpenValueFieldSettingsId(item.id);
                }}
              />
            ))}
          </div>
        </div>
      </div>
      {openFilter && openFilterItem?.filter ? (
        <PivotTableFilterMenu
          key={`${openFilterItem.id}:${openFilterItem.filter.selectedMemberKeys.join("|")}`}
          anchorRect={openFilter.anchorRect}
          fieldLabel={openFilterItem.label}
          filter={openFilterItem.filter}
          onClose={() => setOpenFilter(null)}
          onCommand={dispatchCommand}
        />
      ) : null}
      {commandMenuAnchor ? (
        <PivotTableCommandMenu
          anchorRect={commandMenuAnchor}
          deleteCommand={viewModel.deleteCommand}
          name={viewModel.name}
          refreshCommand={viewModel.refreshCommand}
          onClose={() => setCommandMenuAnchor(null)}
          onChangeSource={() => setChangeSourceDialogOpen(true)}
          onCommand={dispatchPivotTableCommand}
          onMove={() => setMoveDialogOpen(true)}
        />
      ) : null}
      {changeSourceDialogOpen ? (
        <ChangePivotTableSourceDialog
          command={viewModel.changeSourceCommand}
          name={viewModel.name}
          sheets={viewModel.destinationSheets}
          onClose={() => setChangeSourceDialogOpen(false)}
          onCommand={dispatchPivotTableCommand}
        />
      ) : null}
      {moveDialogOpen ? (
        <MovePivotTableDialog
          command={viewModel.moveCommand}
          name={viewModel.name}
          sheets={viewModel.destinationSheets}
          onClose={() => setMoveDialogOpen(false)}
          onCommand={dispatchPivotTableCommand}
        />
      ) : null}
      {openValueFieldSettingsItem?.captionCommand ? (
        <PivotTableValueFieldSettingsDialog
          command={openValueFieldSettingsItem.captionCommand}
          onClose={() => setOpenValueFieldSettingsId(null)}
          onCommand={dispatchCommand}
        />
      ) : null}
    </aside>
  );
}
