import { useEffect, useState, type KeyboardEvent, type PointerEvent } from "react";
import type { GridSheetObjectViewModel } from "./spreadsheet-ui-renderer";
import { ClearFilterIcon, MoreIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";

interface PivotSlicerSheetObjectContentProps {
  dispatchCommand(command: unknown): boolean;
  dispatchCommandAsync(command: unknown): Promise<unknown>;
  object: GridSheetObjectViewModel;
  onSelect(): void;
}

export function PivotSlicerSheetObjectContent({
  dispatchCommand,
  dispatchCommandAsync,
  object,
  onSelect,
}: PivotSlicerSheetObjectContentProps) {
  const { t } = useUiStrings();
  const [connectionsOpen, setConnectionsOpen] = useState(false);
  const slicer = object.slicerReadModel;
  useEffect(() => {
    if (!object.selected) setConnectionsOpen(false);
  }, [object.selected]);
  if (!slicer) {
    return (
      <div className="flex min-h-0 flex-1 items-center justify-center bg-slate-50 px-3 text-center text-[11px] text-gray-500">
        {t("slicer.unavailable")}
      </div>
    );
  }

  const stopPointerDrag = (event: PointerEvent<HTMLElement>) => {
    event.stopPropagation();
    onSelect();
  };
  const closeConnectionsOnEscape = (event: KeyboardEvent<HTMLElement>) => {
    if (event.key !== "Escape") return;
    event.preventDefault();
    event.stopPropagation();
    setConnectionsOpen(false);
  };

  return (
    <div
      aria-busy={slicer.isBusy}
      className="pointer-events-auto relative flex min-h-0 flex-1 flex-col bg-slate-50"
      data-testid={`pivot-slicer-${object.id}`}
      onKeyDown={closeConnectionsOnEscape}
      onPointerDown={stopPointerDrag}
    >
      <div className="flex h-9 shrink-0 items-center gap-1.5 border-b border-blue-100 bg-blue-50 px-2">
        <div className="min-w-0 flex-1 truncate text-[10px] font-medium text-blue-700">
          {slicer.isBusy
            ? t("slicer.updating")
            : slicer.isActive
            ? t("slicer.filteredSummary", {
                selected: slicer.selectedMemberKeys.length,
                total: slicer.members.length,
              })
            : t("slicer.allItems")}
        </div>
        <button
          type="button"
          aria-label={t("slicer.clearFilter")}
          data-testid={`pivot-slicer-clear-${object.id}`}
          disabled={!slicer.isActive || slicer.isBusy}
          className="pointer-events-auto flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-blue-800 hover:bg-blue-100 disabled:cursor-default disabled:opacity-35"
          onClick={() => void dispatchCommandAsync(slicer.clearCommand)}
          title={t("slicer.clearFilter")}
        >
          <ClearFilterIcon />
        </button>
        <button
          type="button"
          aria-expanded={connectionsOpen}
          aria-haspopup="menu"
          aria-label={t("slicer.reportConnections")}
          data-testid={`pivot-slicer-connections-${object.id}`}
          className="pointer-events-auto flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-blue-800 hover:bg-blue-100"
          onClick={() => setConnectionsOpen((open) => !open)}
          title={t("slicer.reportConnections")}
        >
          <MoreIcon />
        </button>
      </div>

      {connectionsOpen ? (
        <div
          role="menu"
          aria-label={t("slicer.reportConnections")}
          data-testid={`pivot-slicer-connection-menu-${object.id}`}
          className="absolute right-2 top-9 z-50 w-[190px] overflow-hidden rounded-md border border-gray-200 bg-white py-1 shadow-xl"
        >
          <div className="border-b border-gray-100 px-2.5 py-1.5 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
            {t("slicer.reportConnections")}
          </div>
          {slicer.connectionOptions.map((option) => (
            <button
              key={option.pivotTableId}
              type="button"
              role="menuitemcheckbox"
              aria-checked={option.isConnected}
              disabled={!option.toggleCommand || slicer.isBusy}
              data-testid={`pivot-slicer-connection-${object.id}-${option.pivotTableId}`}
              className="pointer-events-auto flex w-full items-center gap-2 px-2.5 py-1.5 text-left text-[11px] text-gray-700 hover:bg-gray-50 disabled:cursor-default disabled:opacity-60"
              onClick={() => {
                if (option.toggleCommand) {
                  void dispatchCommandAsync(option.toggleCommand);
                }
              }}
            >
              <span
                aria-hidden="true"
                className={`flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded-sm border text-[10px] ${
                  option.isConnected
                    ? "border-blue-600 bg-blue-600 text-white"
                    : "border-gray-300 bg-white"
                }`}
              >
                {option.isConnected ? "✓" : ""}
              </span>
              <span className="min-w-0 flex-1 truncate">
                {option.pivotTableName}
              </span>
              {!option.isCompatible ? (
                <span className="text-[9px] text-gray-400">
                  {t("slicer.incompatible")}
                </span>
              ) : null}
            </button>
          ))}
        </div>
      ) : null}

      {slicer.lastError ? (
        <div
          role="alert"
          className="border-b border-red-200 bg-red-50 px-2 py-1 text-[10px] text-red-700"
          data-testid={`pivot-slicer-error-${object.id}`}
        >
          {t("slicer.updateFailed", { message: slicer.lastError.message })}
        </div>
      ) : null}

      {slicer.presentation === "timeline" && slicer.timeline ? (
        <PivotTimelinePeriods
          dispatchCommand={dispatchCommand}
          dispatchCommandAsync={dispatchCommandAsync}
          objectId={object.id}
          slicer={slicer}
        />
      ) : (
        <div
          role="listbox"
          aria-label={t("slicer.items", { label: slicer.fieldName })}
          aria-multiselectable="true"
          className="grid min-h-0 flex-1 auto-rows-min grid-cols-1 gap-1 overflow-y-auto p-2"
        >
          {slicer.members.map((member) => (
            <button
              key={member.key}
              type="button"
              role="option"
              aria-label={t(
                member.count === 1
                  ? "slicer.memberLabelOne"
                  : "slicer.memberLabelMany",
                {
                  count: member.count,
                  label: member.label,
                },
              )}
              aria-selected={member.isSelected}
              data-member-key={member.key}
              data-testid={`pivot-slicer-member-${object.id}-${member.key}`}
              disabled={!member.toggleCommand || slicer.isBusy}
              className={`pointer-events-auto flex min-h-7 w-full items-center gap-2 rounded-md border px-2 py-1 text-left text-[11px] transition-colors disabled:cursor-default ${
                member.isSelected
                  ? "border-blue-600 bg-blue-600 font-medium text-white shadow-sm"
                  : "border-gray-200 bg-white text-gray-700 hover:border-blue-300 hover:bg-blue-50"
              }`}
              onClick={() => {
                if (member.toggleCommand) {
                  void dispatchCommandAsync(member.toggleCommand);
                }
              }}
            >
              <span className="min-w-0 flex-1 truncate">{member.label}</span>
              <span
                className={member.isSelected ? "text-blue-100" : "text-gray-400"}
              >
                {member.count}
              </span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

function PivotTimelinePeriods({
  dispatchCommand,
  dispatchCommandAsync,
  objectId,
  slicer,
}: {
  dispatchCommand(command: unknown): boolean;
  dispatchCommandAsync(command: unknown): Promise<unknown>;
  objectId: string;
  slicer: NonNullable<GridSheetObjectViewModel["slicerReadModel"]>;
}) {
  const { t } = useUiStrings();
  const timeline = slicer.timeline!;
  return (
    <div className="flex min-h-0 flex-1 flex-col bg-white">
      <div className="flex h-9 shrink-0 items-center gap-2 border-b border-gray-100 px-2">
        <label className="flex items-center gap-1.5 text-[10px] font-medium text-gray-600">
          <span>{t("timeline.level")}</span>
          <select
            aria-label={t("timeline.level")}
            data-testid={`pivot-timeline-level-${objectId}`}
            value={timeline.level}
            disabled={slicer.isBusy}
            className="pointer-events-auto h-6 rounded border border-gray-200 bg-white px-1.5 text-[10px] text-gray-700 outline-none focus:border-blue-500"
            onChange={(event) => {
              const option = timeline.levelOptions.find(
                (candidate) => candidate.level === event.currentTarget.value,
              );
              if (option) dispatchCommand(option.command);
            }}
          >
            {timeline.levelOptions.map((option) => (
              <option key={option.level} value={option.level}>
                {t(`timeline.level.${option.level}`)}
              </option>
            ))}
          </select>
        </label>
        <span className="ml-auto truncate text-[9px] text-gray-400">
          {t("timeline.rangeHint")}
        </span>
      </div>
      <div
        role="listbox"
        aria-label={t("timeline.buckets", { label: slicer.fieldName })}
        aria-multiselectable="true"
        className="grid min-h-0 flex-1 auto-cols-[92px] grid-flow-col gap-1.5 overflow-x-auto p-2"
      >
        {timeline.buckets.map((bucket) => (
          <button
            key={bucket.key}
            type="button"
            role="option"
            aria-label={t(
              bucket.count === 1
                ? "timeline.bucketLabelOne"
                : "timeline.bucketLabelMany",
              {
                count: bucket.count,
                label: bucket.label,
              },
            )}
            aria-selected={bucket.isSelected}
            disabled={slicer.isBusy}
            data-bucket-key={bucket.key}
            data-testid={`pivot-timeline-bucket-${objectId}-${bucket.key}`}
            className={`pointer-events-auto flex h-14 flex-col items-start justify-center rounded-md border px-2 text-left transition-colors ${
              bucket.isSelected
                ? "border-blue-600 bg-blue-600 text-white shadow-sm"
                : "border-gray-200 bg-white text-gray-700 hover:border-blue-300 hover:bg-blue-50"
            }`}
            onClick={(event) => void dispatchCommandAsync(
              event.shiftKey ? bucket.extendCommand : bucket.selectCommand,
            )}
          >
            <span className="w-full truncate text-[11px] font-semibold">
              {bucket.label}
            </span>
            <span className={bucket.isSelected ? "text-[9px] text-blue-100" : "text-[9px] text-gray-400"}>
              {bucket.count}
            </span>
          </button>
        ))}
      </div>
    </div>
  );
}
