import {useRef, useState, type PointerEvent} from "react";
import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel, WorkbookSession} from "./spreadsheet-ui-session";
import {DragHandleIcon, FilterIcon, MoreIcon} from "./icons";
import {IconButton} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select} from "./kit/inputs";
import {MenuItem, MenuSeparator} from "./kit/Menu";
import {PopoverMenu} from "./kit/PopoverMenu";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {WorkbookPivotAxisPresentationControls} from "./WorkbookPivotAxisPresentationControls";
import {WorkbookPivotManualGroupingControls} from "./WorkbookPivotManualGroupingControls";
import {WorkbookPivotMeasureControls} from "./WorkbookPivotMeasureControls";
import {WorkbookPivotNumericGroupingControls} from "./WorkbookPivotNumericGroupingControls";

type Area = WorkbookPivotEditorReadModel["areas"][number];
type Run = (command: WorkbookPivotEditorCommand | null) => Promise<boolean>;
export const PIVOT_AREA_LABELS = {filters: "pivotTable.area.filters", columns: "pivotTable.area.columns", rows: "pivotTable.area.rows", values: "pivotTable.area.values"} as const;

/**
 * One field in a Filters/Columns/Rows/Values area: a one-line header (drag handle, name, filter link, options menu).
 * The menu moves and removes the field and opens its editors (value field settings as a popover; sort, subtotals and
 * grouping inline under the header until their section is collapsed).
 */
export function WorkbookPivotAreaItem({area, item, model, session, owner, run, fieldCommand, onDragStart, onFilter, filterUnavailable, displayLanguage}: {
  area: Area["area"]; item: Area["items"][number]; model: WorkbookPivotEditorReadModel; session: WorkbookSession; owner: object;
  run: Run; fieldCommand(command: WorkbookPivotEditorCommand): Promise<boolean>;
  onDragStart(event: PointerEvent<HTMLElement>): void; onFilter(): void;
  /** Why the grid has no filter menu for this field (its header is hidden, or not shown); null when the link works. */
  filterUnavailable: string | null; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), pivotId = model.pivotId;
  const [menu, setMenu] = useState(false), [editor, setEditor] = useState<"sort" | "grouping" | "settings" | null>(null);
  const button = useRef<HTMLButtonElement>(null), root = useRef<HTMLDivElement>(null);
  /**
   * A menu action may move or remove this item (and its menu button). Focus follows the field once the command settles
   * and the panel re-renders: to its options button in the destination area after a move, to the same button after
   * Move up/down, and to its checkbox in the field list after Remove (the field list row always exists, unlike a
   * neighbouring item). An entry that opens an inline editor which focused itself as it mounted (numeric grouping)
   * keeps that focus: the menu returns focus on the next frame, after the editor took it.
   */
  const action = useRef<{done: Promise<unknown>; panel: HTMLElement | null; target(panel: HTMLElement): HTMLElement | null | undefined} | null>(null);
  const act = (command: WorkbookPivotEditorCommand | null, target: (panel: HTMLElement) => HTMLElement | null | undefined) => {
    // The panel is captured now: the command may settle, and this item unmount, before focus is restored.
    action.current = {done: run(command), panel: button.current?.closest<HTMLElement>("[data-testid='workbook-pivot-panel']") ?? null, target};
  };
  const menuButtonIn = (panel: HTMLElement, toArea: string) => Array.from(panel.querySelectorAll<HTMLElement>(`[data-pivot-drop-area="${toArea}"] [data-pivot-field]`))
    .filter(element => element.dataset.pivotField === item.fieldId).at(-1)?.querySelector<HTMLElement>("[data-testid^='workbook-pivot-item-menu-']");
  const ownButton = (panel: HTMLElement) => Array.from(panel.querySelectorAll<HTMLElement>("[data-testid^='workbook-pivot-item-menu-']"))
    .find(element => element.dataset.testid === `workbook-pivot-item-menu-${item.id}`);
  const returnFocus = () => {
    const pending = action.current, panel = pending?.panel;
    action.current = null;
    if (!pending || !panel) {
      const focused = document.activeElement;
      if (focused && focused !== button.current && root.current?.contains(focused)) return;
      button.current?.focus(); return;
    }
    void pending.done.then(() => new Promise(resolve => requestAnimationFrame(resolve))).then(() => {
      const target = pending.target(panel) ?? (button.current?.isConnected ? button.current : null);
      target?.focus();
    });
  };
  const checkbox = (panel: HTMLElement) => Array.from(panel.querySelectorAll<HTMLElement>("[data-testid^='workbook-pivot-field-']"))
    .find(row => row.dataset.testid === `workbook-pivot-field-${item.fieldId}`)?.querySelector<HTMLElement>("input[type='checkbox']");
  const axis = area === "rows" || area === "columns";
  const axisFields = axis ? model.axisFields.filter(field => field.sourceFieldId === item.fieldId) : [];
  const grouping = axis && (item.manualGroupingAvailable || !!item.numericGrouping || !!item.dateGrouping);
  const measure = area === "values" ? model.measures.find(measure => measure.id === item.id) : undefined;
  const close = (open: boolean) => {if (!open) setEditor(null);};
  // Test hooks: which editors each menu entry opens, so a test can reach an editor by its section id.
  const sortIds = axisFields.map(field => `workbook-pivot-axis-presentation-${field.id}`).join(" ");
  const groupingIds = [item.manualGroupingAvailable && `workbook-pivot-manual-grouping-${item.fieldId}`, item.numericGrouping && `workbook-pivot-numeric-grouping-${item.fieldId}`,
    item.dateGrouping && `workbook-pivot-date-grouping-${item.fieldId}`].filter(Boolean).join(" ");
  return <div ref={root} className="flex min-w-0 flex-col gap-1 rounded-control bg-surface-muted" data-testid={`workbook-pivot-item-${item.id}`} data-pivot-drop-item={item.id} data-pivot-field={item.fieldId}
    data-pivot-editors={`${sortIds} ${groupingIds}`.trim() || undefined}>
    <div className="flex min-w-0 items-center">
      <IconButton size="sm" className="cursor-grab touch-none" label={`${t("pivotTable.moveTo")} ${item.name}`} data-testid={`pivot-drag-item-${item.id}`} onPointerDown={onDragStart}><DragHandleIcon /></IconButton>
      <span className="min-w-0 flex-1 truncate text-control" title={item.name}>{item.name}</span>
      {area !== "values" ? <IconButton size="sm" label={filterUnavailable ?? t("pivotTable.filterInGrid", {label: item.name})} disabled={!model.enabled || !!filterUnavailable}
        onClick={onFilter}><FilterIcon /></IconButton> : null}
      <IconButton ref={button} size="sm" label={t("pivotTable.fieldOptions", {label: item.name})} aria-haspopup="menu" aria-expanded={menu}
        data-testid={`workbook-pivot-item-menu-${item.id}`} onClick={() => setMenu(open => !open)}><MoreIcon /></IconButton>
    </div>
    <PopoverMenu open={menu} anchorRef={button} onClose={() => setMenu(false)} returnFocus={returnFocus} align="end" initialFocus="first" label={t("pivotTable.fieldOptions", {label: item.name})} popoverClassName="w-56">
      <MenuItem disabled={!item.moveEarlierCommand} onClick={() => act(item.moveEarlierCommand, ownButton)}>{t("pivotTable.moveUp")}</MenuItem>
      <MenuItem disabled={!item.moveLaterCommand} onClick={() => act(item.moveLaterCommand, ownButton)}>{t("pivotTable.moveDown")}</MenuItem>
      <MenuSeparator />
      {item.moveCommands.map(option => <MenuItem key={option.area} disabled={!option.command} testId={`workbook-pivot-item-move-${item.id}-${option.area}`}
        onClick={() => act(option.command, panel => menuButtonIn(panel, option.area))}>{t("pivotTable.moveToArea", {area: t(PIVOT_AREA_LABELS[option.area])})}</MenuItem>)}
      {measure || axisFields.length || grouping ? <MenuSeparator /> : null}
      {measure ? <MenuItem testId={`workbook-pivot-item-settings-${item.id}`}
        onClick={event => {event.preventDefault(); setMenu(false); setEditor("settings");}}>{t("pivotTable.valueFieldSettingsAction")}</MenuItem> : null}
      {axisFields.length ? <MenuItem data-pivot-opens={sortIds} onClick={() => setEditor(open => open === "sort" ? null : "sort")}>{t("pivotTable.sortAndSubtotalsAction")}</MenuItem> : null}
      {grouping ? <MenuItem data-pivot-opens={groupingIds} onClick={() => setEditor(open => open === "grouping" ? null : "grouping")}>{t("pivotTable.groupingAction")}</MenuItem> : null}
      <MenuSeparator />
      <MenuItem destructive disabled={!item.removeCommand} onClick={() => act(item.removeCommand, checkbox)}>{t("pivotTable.removeAction")}</MenuItem>
    </PopoverMenu>
    {measure ? <WorkbookPivotMeasureControls key={`${pivotId}:${item.id}`} measure={measure} label={item.name} numberFormatSettings={model.numberFormatSettings}
      session={session} pivotId={pivotId} onCommand={run} onFieldCommand={fieldCommand} displayLanguage={displayLanguage}
      open={editor === "settings"} onOpenChange={close} anchorRef={button} /> : null}
    {editor === "sort" ? axisFields.map(field => <WorkbookPivotAxisPresentationControls key={field.id} session={session} pivotId={pivotId} fieldId={field.id}
      title={field.label === item.name ? t("pivotTable.sortAndSubtotals") : field.label} open onOpenChange={close} onCommand={run} displayLanguage={displayLanguage} />) : null}
    {editor === "grouping" ? <>
      {item.manualGroupingAvailable ? <WorkbookPivotManualGroupingControls session={session} pivotId={pivotId} fieldId={item.fieldId} open onOpenChange={close} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
      {item.numericGrouping ? <WorkbookPivotNumericGroupingControls session={session} pivotId={pivotId} grouping={item.numericGrouping} fieldId={item.fieldId} open onOpenChange={close} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
      {item.dateGrouping ? <Field className="w-full" label={t("pivotTable.groupDates")}>
        <Select data-testid={`workbook-pivot-date-grouping-${item.fieldId}`} value={item.dateGrouping.selectedKey}
          onChange={event => void run(item.dateGrouping!.options.find(option => option.key === event.target.value)?.command ?? null)}>
          {item.dateGrouping.options.map(option => <option key={option.key} value={option.key} disabled={!option.command}>{t(`pivotTable.dateGrouping.${option.key}`)}</option>)}
        </Select>
      </Field> : null}
    </> : null}
  </div>;
}
