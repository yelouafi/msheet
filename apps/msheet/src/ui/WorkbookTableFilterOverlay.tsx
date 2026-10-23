import { useEffect, useMemo, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { WorkbookTableFilterOverlayViewModel } from "./spreadsheet-ui-renderer";
import { getWorkbookFilterColorsReadModel, getWorkbookFilterMenuReadModel, createWorkbookTableFilterSelectionCommand, createWorkbookTableFilterConditionCommand,
  type FilterMenuConditionDraft, type FilterMenuConditionRelation, type WorkbookSession, type WorkbookSessionSnapshot, type WorkbookFilterCommand } from "./spreadsheet-ui-session";
import { resolveDisplayLanguage, type DisplayLanguageSetting } from "./display-language";
import { getUiMessage, type UiMessageKey } from "./ui-messages";
import { FilterValueChecklist } from "./filter-value-checklist";
import { getConditionOperatorLabel } from "./filter-header-menu-utils";
import { getFilterHeaderStatusIcon } from "./filter-header-status-icon";
import { getFocusableMenuElements } from "./menu-keyboard";
import { Button } from "./kit/Button";
import { Checkbox } from "./kit/Checkbox";
import { Select, TextInput } from "./kit/inputs";
import { Popover } from "./kit/Popover";
import { navigateMenu } from "./kit/use-menu";

interface Props {
  models: readonly WorkbookTableFilterOverlayViewModel[];
  snapshot: WorkbookSessionSnapshot;
  displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: WorkbookFilterCommand): ReturnType<WorkbookSession["execute"]>;
  readSnapshot: WorkbookSession["snapshot"];
  onError(error: unknown): void;
}
type OpenMenu = {pending: {current: boolean}; snapshot: WorkbookSessionSnapshot; id: string; workbook: WorkbookSessionSnapshot["workbook"]; trigger: HTMLButtonElement;
  model: ReturnType<typeof getWorkbookFilterMenuReadModel>};

export function WorkbookTableFilterOverlay({models, snapshot, displayLanguage, dispatchCommand, readSnapshot, onError}: Props) {
  const [open, setOpen] = useState<OpenMenu | null>(null);
  const active = open && (open.workbook === snapshot.workbook || open.pending.current) ? models.find(model => model.id === open.id && model.readModel.enabled) : undefined;
  useEffect(() => {if (open && !active) setOpen(null);}, [open, active]);
  const language = resolveDisplayLanguage({displayLanguage});
  return <>{models.map(model => <div key={model.id} style={{...model.paneRect, position: "absolute", pointerEvents: "none", overflow: "hidden", zIndex: 3}}>
    <button type="button" disabled={!model.readModel.enabled} data-testid={`workbook-table-filter-${model.readModel.cell.col}`}
      data-filtered={model.readModel.filtered} data-sorted={!!model.readModel.sort}
      aria-label={getUiMessage(language, "filterMenu.columnButton", {label: model.readModel.label})}
      title={getUiMessage(language, "filterMenu.columnButton", {label: model.readModel.label})}
      aria-haspopup="dialog" aria-expanded={open?.id === model.id && !!active}
      style={{...model.buttonRect, position: "absolute", pointerEvents: "auto", display: "flex", alignItems: "center", justifyContent: "center",
        border: "1px solid var(--color-fg-muted)", borderRadius: 2, padding: 0, background: model.readModel.filtered || model.readModel.sort ? "var(--color-accent-subtle)" : "var(--color-surface)", color: "var(--color-accent)"}}
      onPointerDown={event => event.stopPropagation()}
      onClick={event => {
        event.stopPropagation();
        if (open?.id === model.id) {setOpen(null); return;}
        try {setOpen({pending: {current: false}, snapshot, id: model.id, workbook: snapshot.workbook, trigger: event.currentTarget,
          model: getWorkbookFilterMenuReadModel(snapshot, model.readModel.target)});}
        catch (error) {onError(error);}
      }}>{getFilterHeaderStatusIcon(model.readModel)}</button>
  </div>)}
    {open && active && <FilterMenu key={open.id} open={open} anchor={active} language={language}
      close={restore => {setOpen(null); if (restore && open.trigger.isConnected) open.trigger.focus({preventScroll: true});}}
      dispatchCommand={command => {void dispatchCommand(command).catch(onError);}}
      autoApply={async command => {
        if (readSnapshot().workbook !== open.workbook || open.pending.current) return;
        open.pending.current = true;
        try {
          const result = await dispatchCommand(command), latest = readSnapshot();
          const owned = result.status === "committed" ? result.commit.before === open.workbook && result.commit.after === latest.workbook
            : result.status === "unchanged" && result.snapshot === latest.workbook && latest.workbook === open.workbook;
          const refreshed = owned ? {...open, snapshot: latest, workbook: latest.workbook,
            model: getWorkbookFilterMenuReadModel(latest, active.readModel.target)} : null;
          setOpen(current => current === open ? refreshed : current);
        } catch (error) {setOpen(current => current === open ? null : current); onError(error);}
        finally {open.pending.current = false;}
      }} />}
  </>;
}

/**
 * The column filter popover: a kit Popover dialog anchored to the header button (placed from the renderer's view
 * model), rendered on the body so the grid's stacking and clipping do not apply. It closes on Escape (focus returns to
 * the header button), an outside press or an outside wheel/scroll, as the grid does not move it with its scrolling.
 */
function FilterMenu({open, anchor, language, close, dispatchCommand, autoApply}: {open: OpenMenu; anchor: WorkbookTableFilterOverlayViewModel;
  language: ReturnType<typeof resolveDisplayLanguage>; close(restore: boolean): void; dispatchCommand(command: WorkbookFilterCommand): void; autoApply(command: WorkbookFilterCommand): Promise<void>}) {
  const model = open.model, menu = useRef<HTMLDivElement>(null), trigger = useMemo(() => ({current: open.trigger}), [open.trigger]);
  const [automatic, setAutomatic] = useState(true), [draftVersion, setDraftVersion] = useState(0), [busy, setBusy] = useState(false);
  const appliedVersion = useRef(0);
  const changed = () => setDraftVersion(version => version + 1);
  const [keys, setKeys] = useState(() => new Set(model.status === "available" ? model.options.filter(option => option.selected).map(option => option.key) : []));
  const [search, setSearch] = useState("");
  const [mode, setMode] = useState<"values" | "conditions" | "color">(anchor.readModel.criterion?.type === "color" ? "color" : model.status === "available" ? model.conditions.initialMode : "values");
  const [conditions, setConditions] = useState(() => model.status === "available" ? {
    firstCondition: model.conditions.firstCondition, secondCondition: model.conditions.secondCondition, relation: model.conditions.relation,
  } : {firstCondition: {operator: "chooseOne" as const, value: ""}, secondCondition: {operator: "chooseOne" as const, value: ""}, relation: "and" as const});
  const colors = useMemo(() => mode === "color" ? getWorkbookFilterColorsReadModel(open.snapshot,
    anchor.readModel.target) : null, [mode, open, anchor.readModel.target]);
  const [colorKey, setColorKey] = useState<string | null>(null);
  const selectedColor = colors?.status === "available" ? colors.options.find(option => colorKey === null ? option.selected : option.key === colorKey) : undefined;
  const applyCommand = mode === "color" ? selectedColor?.filterEnabled ? selectedColor.filterCommand : null : mode === "conditions" ? createWorkbookTableFilterConditionCommand(model, conditions)
    : createWorkbookTableFilterSelectionCommand(model, [...keys]);
  useEffect(() => {
    if (!automatic || busy || appliedVersion.current === draftVersion || !applyCommand) return;
    appliedVersion.current = draftVersion; setBusy(true);
    void autoApply(applyCommand).finally(() => setBusy(false));
  }, [automatic, draftVersion, applyCommand, autoApply, busy]);
  const t = (key: UiMessageKey) => getUiMessage(language, key);
  useEffect(() => {
    // The values checklist focuses its search box itself.
    if (model.status !== "available") menu.current?.focus();
    else if (mode === "color") menu.current?.querySelector<HTMLElement>("input")?.focus();
    else if (mode === "conditions") menu.current?.querySelector<HTMLElement>("select")?.focus();
  }, [open.id, model.status]);
  const dispatch = (command: WorkbookFilterCommand | null) => {if (command) {close(true); dispatchCommand(command);}};
  const options = model.status === "available" ? model.options.map(option => ({...option,
    label: option.criterion.type === "blank" ? t("filterMenu.blanks") : option.label})) : [];
  const visible = options.filter(option => option.label.toLocaleLowerCase(language).includes(search.toLocaleLowerCase(language)));
  return createPortal(<Popover open anchorRef={trigger} dialog label={getUiMessage(language, "filterMenu.optionsForColumn", {label: anchor.readModel.label})}
    testId="workbook-table-filter-menu" busy={busy} dismissOnOutsideScroll className="w-65" onClose={() => close(false)}
    onReturnFocus={() => {if (open.trigger.isConnected) open.trigger.focus({preventScroll: true});}}>
    <div ref={menu} tabIndex={-1} className="p-3 text-body text-fg outline-none" onPointerDown={event => event.stopPropagation()}
      onKeyDown={event => {if (!event.shiftKey) navigateMenu(event, {items: getFocusableMenuElements(event.currentTarget)});}}>
      {!anchor.readModel.filterEnabled && <p role="status" className="mb-2 text-caption">{t("filterMenu.filterProtected")}</p>}
      {!anchor.readModel.sortEnabled && <p role="status" className="mb-2 text-caption">{t(anchor.readModel.sortProtection === "calculationLimit" ? "filterMenu.sortLimit" : anchor.readModel.sortProtection === "empty" ? "filterMenu.sortEmpty" : "filterMenu.sortProtected")}</p>}
      <div className="mb-2 flex gap-2">{anchor.readModel.sortOptions.map(option => <Button key={option.order} size="sm"
        disabled={busy || !anchor.readModel.sortEnabled} aria-pressed={anchor.readModel.sort?.kind === "value" && anchor.readModel.sort.order === option.order} data-testid={`workbook-table-sort-${option.order}`}
        onClick={() => dispatch(option.command)}>{t(option.order === "asc" ? "filterMenu.sortAscending" : "filterMenu.sortDescending")}</Button>)}</div>
      <Button variant="ghost" size="sm" className="mb-2" data-testid="workbook-table-filter-clear" disabled={busy || !anchor.readModel.filterEnabled} onClick={() => dispatch(anchor.readModel.clearCommand)}>{t("filterMenu.clearFilter")}</Button>
      <div className="mb-2 flex gap-2">{(["values", "conditions", "color"] as const).map(value =>
        <Button key={value} size="sm" variant={mode === value ? "primary" : "secondary"} disabled={value !== "color" && model.status !== "available"} aria-pressed={mode === value} data-testid={`workbook-table-filter-mode-${value}`}
          onClick={() => {setMode(value); changed();}}>
          {t(value === "values" ? "filterMenu.valuesMode" : value === "conditions" ? "filterMenu.conditionsMode" : "filterMenu.colorMode")}</Button>)}</div>
      {mode === "color" ? colors?.status === "available" ? <div className="space-y-2">
        {(["bgColor", "textColor"] as const).map(target => <fieldset key={target}>
          <legend className="font-medium">{t(target === "bgColor" ? "filterMenu.cellColor" : "filterMenu.textColor")}</legend>
          {colors.options.filter(option => option.target === target).map((option, index) => <div key={option.key} className="flex items-center justify-between gap-2 py-1">
            <label className="flex min-w-0 items-center gap-2"><input type="radio" name="workbook-table-color" className="accent-accent"
              data-testid={`workbook-table-filter-color-${target}-${index}`} checked={selectedColor?.key === option.key}
              disabled={busy || !option.filterEnabled} onChange={() => {setColorKey(option.key); changed();}} />
              <span aria-hidden="true" className="h-4 w-4 shrink-0 rounded-control border border-border-strong" style={{backgroundColor: option.color ?? "transparent"}} />
              <span>{option.color ?? t(target === "textColor" ? "filterMenu.automatic" : "filterMenu.noColor")}</span>
            </label>
            <Button size="sm" data-testid={`workbook-table-sort-color-${target}-${index}`}
              disabled={busy || !option.sortEnabled} aria-label={getUiMessage(language, "filterMenu.sortByColorOption", {kind: t(target === "bgColor" ? "filterMenu.cellColor" : "filterMenu.textColor"), color: option.color ?? t(target === "textColor" ? "filterMenu.automatic" : "filterMenu.noColor")})}
              onClick={() => dispatch(option.sortCommand)}>{t("filterMenu.sortSection")}</Button>
          </div>)}
        </fieldset>)}
      </div> : <p role="status">{t("filterMenu.colorsUnavailable")}</p> : model.status === "available" && mode === "conditions" ? <fieldset disabled={busy || !anchor.readModel.filterEnabled} className="space-y-2">
        {(["firstCondition", "secondCondition"] as const).map((key, index) => {
          const condition = conditions[key], needsValue = model.conditions.operators.find(option => option.operator === condition.operator)?.needsValue ?? false;
          const update = (draft: FilterMenuConditionDraft) => {setConditions(current => ({...current, [key]: draft})); changed();};
          return <div key={key}>
            {index === 1 && <Select disabled={busy || !anchor.readModel.filterEnabled} className="mb-2" aria-label={t("filterMenu.conditionRelation")}
              data-testid="workbook-table-filter-relation" value={conditions.relation}
              onChange={event => {setConditions(current => ({...current, relation: event.target.value as FilterMenuConditionRelation})); changed();}}>
              <option value="and">{t("filterMenu.and")}</option><option value="or">{t("filterMenu.or")}</option></Select>}
            <Select disabled={busy || !anchor.readModel.filterEnabled} className="w-full" data-testid={`workbook-table-filter-condition-${index}-operator`}
              aria-label={getUiMessage(language, "filterMenu.operatorLabel", {label: anchor.readModel.label})} value={condition.operator}
              onChange={event => update({operator: event.target.value as FilterMenuConditionDraft["operator"], value: condition.value})}>
              <option value="chooseOne">{t("filterMenu.chooseOne")}</option>
              {model.conditions.operators.map(option => <option key={option.operator} value={option.operator}>{getConditionOperatorLabel(t, option.operator)}</option>)}
            </Select>
            <TextInput className="mt-1 w-full" data-testid={`workbook-table-filter-condition-${index}-value`}
              aria-label={getUiMessage(language, "filterMenu.valueLabel", {label: anchor.readModel.label})} disabled={busy || !anchor.readModel.filterEnabled || !needsValue}
              placeholder={t(model.columnValueType === "date" ? "filterMenu.datePlaceholder" : "filterMenu.valuePlaceholder")}
              value={condition.value} onChange={event => update({...condition, value: event.target.value})} />
          </div>;
        })}
      </fieldset> : model.status === "available" ? <FilterValueChecklist disabled={busy || !anchor.readModel.filterEnabled} ariaLabel={getUiMessage(language, "filterMenu.searchLabel", {label: anchor.readModel.label})}
        filteredOptions={visible} maxListHeight={180} noMatchesLabel={t("filterMenu.noMatches")} search={search}
        searchPlaceholder={t("filterMenu.searchPlaceholder")} selectAllLabel={t("filterMenu.selectAllCheckbox")} selectedKeys={keys}
        testIds={{search: "workbook-table-filter-search", selectAll: "workbook-table-filter-all", option: index => `workbook-table-filter-value-${index}`}}
        onSearchChange={setSearch} onToggleAllVisible={checked => {setKeys(current => {const next = new Set(current); visible.forEach(option => checked ? next.add(option.key) : next.delete(option.key)); return next;}); changed();}}
        onToggleOption={(key, checked) => {setKeys(current => {const next = new Set(current); if (checked) next.add(key); else next.delete(key); return next;}); changed();}} />
        : <p role="status">{t("filterMenu.valuesUnavailable")}</p>}
      <Checkbox className="mt-3" data-testid="workbook-table-filter-auto-apply" label={t("filterMenu.autoApply")}
        disabled={busy || !anchor.readModel.filterEnabled} checked={automatic} onChange={event => setAutomatic(event.target.checked)} />
      <div className="mt-3 flex justify-end gap-2"><Button size="sm" onClick={() => close(true)}>{t("filterMenu.cancel")}</Button>
        <Button size="sm" variant="primary" disabled={!applyCommand || busy}
          data-testid="workbook-table-filter-apply" onClick={() => dispatch(applyCommand)}>{t("filterMenu.apply")}</Button></div>
    </div>
  </Popover>, document.body);
}
