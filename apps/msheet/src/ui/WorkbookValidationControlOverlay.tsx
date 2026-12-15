import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useRef, useState} from "react";
import type {WorkbookValidationControlOverlayViewModel} from "./spreadsheet-ui-renderer";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {getDataValidationSourceErrorMessage} from "./data-validation-source-error";
import {ChevronDownIcon, CheckIcon} from "./icons";

type Model = NonNullable<WorkbookValidationControlOverlayViewModel>;
interface Props {
  model: WorkbookValidationControlOverlayViewModel;
  displayLanguage?: DisplayLanguageSetting;
  dispatchCommand: (command: Model["readModel"]["options"][number]["command"]) => Promise<{readonly status: string; readonly message?: string}>;
  onError: (error: unknown) => void;
  returnFocusToGrid: () => void;
}
export function WorkbookValidationControlOverlay(props: Props) {
  return props.model ? <ValidationList key={props.model.id} {...props} model={props.model} /> : null;
}
function ValidationList({model, displayLanguage, dispatchCommand, onError, returnFocusToGrid}: Props & {model: Model}) {
  const {t} = getUiStrings(displayLanguage), read = model.readModel;
  const [open, setOpen] = useState(false), [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const root = useRef<HTMLDivElement>(null), trigger = useRef<HTMLButtonElement>(null), options = useRef<(HTMLButtonElement | null)[]>([]);
  const busy = useRef(false), active = useMountedRef();
  useEffect(() => {
    if (!open) return;
    options.current[Math.max(0, read.options.findIndex(option => option.selected))]?.focus();
    const outside = (event: PointerEvent) => {if (event.target instanceof Node && !root.current?.contains(event.target)) setOpen(false);};
    document.addEventListener("pointerdown", outside);
    return () => document.removeEventListener("pointerdown", outside);
  }, [open]);
  useEffect(() => {if (open && !pending && error) options.current[0]?.focus();}, [open, pending, error]);
  const choose = async (index: number) => {
    if (busy.current) return;
    const option = read.options[index]; if (!option) return;
    busy.current = true; setPending(true); setError(undefined);
    try {
      const result = await dispatchCommand(option.command);
      if (!active.current) return;
      if (result.status === "rejected") setError(result.message ?? t("dataValidation.applyFailed"));
      else {setOpen(false); returnFocusToGrid();}
    } catch (failure) {
      if (active.current) {setError(t("dataValidation.applyFailed")); onError(failure);}
    } finally {if (active.current) {busy.current = false; setPending(false);}}
  };
  const sourceError = read.sourceError ? getDataValidationSourceErrorMessage({code: read.sourceError, message: ""}, t) : read.readError;
  return <div ref={root} onPointerDown={event => event.stopPropagation()} onKeyDown={event => {
    if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); setOpen(false); trigger.current?.focus();}
  }}>
    {read.kind === "list" ? <div style={{...model.paneRect, position: "absolute", overflow: "hidden", pointerEvents: "none", zIndex: 3}}>
      <button ref={trigger} type="button" aria-label={t("dataValidation.openDropdown")} title={t("dataValidation.openDropdown")} aria-haspopup="menu" aria-expanded={open}
        disabled={!read.enabled || pending} data-testid="workbook-validation-dropdown"
        style={{...model.buttonRect, position: "absolute", pointerEvents: "auto"}}
        className="flex items-center justify-center rounded-sm border border-fg-muted bg-surface text-fg-secondary disabled:opacity-50"
        onClick={() => {setOpen(!open); setError(undefined);}} onKeyDown={event => {
          if (event.key === "ArrowDown") {event.preventDefault(); setOpen(true);}
        }}><ChevronDownIcon /></button>
    </div> : null}
    {open ? <div role="menu" aria-label={t("dataValidation.dropdownLabel")} aria-busy={pending}
      data-testid="workbook-validation-menu" style={{...model.menuRect, position: "absolute", pointerEvents: "auto", overflowY: "auto", zIndex: 6}}
      className="rounded-md border border-border-strong bg-surface py-1 text-xs text-fg shadow-popover"
      onKeyDown={event => {
        const current = options.current.indexOf(document.activeElement as HTMLButtonElement);
        const next = event.key === "ArrowDown" ? Math.min(read.options.length - 1, current + 1)
          : event.key === "ArrowUp" ? Math.max(0, current - 1) : event.key === "Home" ? 0 : event.key === "End" ? read.options.length - 1 : null;
        if (next !== null) {event.preventDefault(); options.current[next]?.focus();}
        if (event.key === "Tab") {event.preventDefault(); setOpen(false); returnFocusToGrid();}
      }}>
      {error ? <p role="alert" className="px-2 py-1 text-danger">{error}</p> : null}
      {read.options.map((option, index) => <button key={option.value} ref={element => {options.current[index] = element;}}
        type="button" role="menuitemradio" aria-checked={option.selected} disabled={pending || !read.enabled}
        className="flex h-7 w-full items-center gap-2 whitespace-nowrap px-2 text-left hover:bg-accent-subtle focus:bg-accent-subtle focus:outline-none disabled:opacity-50"
        onClick={() => {void choose(index);}}><span className="h-4 w-4 shrink-0">{option.selected ? <CheckIcon /> : null}</span>{option.label}</button>)}
    </div> : null}
    {(!open && error || sourceError || !open && read.inputMessage) ? <div role={error || sourceError ? "alert" : "note"} data-testid="workbook-validation-input-help"
      style={{...model.messageRect, position: "absolute", pointerEvents: "none", overflow: "hidden", zIndex: 7}}
      className="rounded border border-warning/30 bg-warning-subtle px-2 py-1 text-xs text-warning shadow-sm">
      {error || sourceError || <>{read.inputMessage?.title && <strong className="block">{read.inputMessage.title}</strong>}{read.inputMessage?.message}</>}
    </div> : null}
  </div>;
}
