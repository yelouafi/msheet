import {AddIcon, MinusIcon} from "../icons";
import {Fragment, useEffect, useRef, useState, type ComponentType, type ReactNode} from "react";
import {parseWorkbookFontSizeDraft} from "../spreadsheet-ui-session";
import {FormatShortcutButton} from "../toolbar-primitives";
import {cx} from "../kit/class-names";
import {useUiStrings} from "../kit/ui-language";

export interface FontSizeStep {delta: -1 | 1; enabled: boolean}

const formatSize = (size: number, decimalSeparator: string) => String(size).replace(".", decimalSeparator);

/**
 * Font size entry with decrease/increase steps, shared by the toolbar and the conditional-format editor. A typed size
 * follows the session's rules (`parseWorkbookFontSizeDraft`): Enter or blur commits a changed draft, empty text resets
 * the size (`null`), an invalid draft reverts without committing, Escape reverts. `steps` come from the session.
 */
export function FontSizeInput({value, defaultSize, decimalSeparator, steps, disabled = false, highlighted = false, resetKey, StepGroup = Fragment, InputGroup = Fragment, onCommit, onStep}: {
  /** The size shown while no draft is held. */
  value: number; defaultSize: number; decimalSeparator: string; steps: readonly FontSizeStep[];
  disabled?: boolean;
  /** Marks an explicit value (an override in a rule format). */
  highlighted?: boolean;
  /** A change (e.g. the active cell) drops the draft. */
  resetKey?: unknown;
  /** Wraps each step button (the toolbar hides steps in its compact layout). */
  StepGroup?: ComponentType<{children: ReactNode}>;
  /** Wraps the size box (the toolbar moves it to its overflow in narrow windows); the draft is held here, above it. */
  InputGroup?: ComponentType<{children: ReactNode}>;
  onCommit(size: number | null): void; onStep(delta: -1 | 1): void;
}) {
  const {t} = useUiStrings(), label = t("toolbar.fontSize.label");
  const published = formatSize(value, decimalSeparator);
  const [draft, setDraft] = useState(published), dirty = useRef(false);
  useEffect(() => {setDraft(published); dirty.current = false;}, [published, resetKey]);
  const commit = () => {
    if (!dirty.current) return;
    dirty.current = false;
    const parsed = parseWorkbookFontSizeDraft(draft, decimalSeparator);
    if (parsed.status === "invalid" || disabled) {setDraft(published); return;}
    setDraft(formatSize(parsed.status === "reset" ? defaultSize : parsed.fontSize, decimalSeparator));
    onCommit(parsed.status === "reset" ? null : parsed.fontSize);
  };
  const step = (delta: -1 | 1) => {
    const option = steps.find(candidate => candidate.delta === delta);
    return option ? <StepGroup><FormatShortcutButton title={t(delta < 0 ? "toolbar.fontSize.decrease" : "toolbar.fontSize.increase")}
      disabled={disabled || !option.enabled} onClick={() => onStep(delta)}>{delta < 0 ? <MinusIcon /> : <AddIcon />}</FormatShortcutButton></StepGroup> : null;
  };
  return <div className="flex items-center gap-1">
    {step(-1)}
    <InputGroup><input aria-label={label} title={label} inputMode="decimal" disabled={disabled} value={draft}
      className={cx("h-control w-11 rounded-control border bg-surface px-1 text-center text-body text-fg outline-none focus:border-accent disabled:opacity-40",
        highlighted ? "border-accent" : "border-border-strong")}
      onChange={event => {dirty.current = true; setDraft(event.target.value);}} onBlur={commit}
      onKeyDown={event => {
        if (event.key === "Enter") {event.preventDefault(); commit(); event.currentTarget.blur();}
        if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); dirty.current = false; setDraft(published); event.currentTarget.blur();}
      }} /></InputGroup>
    {step(1)}
  </div>;
}
