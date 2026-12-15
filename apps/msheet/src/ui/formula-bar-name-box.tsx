import { useEffect, useRef, useState } from "react";
import type { WorkbookNameBoxCommitResult } from "./spreadsheet-ui-session";

interface FormulaBarNameBoxProps {
  commitNameBoxValue: (value: string) => WorkbookNameBoxCommitResult | Promise<WorkbookNameBoxCommitResult>;
  isEditing: boolean;
  nameBoxDisplay: string;
  returnFocusToGrid?: () => void;
}

export function FormulaBarNameBox({commitNameBoxValue, isEditing, nameBoxDisplay, returnFocusToGrid}: FormulaBarNameBoxProps) {
  const [isNameBoxFocused, setIsNameBoxFocused] = useState(false);
  const [isNameBoxInvalid, setIsNameBoxInvalid] = useState(false);
  const [nameBoxValue, setNameBoxValue] = useState(nameBoxDisplay);
  const inputRef = useRef<HTMLInputElement>(null), epoch = useRef(0), mounted = useRef(true), suppressBlur = useRef(false);
  const latestDisplay = useRef(nameBoxDisplay); latestDisplay.current = nameBoxDisplay;
  const pending = useRef<{value: string; result: Promise<WorkbookNameBoxCommitResult>} | null>(null);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false; epoch.current++;};}, []);
  useEffect(() => {
    if (isNameBoxFocused) return;
    setNameBoxValue(nameBoxDisplay); setIsNameBoxInvalid(false);
  }, [isNameBoxFocused, nameBoxDisplay]);

  const resetNameBox = () => {setNameBoxValue(latestDisplay.current); setIsNameBoxInvalid(false);};
  const submit = (value: string) => {
    if (pending.current?.value === value) return pending.current.result;
    let result: Promise<WorkbookNameBoxCommitResult>;
    // Invoke synchronously so session captures the selection before a blur's
    // subsequent pointer/focus events can navigate to another cell.
    try {result = Promise.resolve(commitNameBoxValue(value)).catch(() => ({ok: false as const, code: "invalidReference"}));}
    catch {result = Promise.resolve({ok: false as const, code: "invalidReference"});}
    const entry = {value, result}; pending.current = entry;
    void result.then(() => {if (pending.current === entry) pending.current = null;});
    return result;
  };
  const commitDraftValue = async (value: string, preserveInvalidState: boolean) => {
    const id = ++epoch.current, result = await submit(value);
    if (!mounted.current || id !== epoch.current) return;
    if (result.ok) {
      setIsNameBoxInvalid(false);
      if (preserveInvalidState && document.activeElement === inputRef.current) {
        suppressBlur.current = true; inputRef.current?.blur();
        returnFocusToGrid?.();
      }
    } else if (preserveInvalidState) {
      setIsNameBoxInvalid(true);
      requestAnimationFrame(() => {if (mounted.current && id === epoch.current && document.activeElement === inputRef.current) inputRef.current?.select();});
    } else resetNameBox();
  };

  return <input
    ref={inputRef}
    data-testid="active-cell-label"
    aria-label="Name box"
    aria-invalid={isNameBoxInvalid ? "true" : undefined}
    className={`h-7 w-[96px] self-start border-r bg-surface-muted px-2 text-center text-body font-medium outline-none transition-colors ${
      isNameBoxInvalid ? "border-danger/50 text-danger" : "border-border-strong focus:bg-surface"
    } ${isEditing ? "cursor-default text-fg-muted" : "text-fg-secondary"}`}
    disabled={isEditing}
    spellCheck={false}
    title={isEditing ? "Finish editing before using the name box" : "Type a cell reference, range, or name"}
    value={nameBoxValue}
    onChange={event => {epoch.current++; setNameBoxValue(event.target.value); setIsNameBoxInvalid(false);}}
    onFocus={event => {
      setIsNameBoxFocused(true); setIsNameBoxInvalid(false);
      const input = event.currentTarget;
      requestAnimationFrame(() => {if (document.activeElement === input) input.select();});
    }}
    onBlur={event => {
      setIsNameBoxFocused(false);
      if (suppressBlur.current) {suppressBlur.current = false; return;}
      if (event.currentTarget.value !== latestDisplay.current) void commitDraftValue(event.currentTarget.value, false);
      else epoch.current++;
    }}
    onKeyDown={event => {
      if (event.key === "Enter") {event.preventDefault(); void commitDraftValue(event.currentTarget.value, true);}
      if (event.key === "Escape") {
        event.preventDefault(); epoch.current++; resetNameBox(); suppressBlur.current = true; event.currentTarget.blur();
        returnFocusToGrid?.();
      }
    }}
  />;
}
