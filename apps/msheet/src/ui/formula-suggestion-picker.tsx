import { useEffect, useId, useLayoutEffect, useRef, useState } from "react";
import { ChevronDownIcon } from "./icons";
import { ToolButton, useDismissibleMenu } from "./toolbar-primitives";
import { handleMenuKeyboardNavigation } from "./menu-primitives";
import { focusMenuElement, getFocusableMenuElements } from "./menu-keyboard";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

interface FormulaSuggestionOption<T> {id: string; label: string; enabled: boolean; shortcut?: string; command: T;}

const FORMULA_SUGGESTION_COMMAND_IDS = [
  "formula-suggestion-sum",
  "formula-suggestion-average",
  "formula-suggestion-count",
  "formula-suggestion-min",
  "formula-suggestion-max",
] as const;

const VIEWPORT_PADDING = 8;
const MENU_GAP = 4;

export function FormulaSuggestionPicker<T>({commands, displayLanguage, onCommand}: {
  commands: readonly FormulaSuggestionOption<T>[]; displayLanguage?: DisplayLanguageSetting; onCommand: (command: T) => void;
}) {
  const {t} = getUiStrings(displayLanguage);
  const [open, setOpen] = useState(false);
  const [menuPosition, setMenuPosition] = useState<{ left: number; top: number } | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const focusOnOpenRef = useRef<"first" | "last">("first");
  const menuId = useId();
  useDismissibleMenu(open, rootRef, setOpen, triggerRef);

  useLayoutEffect(() => {
    if (!open) {
      setMenuPosition(null);
      return undefined;
    }

    const positionMenu = () => {
      const trigger = triggerRef.current;
      const menu = menuRef.current;
      if (!trigger || !menu) return;

      const triggerRect = trigger.getBoundingClientRect();
      const menuWidth = menu.offsetWidth;
      const menuHeight = menu.offsetHeight;
      const maxLeft = Math.max(VIEWPORT_PADDING, window.innerWidth - menuWidth - VIEWPORT_PADDING);
      const left = Math.min(
        Math.max(VIEWPORT_PADDING, triggerRect.right - menuWidth),
        maxLeft,
      );
      const preferredTop = triggerRect.bottom + MENU_GAP;
      const top = preferredTop + menuHeight <= window.innerHeight - VIEWPORT_PADDING
        ? preferredTop
        : Math.max(VIEWPORT_PADDING, triggerRect.top - menuHeight - MENU_GAP);
      setMenuPosition((current) => (
        current?.left === left && current.top === top ? current : { left, top }
      ));
    };

    positionMenu();
    window.addEventListener("resize", positionMenu);
    window.addEventListener("scroll", positionMenu, true);
    return () => {
      window.removeEventListener("resize", positionMenu);
      window.removeEventListener("scroll", positionMenu, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return undefined;
    const frame = requestAnimationFrame(() => {
      const items = menuRef.current ? getFocusableMenuElements(menuRef.current) : [];
      focusMenuElement(
        focusOnOpenRef.current === "last" ? items[items.length - 1] : items[0],
      );
      focusOnOpenRef.current = "first";
    });
    return () => cancelAnimationFrame(frame);
  }, [open]);

  const options = FORMULA_SUGGESTION_COMMAND_IDS.flatMap((id) => {
    const command = commands.find((candidate) => candidate.id === id);
    return command ? [command] : [];
  });
  const primary = options[0];
  if (!primary) return null;

  const select = (command: FormulaSuggestionOption<T>) => {
    if (!command.enabled) return;
    setOpen(false);
    onCommand(command.command);
  };

  return (
    <div ref={rootRef} className="relative inline-flex">
      <ToolButton
        commandId={primary.id}
        disabled={!primary.enabled}
        title={`${primary.label} (Alt+=)`}
        onClick={() => select(primary)}
        className="rounded-r-none px-1.5"
      >
        <span aria-hidden className="select-none text-[17px] leading-none">∑</span>
      </ToolButton>
      <button
        ref={triggerRef}
        type="button"
        aria-controls={menuId}
        aria-expanded={open}
        aria-haspopup="menu"
        aria-label={t("formulaSuggestions.options")}
        className="flex h-[26px] w-4 items-center justify-center rounded-r border-l border-gray-300 text-gray-600 hover:bg-gray-200 disabled:cursor-not-allowed disabled:text-gray-400"
        disabled={!primary.enabled}
        title={t("formulaSuggestions.options")}
        onClick={() => {
          focusOnOpenRef.current = "first";
          setOpen((value) => !value);
        }}
        onKeyDown={(event) => {
          if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
          event.preventDefault();
          focusOnOpenRef.current = event.key === "ArrowUp" ? "last" : "first";
          setOpen(true);
        }}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label={t("formulaSuggestions.options")}
          className="fixed z-50 min-w-[176px] max-w-[calc(100vw-16px)] overflow-hidden rounded-md border border-gray-300 bg-white py-1 text-[12px] text-gray-800 shadow-[0_10px_24px_rgba(15,23,42,0.18)]"
          data-testid="toolbar-formula-suggestion-menu"
          style={{
            left: menuPosition?.left ?? VIEWPORT_PADDING,
            top: menuPosition?.top ?? VIEWPORT_PADDING,
            visibility: menuPosition ? "visible" : "hidden",
          }}
          onKeyDown={(event) => {
            if (event.key === "Escape") return;
            event.stopPropagation();
            handleMenuKeyboardNavigation(event);
          }}
        >
          {options.map((option) => (
            <button
              key={option.id}
              type="button"
              data-command-id={option.id}
              role="menuitem"
              aria-label={option.label}
              disabled={!option.enabled}
              className={`flex h-8 w-full items-center justify-between gap-4 px-3 text-left ${
                option.enabled
                  ? "hover:bg-blue-50 focus:bg-blue-50 focus:outline-none"
                  : "cursor-not-allowed text-gray-400"
              }`}
              onClick={() => select(option)}
            >
              <span>{option.label}</span>
              {option.shortcut ? <span className="text-[10px] text-gray-400">{option.shortcut}</span> : null}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}
