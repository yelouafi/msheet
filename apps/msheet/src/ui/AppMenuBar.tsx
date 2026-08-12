import { useEffect, useRef, useState, type KeyboardEvent } from "react";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuSeparator,
  MenuShortcut,
} from "./menu-primitives";
import { useUiStrings } from "./ui-i18n";
import type {
  SpreadsheetCommandCategory,
  SpreadsheetCommandRegistryItem,
} from "./use-spreadsheet-command-registry";

const MENU_CATEGORIES: readonly SpreadsheetCommandCategory[] = [
  "file",
  "edit",
  "view",
  "insert",
  "format",
  "data",
];

export function AppMenuBar({
  commands,
}: {
  commands: readonly SpreadsheetCommandRegistryItem[];
}) {
  const { t } = useUiStrings();
  const [openCategory, setOpenCategory] = useState<SpreadsheetCommandCategory | null>(null);
  const triggerRefs = useRef(new Map<SpreadsheetCommandCategory, HTMLButtonElement>());
  const menuRefs = useRef(new Map<SpreadsheetCommandCategory, HTMLDivElement>());
  const focusFirstOnOpenRef = useRef(false);

  const closeMenus = (restoreFocus = false) => {
    const category = openCategory;
    setOpenCategory(null);
    if (restoreFocus && category) {
      requestAnimationFrame(() => triggerRefs.current.get(category)?.focus());
    }
  };

  useEffect(() => {
    if (!openCategory) return undefined;
    const dismiss = () => closeMenus(false);
    const handleKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === "Escape") closeMenus(true);
    };
    document.addEventListener("pointerdown", dismiss);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerdown", dismiss);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [openCategory]);

  useEffect(() => {
    if (!openCategory || !focusFirstOnOpenRef.current) return;
    focusFirstOnOpenRef.current = false;
    focusFirstMenuItem(openCategory);
  }, [openCategory]);

  const getCommands = (category: SpreadsheetCommandCategory) => commands.filter((command) => (
    command.category === category && command.menuVisible !== false
  ));
  const getLabel = (category: SpreadsheetCommandCategory) => (
    getCommands(category)[0]?.categoryLabel ?? category
  );
  const focusFirstMenuItem = (category: SpreadsheetCommandCategory) => {
    requestAnimationFrame(() => {
      menuRefs.current.get(category)
        ?.querySelector<HTMLButtonElement>('button[role^="menuitem"]:not(:disabled)')
        ?.focus();
    });
  };
  const openMenu = (category: SpreadsheetCommandCategory, focusFirst = false) => {
    focusFirstOnOpenRef.current = focusFirst;
    setOpenCategory(category);
  };
  const moveToCategory = (category: SpreadsheetCommandCategory, delta: number) => {
    const index = MENU_CATEGORIES.indexOf(category);
    const next = MENU_CATEGORIES[(index + delta + MENU_CATEGORIES.length) % MENU_CATEGORIES.length];
    if (!next) return;
    triggerRefs.current.get(next)?.focus();
    if (openCategory) openMenu(next, true);
  };
  const handleTriggerKeyDown = (
    event: KeyboardEvent<HTMLButtonElement>,
    category: SpreadsheetCommandCategory,
  ) => {
    if (event.key === "ArrowRight" || event.key === "ArrowLeft") {
      event.preventDefault();
      moveToCategory(category, event.key === "ArrowRight" ? 1 : -1);
    } else if (event.key === "ArrowDown" || event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      openMenu(category, true);
    } else if (event.key === "Escape") {
      event.preventDefault();
      closeMenus(true);
    }
  };
  const handleMenuKeyDown = (
    event: KeyboardEvent<HTMLDivElement>,
    category: SpreadsheetCommandCategory,
  ) => {
    if (event.key === "ArrowRight" || event.key === "ArrowLeft") {
      event.preventDefault();
      moveToCategory(category, event.key === "ArrowRight" ? 1 : -1);
      return;
    }
    handleMenuKeyboardNavigation(event);
  };

  return (
    <div
      className="flex h-7 shrink-0 items-center border-b border-gray-200 bg-white px-2"
      aria-label={t("menu.menubar")}
      data-testid="app-menu-bar"
      role="menubar"
    >
      {MENU_CATEGORIES.map((category) => {
        const categoryCommands = getCommands(category);
        const label = getLabel(category);
        const open = openCategory === category;
        return (
          <div key={category} className="relative h-full" onPointerDown={(event) => event.stopPropagation()}>
            <button
              ref={(node) => {
                if (node) triggerRefs.current.set(category, node);
                else triggerRefs.current.delete(category);
              }}
              type="button"
              role="menuitem"
              aria-controls={`app-menu-${category}`}
              aria-expanded={open}
              aria-haspopup="menu"
              className={`flex h-full items-center rounded px-2.5 text-[12px] outline-none focus-visible:ring-2 focus-visible:ring-green-600/30 ${
                open ? "bg-gray-200 text-gray-900" : "text-gray-700 hover:bg-gray-100"
              }`}
              onClick={() => open ? closeMenus(false) : openMenu(category)}
              onFocus={() => {
                if (openCategory && openCategory !== category) openMenu(category);
              }}
              onKeyDown={(event) => handleTriggerKeyDown(event, category)}
              onPointerEnter={() => {
                if (openCategory && openCategory !== category) openMenu(category);
              }}
            >
              {label}
            </button>
            {open ? (
              <div
                ref={(node) => {
                  if (node) menuRefs.current.set(category, node);
                  else menuRefs.current.delete(category);
                }}
                id={`app-menu-${category}`}
                role="menu"
                aria-label={label}
                className={`absolute left-0 top-full z-[115] mt-px min-w-[230px] ${MENU_SURFACE_CLASS}`}
                data-menu-category={category}
                onKeyDown={(event) => handleMenuKeyDown(event, category)}
              >
                {categoryCommands.map((command, index) => {
                  const previous = categoryCommands[index - 1];
                  const separated = previous && previous.menuGroup !== command.menuGroup;
                  const role = command.radioGroup
                    ? "menuitemradio"
                    : command.checked === undefined
                      ? "menuitem"
                      : "menuitemcheckbox";
                  return (
                    <div key={command.id}>
                      {separated ? <MenuSeparator /> : null}
                      <button
                        type="button"
                        role={role}
                        aria-checked={role === "menuitemcheckbox" || role === "menuitemradio"
                          ? command.checked
                          : undefined}
                        aria-setsize={role === "menuitemradio"
                          ? categoryCommands.filter((item) => item.radioGroup === command.radioGroup).length
                          : undefined}
                        aria-posinset={role === "menuitemradio"
                          ? categoryCommands.filter((item) => item.radioGroup === command.radioGroup)
                              .findIndex((item) => item.id === command.id) + 1
                          : undefined}
                        className={getMenuItemClass({ disabled: !command.enabled })}
                        data-command-id={command.id}
                        disabled={!command.enabled}
                        onClick={() => {
                          closeMenus(false);
                          command.run();
                        }}
                      >
                        {role === "menuitemcheckbox" || role === "menuitemradio" ? (
                          <span className="w-3 text-green-700" aria-hidden>{command.checked ? "✓" : ""}</span>
                        ) : null}
                        <span className="min-w-0 flex-1 whitespace-nowrap">{command.label}</span>
                        {command.shortcut ? <MenuShortcut>{command.shortcut}</MenuShortcut> : null}
                      </button>
                    </div>
                  );
                })}
              </div>
            ) : null}
          </div>
        );
      })}
    </div>
  );
}
