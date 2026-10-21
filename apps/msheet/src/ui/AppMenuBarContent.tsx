import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type KeyboardEvent,
} from "react";
import {
  APP_MENU_CATEGORIES,
  APP_MENU_DEFINITIONS,
  type AppMenuNode,
} from "./app-menu-schema";
import { AppMenuIconSlot } from "./app-menu-icons";
import { MenuSubmenu } from "./MenuSubmenu";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuSeparator,
  MenuShortcut,
} from "./menu-primitives";
import type {getUiStrings, UiMessageKey} from "./ui-messages";
export interface AppMenuCommand {
  id: string;
  label: string;
  enabled: boolean;
  disabledReason?: string;
  checked?: boolean;
  radioGroup?: string;
  shortcut?: string;
  run: () => void;
}

type AppMenuCategory = (typeof APP_MENU_CATEGORIES)[number];
const APP_MENU_WIDTH = 252;

type ResolvedAppMenuNode =
  | { kind: "command"; command: AppMenuCommand; label: string }
  | { kind: "separator" }
  | { kind: "submenu"; id: string; label: string; items: readonly ResolvedAppMenuNode[] };

function resolveMenuNodes(
  nodes: readonly AppMenuNode[],
  commandsById: ReadonlyMap<string, AppMenuCommand>,
  translate: (key: UiMessageKey) => string,
): ResolvedAppMenuNode[] {
  const resolved: ResolvedAppMenuNode[] = [];

  for (const node of nodes) {
    if (node.kind === "command") {
      const registryCommand = commandsById.get(node.commandId);
      if (registryCommand) {
        resolved.push({
          kind: "command",
          command: registryCommand,
          label: node.labelKey ? translate(node.labelKey) : registryCommand.label,
        });
      }
      continue;
    }

    if (node.kind === "submenu") {
      const items = resolveMenuNodes(node.items, commandsById, translate);
      if (items.length > 0) {
        resolved.push({ kind: "submenu", id: node.id, label: translate(node.labelKey), items });
      }
      continue;
    }

    if (resolved.length > 0 && resolved[resolved.length - 1]?.kind !== "separator") {
      resolved.push(node);
    }
  }

  if (resolved[resolved.length - 1]?.kind === "separator") resolved.pop();
  return resolved;
}

function AppMenuList({
  category,
  items,
  ownerId,
  onRunCommand,
}: {
  category: AppMenuCategory;
  items: readonly ResolvedAppMenuNode[];
  ownerId: string;
  onRunCommand: (command: AppMenuCommand) => void;
}) {
  const [activeSubmenuId, setActiveSubmenuId] = useState<string | null>(null);

  return items.map((node, index) => {
    if (node.kind === "separator") return <MenuSeparator key={`separator-${index}`} />;

    if (node.kind === "submenu") {
      const submenuOpen = activeSubmenuId === node.id;
      return (
        <MenuSubmenu
          key={node.id}
          ownerId={ownerId}
          menuLabel={node.label}
          menuCategory={category}
          width={APP_MENU_WIDTH}
          open={submenuOpen}
          openOnHover
          onOpenChange={(open) => setActiveSubmenuId(open ? node.id : null)}
          triggerRole="menuitem"
          triggerTestId={`app-menu-submenu-${category}-${node.id}`}
          menuTestId={`app-menu-submenu-${category}-${node.id}-menu`}
          triggerClassName={getMenuItemClass()}
          menuClassName={`fixed z-[125] ${MENU_SURFACE_CLASS}`}
          triggerContent={(
            <>
              <AppMenuIconSlot iconId={`submenu:${category}:${node.id}`} />
              <span className="min-w-0 flex-1 whitespace-nowrap">{node.label}</span>
              <span className="ml-auto text-[15px] leading-none text-gray-400" aria-hidden="true">›</span>
            </>
          )}
        >
          <AppMenuList
            category={category}
            items={node.items}
            ownerId={ownerId}
            onRunCommand={onRunCommand}
          />
        </MenuSubmenu>
      );
    }

    const { command } = node;
    const role = command.radioGroup
      ? "menuitemradio"
      : command.checked === undefined
        ? "menuitem"
        : "menuitemcheckbox";
    const radioItems = command.radioGroup
      ? items.filter((item) => item.kind === "command" && item.command.radioGroup === command.radioGroup)
      : [];

    return (
      <button
        key={command.id}
        type="button"
        role={role}
        aria-checked={role === "menuitemcheckbox" || role === "menuitemradio"
          ? command.checked
          : undefined}
        aria-setsize={role === "menuitemradio" ? radioItems.length : undefined}
        aria-posinset={role === "menuitemradio"
          ? radioItems.findIndex((item) => item.kind === "command" && item.command.id === command.id) + 1
          : undefined}
        className={getMenuItemClass({ disabled: !command.enabled })}
        data-command-id={command.id}
        disabled={!command.enabled}
        title={command.disabledReason}
        onFocus={() => setActiveSubmenuId(null)}
        onPointerEnter={() => setActiveSubmenuId(null)}
        onClick={() => onRunCommand(command)}
      >
        <AppMenuIconSlot
          checked={(role === "menuitemcheckbox" || role === "menuitemradio") && command.checked}
          disabled={!command.enabled}
          iconId={command.id}
        />
        <span className="min-w-0 flex-1 whitespace-nowrap">{node.label}</span>
        {command.shortcut ? <MenuShortcut>{command.shortcut}</MenuShortcut> : null}
      </button>
    );
  });
}

export function AppMenuBarContent({
  commands, t, onOpenChange,
}: {
  commands: readonly AppMenuCommand[];
  t: ReturnType<typeof getUiStrings>["t"];
  onOpenChange?: (open: boolean) => void;
}) {
  const [openCategory, setOpenCategory] = useState<AppMenuCategory | null>(null);
  useEffect(() => {onOpenChange?.(openCategory !== null);}, [openCategory, onOpenChange]);
  const triggerRefs = useRef(new Map<AppMenuCategory, HTMLButtonElement>());
  const menuRefs = useRef(new Map<AppMenuCategory, HTMLDivElement>());
  const focusFirstOnOpenRef = useRef(false);
  const commandsById = new Map(commands.map((command) => [command.id, command]));
  const menuItems = new Map(APP_MENU_DEFINITIONS.map((definition) => [
    definition.category,
    resolveMenuNodes(definition.items, commandsById, t),
  ]));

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

  useLayoutEffect(() => {
    if (!openCategory || !focusFirstOnOpenRef.current) return;
    // The host may populate commands only after onOpenChange. Keep the
    // keyboard request until the first available command has actually arrived.
    if (focusFirstMenuItem(openCategory)) focusFirstOnOpenRef.current = false;
  }, [openCategory, commands]);

  const getLabel = (category: AppMenuCategory) => (
    t(`menu.${category}`)
  );
  const focusFirstMenuItem = (category: AppMenuCategory) => {
    const target = menuRefs.current.get(category)
      ?.querySelector<HTMLButtonElement>('button[role^="menuitem"]:not(:disabled)');
    if (!target) return false;
    target.focus(); return true;
  };
  const openMenu = (category: AppMenuCategory, focusFirst = false) => {
    if (openCategory === category) {
      if (focusFirst) focusFirstOnOpenRef.current = !focusFirstMenuItem(category);
      return;
    }
    focusFirstOnOpenRef.current = focusFirst;
    setOpenCategory(category);
  };
  const moveToCategory = (category: AppMenuCategory, delta: number) => {
    const index = APP_MENU_CATEGORIES.indexOf(category);
    const next = APP_MENU_CATEGORIES[
      (index + delta + APP_MENU_CATEGORIES.length) % APP_MENU_CATEGORIES.length
    ];
    if (!next) return;
    triggerRefs.current.get(next)?.focus();
    if (openCategory) openMenu(next, true);
  };
  const handleTriggerKeyDown = (
    event: KeyboardEvent<HTMLButtonElement>,
    category: AppMenuCategory,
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
    category: AppMenuCategory,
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
      {APP_MENU_CATEGORIES.map((category) => {
        const label = getLabel(category);
        const open = openCategory === category;
        const items = menuItems.get(category) ?? [];
        return (
          <div
            key={category}
            className="relative h-full"
            onPointerDown={(event) => event.stopPropagation()}
          >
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
                className={`absolute left-0 top-full z-[115] mt-px min-w-[252px] ${MENU_SURFACE_CLASS}`}
                data-menu-category={category}
                onKeyDown={(event) => handleMenuKeyDown(event, category)}
              >
                <AppMenuList
                  category={category}
                  items={items}
                  ownerId={`app-menu-${category}`}
                  onRunCommand={(command) => {
                    closeMenus(false);
                    command.run();
                  }}
                />
              </div>
            ) : null}
          </div>
        );
      })}
    </div>
  );
}
