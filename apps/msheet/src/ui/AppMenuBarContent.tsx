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
  appMenuLabel,
  type AppMenuNode,
} from "./app-menu-schema";
import { AppMenuIconSlot } from "./app-menu-icons";
import { Menu, MenuItem, MenuSeparator, MenuSubmenu } from "./kit/Menu";
import { focusMenuItem } from "./kit/use-menu";
import { MenuShortcut } from "./menu-primitives";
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

export type ResolvedAppMenuNode =
  | { kind: "command"; command: AppMenuCommand; label: string }
  | { kind: "separator" }
  | { kind: "submenu"; id: string; label: string; items: readonly ResolvedAppMenuNode[] };

export function resolveMenuNodes(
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
          label: appMenuLabel(node.labelKey ? translate(node.labelKey) : registryCommand.label, node.opensSurface === true),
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
  onRunCommand,
}: {
  category: AppMenuCategory;
  items: readonly ResolvedAppMenuNode[];
  onRunCommand: (command: AppMenuCommand) => void;
}) {
  return items.map((node, index) => {
    if (node.kind === "separator") return <MenuSeparator key={`separator-${index}`} />;

    if (node.kind === "submenu") {
      return (
        <MenuSubmenu
          key={node.id}
          label={node.label}
          icon={<AppMenuIconSlot iconId={`submenu:${category}:${node.id}`} />}
          menuCategory={category}
          width={APP_MENU_WIDTH}
          openOnHover
          triggerTestId={`app-menu-submenu-${category}-${node.id}`}
          menuTestId={`app-menu-submenu-${category}-${node.id}-menu`}
        >
          <AppMenuList
            category={category}
            items={node.items}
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
      <MenuItem
        key={command.id}
        role={role}
        checked={command.checked}
        aria-setsize={role === "menuitemradio" ? radioItems.length : undefined}
        aria-posinset={role === "menuitemradio"
          ? radioItems.findIndex((item) => item.kind === "command" && item.command.id === command.id) + 1
          : undefined}
        data-command-id={command.id}
        disabled={!command.enabled}
        title={command.disabledReason}
        icon={<AppMenuIconSlot
          checked={role !== "menuitem" && command.checked}
          disabled={!command.enabled}
          iconId={command.id}
        />}
        onClick={() => onRunCommand(command)}
      >
        <span className="min-w-0 flex-1">{node.label}</span>
        {/* Part of the accessible name, unlike a kit shortcut. */}
        {command.shortcut ? <MenuShortcut>{command.shortcut}</MenuShortcut> : null}
      </MenuItem>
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
  const focusFirstMenuItem = (category: AppMenuCategory) => focusMenuItem(menuRefs.current.get(category), "first");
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
  return (
    <div
      className="flex h-7 shrink-0 items-center border-b border-border bg-surface px-2"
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
              className={`flex h-full items-center rounded px-2.5 text-control outline-none focus-visible:ring-2 focus-visible:ring-focus/30 ${
                open ? "bg-surface-active text-fg" : "text-fg-secondary hover:bg-surface-hover"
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
              <Menu
                ref={(node) => {
                  if (node) menuRefs.current.set(category, node);
                  else menuRefs.current.delete(category);
                }}
                id={`app-menu-${category}`}
                label={label}
                className="absolute left-0 top-full z-(--layer-popover) mt-px min-w-[252px]"
                data-menu-category={category}
                onKeyDown={(event) => {
                  if (event.key !== "ArrowRight" && event.key !== "ArrowLeft") return;
                  event.preventDefault();
                  moveToCategory(category, event.key === "ArrowRight" ? 1 : -1);
                }}
              >
                <AppMenuList
                  category={category}
                  items={items}
                  onRunCommand={(command) => {
                    closeMenus(false);
                    command.run();
                  }}
                />
              </Menu>
            ) : null}
          </div>
        );
      })}
    </div>
  );
}
