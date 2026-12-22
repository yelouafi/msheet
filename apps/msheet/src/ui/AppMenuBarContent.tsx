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
import { DynamicMenuSubmenu, Menu, MenuItem, MenuSeparator, MenuSubmenu, type MenuItemsState } from "./kit/Menu";
import { focusMenuItem } from "./kit/use-menu";
import { placeAnchored } from "./kit/placement";
import { useAnchorTracking } from "./kit/use-anchor-tracking";
import { MoreIcon } from "./icons";
import { ToolButton } from "./toolbar-primitives";
import { appMenuTrigger, useAppMenuCollapse } from "./use-app-menu-collapse";
import { MenuShortcut } from "./menu-primitives";
import type {getUiStrings, UiMessageKey} from "./ui-messages";
export interface AppMenuCommand {
  id: string;
  label: string;
  enabled: boolean;
  disabledReason?: string;
  /** A tooltip naming what the command acts on (File > Save: the linked file). */
  hint?: string;
  checked?: boolean;
  radioGroup?: string;
  shortcut?: string;
  run: () => void;
}

/** One item a host provides when its submenu opens (not a command: it has no id in the command registry). */
export interface AppMenuSourceItem {
  key: string;
  label: string;
  /** A secondary line under the label. */
  description?: string;
  run: () => void;
}

/**
 * The items of a submenu with a `source` (app-menu-schema.ts). The menu bar starts `load` when the menu holding the
 * submenu opens; the submenu shows that result when it first opens, and loads again on each later open.
 */
export interface AppMenuItemSource {
  load: () => Promise<readonly AppMenuSourceItem[]>;
  /** Reports a failed load that the submenu shows (not one superseded by a later open). */
  onLoadError?: (error: unknown) => void;
  /** Whether its items can run now (the loaded list stays visible either way). */
  enabled: boolean;
  /** The icon slot id of its items (app-menu-icons.tsx). */
  iconId: string;
  /** The one disabled item shown when the list is empty, and when it could not be loaded. */
  emptyLabel: string;
  failedLabel: string;
}

/** The source ids of the sourced submenus in `nodes`, nested ones included. */
const sourceIds = (nodes: readonly AppMenuNode[]): string[] => nodes.flatMap(node => node.kind !== "submenu" ? []
  : [...(node.source === undefined ? [] : [node.source]), ...sourceIds(node.items)]);

type AppMenuCategory = (typeof APP_MENU_CATEGORIES)[number];
type AppMenuTrigger = AppMenuCategory | "more";
const APP_MENU_WIDTH = 252;

export type ResolvedAppMenuNode =
  | { kind: "command"; command: AppMenuCommand; label: string }
  | { kind: "separator" }
  | { kind: "submenu"; id: string; label: string; items: readonly ResolvedAppMenuNode[]; source?: AppMenuItemSource; sourceId: string };

export function resolveMenuNodes(
  nodes: readonly AppMenuNode[],
  commandsById: ReadonlyMap<string, AppMenuCommand>,
  translate: (key: UiMessageKey) => string,
  sources: ReadonlyMap<string, AppMenuItemSource> = new Map(),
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
      const items = resolveMenuNodes(node.items, commandsById, translate, sources);
      const source = node.source === undefined ? undefined : sources.get(node.source);
      if (node.source !== undefined && !source) continue;
      if (items.length > 0 || source) {
        resolved.push({ kind: "submenu", id: node.id, label: translate(node.labelKey), items, sourceId: node.source ?? "", ...(source ? { source } : {}) });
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

/** A sourced submenu's own items for its load state: one disabled row while loading, when empty or when the load failed. */
function AppMenuSourceItems({
  state,
  source,
  loadingLabel,
  onRunItem,
}: {
  state: MenuItemsState<readonly AppMenuSourceItem[]>;
  source: AppMenuItemSource;
  loadingLabel: string;
  onRunItem: (item: AppMenuSourceItem) => void;
}) {
  // A lone status row needs no icon column to line up with.
  const status = (label: string) => (
    <MenuItem disabled data-menu-status={state.status}>
      <span className="min-w-0 flex-1">{label}</span>
    </MenuItem>
  );
  if (state.status === "loading") return status(loadingLabel);
  if (state.status === "failed") return status(source.failedLabel);
  if (state.value.length === 0) return status(source.emptyLabel);
  return state.value.map((item) => (
    <MenuItem
      key={item.key}
      data-source-item={item.key}
      disabled={!source.enabled}
      title={item.label}
      typeaheadLabel={item.label}
      description={item.description}
      icon={<AppMenuIconSlot disabled={!source.enabled} iconId={source.iconId} />}
      onClick={() => onRunItem(item)}
    >
      {item.label}
    </MenuItem>
  ));
}

function AppMenuList({
  category,
  items,
  loadingLabel,
  loadSource,
  onRunCommand,
  onRunSourceItem,
}: {
  category: AppMenuCategory;
  items: readonly ResolvedAppMenuNode[];
  loadingLabel: string;
  loadSource: (id: string) => Promise<readonly AppMenuSourceItem[]>;
  onRunCommand: (command: AppMenuCommand) => void;
  onRunSourceItem: (item: AppMenuSourceItem) => void;
}) {
  return items.map((node, index) => {
    if (node.kind === "separator") return <MenuSeparator key={`separator-${index}`} />;

    if (node.kind === "submenu" && node.source) {
      const { source } = node;
      return (
        <DynamicMenuSubmenu
          key={node.id}
          label={node.label}
          icon={<AppMenuIconSlot iconId={`submenu:${category}:${node.id}`} />}
          menuCategory={category}
          width={APP_MENU_WIDTH}
          openOnHover
          triggerTestId={`app-menu-submenu-${category}-${node.id}`}
          menuTestId={`app-menu-submenu-${category}-${node.id}-menu`}
          load={() => loadSource(node.sourceId)}
          onFailed={source.onLoadError}
        >
          {(state) => (
            <>
              <AppMenuSourceItems state={state} source={source} loadingLabel={loadingLabel} onRunItem={onRunSourceItem} />
              {node.items.length > 0 ? <MenuSeparator /> : null}
              <AppMenuList
                category={category}
                items={node.items}
                loadingLabel={loadingLabel}
                loadSource={loadSource}
                onRunCommand={onRunCommand}
                onRunSourceItem={onRunSourceItem}
              />
            </>
          )}
        </DynamicMenuSubmenu>
      );
    }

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
            loadingLabel={loadingLabel}
            loadSource={loadSource}
            onRunCommand={onRunCommand}
            onRunSourceItem={onRunSourceItem}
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
        title={command.disabledReason ?? command.hint}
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
  commands, sources, t, onOpenChange,
}: {
  commands: readonly AppMenuCommand[];
  /** The item sources of sourced submenus, by source id; a submenu whose source is missing is left out. */
  sources?: ReadonlyMap<string, AppMenuItemSource>;
  t: ReturnType<typeof getUiStrings>["t"];
  onOpenChange?: (open: boolean) => void;
}) {
  const [openCategory, setOpenCategory] = useState<AppMenuTrigger | null>(null);
  const barRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const labels = APP_MENU_CATEGORIES.map(category => t(`menu.${category}`));
  const {visibleCount, freeze} = useAppMenuCollapse(barRef, JSON.stringify(labels), openCategory !== null);
  const collapsed = APP_MENU_CATEGORIES.slice(visibleCount);
  const triggers: AppMenuTrigger[] = APP_MENU_CATEGORIES.slice(0, visibleCount);
  if (collapsed.length > 0) triggers.push("more");
  const placeMenu = () => {
    const menu = menuRef.current;
    const anchor = openCategory ? appMenuTrigger(barRef.current, openCategory) : null;
    if (!menu || !anchor) return;
    const {left, top, maxHeight} = placeAnchored({
      anchor: anchor.getBoundingClientRect(),
      size: {width: menu.offsetWidth, height: menu.scrollHeight + menu.offsetHeight - menu.clientHeight},
      viewport: {width: window.innerWidth, height: window.innerHeight},
      align: openCategory === "more" ? "end" : "start",
      gap: 1,
    });
    menu.style.left = `${left}px`;
    menu.style.top = `${top}px`;
    menu.style.maxHeight = `${maxHeight}px`;
  };
  useLayoutEffect(placeMenu);
  useAnchorTracking(placeMenu, {enabled: openCategory !== null});
  useEffect(() => {onOpenChange?.(openCategory !== null);}, [openCategory, onOpenChange]);
  // Hiding the menu row unmounts the bar with a menu open: its host must not think one still is.
  const latestOnOpenChange = useRef(onOpenChange); latestOnOpenChange.current = onOpenChange;
  useEffect(() => () => {latestOnOpenChange.current?.(false);}, []);
  const focusFirstOnOpenRef = useRef(false);
  // Opening a menu starts loading its sourced submenus; each submenu takes that load the first time it opens.
  const latestSources = useRef(sources); latestSources.current = sources;
  const startedLoads = useRef(new Map<string, Promise<readonly AppMenuSourceItem[]>>());
  useLayoutEffect(() => {
    const started = new Map<string, Promise<readonly AppMenuSourceItem[]>>();
    startedLoads.current = started;
    const opening = APP_MENU_DEFINITIONS.filter(({category}) =>
      openCategory === "more" ? collapsed.includes(category) : category === openCategory);
    for (const id of new Set(opening.flatMap(definition => sourceIds(definition.items)))) {
      const source = latestSources.current?.get(id);
      if (!source) continue;
      let load: Promise<readonly AppMenuSourceItem[]>;
      try {load = source.load();} catch (error) {load = Promise.reject(error);}
      load.catch(() => {}); // Reported by the submenu that shows it (DynamicMenuSubmenu onFailed).
      started.set(id, load);
    }
  }, [openCategory]);
  const loadSource = (id: string) => {
    const started = startedLoads.current.get(id);
    startedLoads.current.delete(id);
    return started ?? latestSources.current?.get(id)?.load() ?? Promise.resolve([]);
  };
  const commandsById = new Map(commands.map((command) => [command.id, command]));
  const menuItems = new Map(APP_MENU_DEFINITIONS.map((definition) => [
    definition.category,
    // Commands may arrive only after the menu opens (see the focus effect below): sourced submenus wait for them, so
    // a keyboard open still lands on the menu's first command.
    resolveMenuNodes(definition.items, commandsById, t, commands.length > 0 ? sources : undefined),
  ]));

  const closeMenus = (restoreFocus = false) => {
    const category = openCategory;
    setOpenCategory(null);
    if (restoreFocus && category) {
      requestAnimationFrame(() => {
        const bar = barRef.current;
        (appMenuTrigger(bar, category) ?? appMenuTrigger(bar, "more")
          ?? appMenuTrigger(bar, "data"))?.focus();
      });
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
    if (focusMenuItem(menuRef.current, "first")) focusFirstOnOpenRef.current = false;
  }, [openCategory, commands]);

  const getLabel = (category: AppMenuTrigger) => t(`menu.${category}`);
  const openMenu = (category: AppMenuTrigger, focusFirst = false) => {
    if (openCategory === category) {
      if (focusFirst) focusFirstOnOpenRef.current = !focusMenuItem(menuRef.current, "first");
      return;
    }
    focusFirstOnOpenRef.current = focusFirst;
    freeze();
    setOpenCategory(category);
  };
  const moveToCategory = (category: AppMenuTrigger, delta: number) => {
    if (triggers.length < 2) return;
    const index = triggers.indexOf(category);
    const next = triggers[(index + delta + triggers.length) % triggers.length]!;
    appMenuTrigger(barRef.current, next)?.focus();
    // When roving to More, remain on its trigger. Down enters the category list, where Right opens a submenu.
    if (openCategory) openMenu(next, next !== "more");
  };
  const handleTriggerKeyDown = (event: KeyboardEvent<HTMLButtonElement>, category: AppMenuTrigger) => {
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
  const renderItems = (category: AppMenuCategory) => (
    <AppMenuList
      category={category}
      items={menuItems.get(category) ?? []}
      loadingLabel={t("menu.loading")}
      loadSource={loadSource}
      onRunCommand={(command) => {
        closeMenus(false);
        command.run();
      }}
      onRunSourceItem={(item) => {
        closeMenus(false);
        item.run();
      }}
    />
  );
  return (
    <div ref={barRef} className="flex h-7 shrink-0 items-center" aria-label={t("menu.menubar")}
      data-testid="app-menu-bar" role="menubar">
      {triggers.map((category) => {
        const label = getLabel(category);
        const open = openCategory === category;
        const controls = `app-menu-${category}`;
        const onClick = () => open ? closeMenus(false) : openMenu(category);
        const onKeyDown = (event: KeyboardEvent<HTMLButtonElement>) => handleTriggerKeyDown(event, category);
        const switchMenu = () => {
          if (openCategory && openCategory !== category) openMenu(category);
        };
        return (
          <div key={category} className="relative flex h-full items-center"
            onPointerDown={event => event.stopPropagation()} onPointerEnter={switchMenu} onFocus={switchMenu}>
            {category === "more" ? (
              <ToolButton role="menuitem" className="w-8" testId="app-menu-more" title={label}
                ariaControls={controls} ariaExpanded={open} ariaHasPopup="menu" onClick={onClick} onKeyDown={onKeyDown}>
                <MoreIcon />
              </ToolButton>
            ) : (
              <button type="button" role="menuitem" aria-controls={controls} aria-expanded={open} aria-haspopup="menu"
                className={`flex h-full items-center whitespace-nowrap rounded px-2.5 text-control outline-none focus-visible:ring-2 focus-visible:ring-focus/30 ${
                  open ? "bg-surface-active text-fg" : "text-fg-secondary hover:bg-surface-hover"
                }`} onClick={onClick} onKeyDown={onKeyDown}>
                {label}
              </button>
            )}
            {open ? (
              <Menu ref={menuRef} id={controls} label={label}
                className="fixed z-(--layer-popover) w-max min-w-[min(252px,calc(100vw-16px))] max-w-[calc(100vw-16px)] overflow-auto"
                data-menu-category={category}
                onKeyDownCapture={category === "more" ? event => {
                  // A hovered submenu may already be open while focus is still at More's top level.
                  if (event.key !== "ArrowLeft" || !(event.target instanceof Element)
                    || event.target.closest('[role="menu"]') !== event.currentTarget) return;
                  event.preventDefault();
                  event.stopPropagation();
                  moveToCategory(category, -1);
                } : undefined}
                onKeyDown={(event) => {
                  if (event.key !== "ArrowRight" && event.key !== "ArrowLeft") return;
                  event.preventDefault();
                  event.stopPropagation();
                  moveToCategory(category, event.key === "ArrowRight" ? 1 : -1);
                }}>
                {category === "more" ? collapsed.map(entry => (
                  <MenuSubmenu key={entry} label={getLabel(entry)} width={APP_MENU_WIDTH} openOnHover
                    menuCategory={entry} triggerTestId={`app-menu-more-${entry}`} menuTestId={`app-menu-more-${entry}-menu`}>
                    {renderItems(entry)}
                  </MenuSubmenu>
                )) : renderItems(category)}
              </Menu>
            ) : null}
          </div>
        );
      })}
    </div>
  );
}
