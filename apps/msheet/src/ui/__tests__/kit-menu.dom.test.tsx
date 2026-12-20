// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {useRef, useState} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {DynamicMenuSubmenu, Menu, MenuItem, MenuSubmenu, SUBMENU_HOVER_DELAY_MS, type MenuItemsState} from "../kit/Menu";
import {ModalDialog} from "../kit/ModalDialog";
import {Popover} from "../kit/Popover";
import {PopoverMenu} from "../kit/PopoverMenu";

afterEach(() => {cleanup(); vi.useRealTimers(); vi.restoreAllMocks();});
const nextFrame = () => act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
const focused = () => document.activeElement?.textContent?.trim();

/** A menu inside a host that records the keys reaching it, and the items run. */
function MenuHost() {
  const [keys, setKeys] = useState<string[]>([]), [ran, setRan] = useState<string[]>([]);
  const item = (label: string, disabled = false) => <MenuItem key={label} disabled={disabled} onClick={() => setRan(list => [...list, label])}>{label}</MenuItem>;
  return <div onKeyDown={event => {const key = event.key; setKeys(list => [...list, key]);}}>
    <Menu label="Actions">
      {item("Cut")}{item("Copy")}{item("Clear", true)}{item("Delete rows")}{item("Delete columns")}{item("Paste")}
      <MenuSubmenu label="More" openOnHover menuTestId="more-menu">{item("Values")}{item("Formats")}</MenuSubmenu>
    </Menu>
    <output data-testid="keys">{keys.join(",")}</output><output data-testid="ran">{ran.join(",")}</output>
  </div>;
}
const renderMenu = () => {
  const view = render(<MenuHost />);
  act(() => view.getByRole("menuitem", {name: "Cut"}).focus());
  return {view, keys: () => view.getByTestId("keys").textContent, ran: () => view.getByTestId("ran").textContent};
};

describe("Menu keyboard model", () => {
  it("moves with arrows (wrapping), Home and End, skipping disabled items, and keeps those keys from the host", () => {
    const {view, keys} = renderMenu();
    const press = (key: string) => fireEvent.keyDown(document.activeElement!, {key});
    expect(view.getAllByRole("menuitem")).toHaveLength(7);
    press("ArrowDown"); expect(focused()).toBe("Copy");
    press("ArrowDown"); expect(focused()).toBe("Delete rows");
    press("End"); expect(focused()).toBe("More");
    press("ArrowDown"); expect(focused()).toBe("Cut");
    press("ArrowUp"); expect(focused()).toBe("More");
    press("Home"); expect(focused()).toBe("Cut");
    expect(keys()).toBe("");
    press("ArrowRight"); press("Tab");
    expect(keys()).toBe("ArrowRight,Tab");
  });

  it("types ahead: a letter finds the next match, repeating it cycles, and a word narrows", async () => {
    const {keys} = renderMenu(), user = userEvent.setup();
    await user.keyboard("d"); expect(focused()).toBe("Delete rows");
    await user.keyboard("d"); expect(focused()).toBe("Delete columns");
    await user.keyboard("d"); expect(focused()).toBe("Delete rows");
    await new Promise(resolve => setTimeout(resolve, 600));
    await user.keyboard("pa"); expect(focused()).toBe("Paste");
    expect(keys()).toBe("");
  });

  it("activates the focused item once with Enter or Space", async () => {
    const {ran} = renderMenu(), user = userEvent.setup();
    await user.keyboard("{Enter}"); expect(ran()).toBe("Cut");
    fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
    await user.keyboard(" "); expect(ran()).toBe("Cut,Copy");
  });
});

describe("MenuSubmenu", () => {
  it("opens with ArrowRight on its first item, closes with ArrowLeft or Escape back to the trigger, and only itself", () => {
    const {view, keys} = renderMenu();
    const trigger = view.getByRole("menuitem", {name: "More"}); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowRight"});
    const submenu = view.getByRole("menu", {name: "More"});
    expect(trigger.getAttribute("aria-expanded")).toBe("true");
    expect(document.activeElement).toBe(within(submenu).getByRole("menuitem", {name: "Values"}));
    fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"}); expect(focused()).toBe("Formats");
    fireEvent.keyDown(document.activeElement!, {key: "ArrowLeft"});
    expect(view.queryByRole("menu", {name: "More"})).toBeNull(); expect(document.activeElement).toBe(trigger);
    fireEvent.keyDown(trigger, {key: "Enter"});
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(view.queryByRole("menu", {name: "More"})).toBeNull(); expect(document.activeElement).toBe(trigger);
    expect(view.getByRole("menu", {name: "Actions"})).toBeTruthy();
    expect(keys()).toBe("");
  });

  it("keeps ArrowDown on the trigger in the parent menu, opens on hover and closes when another item is hovered", () => {
    vi.useFakeTimers();
    const {view} = renderMenu();
    const trigger = view.getByRole("menuitem", {name: "More"}); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowDown"});
    expect(focused()).toBe("Cut"); expect(view.queryByRole("menu", {name: "More"})).toBeNull();
    fireEvent.mouseEnter(trigger); expect(view.getByTestId("more-menu")).toBeTruthy();
    fireEvent.mouseEnter(view.getByRole("menuitem", {name: "Paste"}));
    act(() => {vi.advanceTimersByTime(SUBMENU_HOVER_DELAY_MS);});
    expect(view.queryByTestId("more-menu")).toBeNull();
  });

  it("ignores a click without a pointer (the browser's Enter click) and runs submenu items", () => {
    const {view, ran} = renderMenu();
    const trigger = view.getByRole("menuitem", {name: "More"});
    fireEvent.click(trigger, {detail: 0}); expect(view.queryByTestId("more-menu")).toBeNull();
    fireEvent.click(trigger, {detail: 1});
    fireEvent.click(within(view.getByTestId("more-menu")).getByRole("menuitem", {name: "Formats"}));
    expect(ran()).toBe("Formats");
  });
});

/** A menu whose "Recent" submenu lists what `load` resolves each time it opens. */
function DynamicHost({load, onRun, onFailed}: {load(): Promise<readonly string[]>; onRun(label: string): void; onFailed?(error: unknown): void}) {
  const render = (state: MenuItemsState<readonly string[]>) => state.status === "loading" ? <MenuItem disabled>Loading…</MenuItem>
    : state.status === "failed" ? <MenuItem disabled>{`Unavailable: ${(state.error as Error).message}`}</MenuItem>
    : state.value.map(label => <MenuItem key={label} description={`saved ${label.length}`} typeaheadLabel={label} onClick={() => onRun(label)}>{label}</MenuItem>);
  return <Menu label="File"><MenuItem>New</MenuItem>
    <DynamicMenuSubmenu label="Recent" openOnHover load={load} onFailed={onFailed} triggerTestId="recent-trigger" menuTestId="recent-menu">
      {state => <>{render(state)}<MenuItem onClick={() => onRun("All")}>All</MenuItem></>}
    </DynamicMenuSubmenu>
    <MenuItem>Print</MenuItem></Menu>;
}
describe("DynamicMenuSubmenu", () => {
  /** A load whose results the test settles in order. */
  const deferredLoads = () => {
    const pending: {resolve(value: readonly string[]): void; reject(error: Error): void}[] = [];
    const load = vi.fn(() => new Promise<readonly string[]>((resolve, reject) => {pending.push({resolve, reject});}));
    return {load, settle: (index: number, value: readonly string[] | Error) => act(async () => {
      if (value instanceof Error) pending[index]!.reject(value); else pending[index]!.resolve(value);
    })};
  };
  const rows = (menu: HTMLElement) => within(menu).getAllByRole("menuitem").map(item => [item.textContent, (item as HTMLButtonElement).disabled]);

  it("loads its items each time it opens, showing the loading state first, and ignores a load that settles after it closed", async () => {
    const {load, settle} = deferredLoads(), ran: string[] = [];
    const view = render(<DynamicHost load={load} onRun={label => ran.push(label)} />);
    expect(load).toHaveBeenCalledTimes(0);
    fireEvent.click(view.getByTestId("recent-trigger"), {detail: 1});
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Loading…", true], ["All", false]]);
    await settle(0, ["Budget", "Plan"]);
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Budget saved 6", false], ["Plan saved 4", false], ["All", false]]);
    expect(within(view.getByTestId("recent-menu")).getByRole("menuitem", {name: "Plan saved 4"})).toBeTruthy();
    // Closing (focus on another item) and reopening reads the list again; nothing of the earlier list shows meanwhile.
    act(() => view.getByRole("menuitem", {name: "New"}).focus());
    expect(view.queryByTestId("recent-menu")).toBeNull();
    fireEvent.click(view.getByTestId("recent-trigger"), {detail: 1});
    expect(load).toHaveBeenCalledTimes(2);
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Loading…", true], ["All", false]]);
    act(() => view.getByRole("menuitem", {name: "Print"}).focus());
    expect(view.queryByTestId("recent-menu")).toBeNull();
    fireEvent.click(view.getByTestId("recent-trigger"), {detail: 1});
    expect(load).toHaveBeenCalledTimes(3);
    await settle(1, ["Stale"]);
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Loading…", true], ["All", false]]);
    await settle(2, ["Scratch", "Budget", "Plan"]);
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Scratch saved 7", false], ["Budget saved 6", false], ["Plan saved 4", false], ["All", false]]);
    fireEvent.click(within(view.getByTestId("recent-menu")).getByRole("menuitem", {name: "Budget saved 6"}));
    expect(ran).toEqual(["Budget"]);
  });

  it("shows the failed state with the load's error, and reports only the current load's failure", async () => {
    const {load, settle} = deferredLoads(), failures: unknown[] = [];
    const view = render(<DynamicHost load={load} onRun={() => {}} onFailed={error => failures.push((error as Error).message)} />);
    fireEvent.click(view.getByTestId("recent-trigger"), {detail: 1});
    await settle(0, new Error("storage blocked"));
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Unavailable: storage blocked", true], ["All", false]]);
    expect(failures).toEqual(["storage blocked"]);
    // A load superseded by a later open fails silently; the later list stays.
    act(() => view.getByRole("menuitem", {name: "New"}).focus());
    fireEvent.click(view.getByTestId("recent-trigger"), {detail: 1});
    act(() => view.getByRole("menuitem", {name: "Print"}).focus());
    fireEvent.click(view.getByTestId("recent-trigger"), {detail: 1});
    await settle(2, ["Budget"]);
    await settle(1, new Error("superseded"));
    expect(rows(view.getByTestId("recent-menu"))).toEqual([["Budget saved 6", false], ["All", false]]);
    expect(failures).toEqual(["storage blocked"]);
  });

  it("takes focus into the loading submenu on ArrowRight, so Escape closes only it, and moves to the first item when loaded", async () => {
    const {load, settle} = deferredLoads();
    const view = render(<DynamicHost load={load} onRun={() => {}} />);
    const trigger = view.getByTestId("recent-trigger"); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowRight"});
    const menu = view.getByTestId("recent-menu");
    expect(document.activeElement).toBe(menu);
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(view.queryByTestId("recent-menu")).toBeNull();
    expect(document.activeElement).toBe(trigger);
    // Opened by the pointer, then ArrowRight on the trigger while it loads: the first item once loaded, not "All".
    fireEvent.click(trigger, {detail: 1});
    act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowRight"});
    expect(document.activeElement).toBe(view.getByTestId("recent-menu"));
    await settle(1, ["Budget", "Plan"]);
    expect(focused()).toBe("Budget saved 6");
  });

  it("leaves focus alone when the items arrive after the user moved it out of the submenu", async () => {
    const {load, settle} = deferredLoads();
    const view = render(<><DynamicHost load={load} onRun={() => {}} /><input aria-label="Elsewhere" /></>);
    const trigger = view.getByTestId("recent-trigger"); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowRight"});
    act(() => view.getByRole("textbox", {name: "Elsewhere"}).focus());
    await settle(0, ["Budget"]);
    expect(document.activeElement).toBe(view.getByRole("textbox", {name: "Elsewhere"}));
  });

  it("opened from the keyboard while loading, focuses the first item once it arrives; typeahead uses the item label", async () => {
    const {load, settle} = deferredLoads(), ran: string[] = [];
    const view = render(<DynamicHost load={load} onRun={label => ran.push(label)} />);
    const trigger = view.getByTestId("recent-trigger"); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowRight"});
    expect(document.activeElement).toBe(view.getByTestId("recent-menu"));
    await settle(0, ["Budget", "Plan"]);
    expect(focused()).toBe("Budget saved 6");
    await userEvent.setup().keyboard("p");
    expect(focused()).toBe("Plan saved 4");
    fireEvent.keyDown(document.activeElement!, {key: "Enter"});
    expect(ran).toEqual(["Plan"]);
    fireEvent.keyDown(view.getByTestId("recent-menu"), {key: "Escape"});
    expect(view.queryByTestId("recent-menu")).toBeNull();
    expect(document.activeElement).toBe(trigger);
  });
});

/** A menu with three hover submenus (Insert, Delete, Clear), a click-only one (Sort) and plain items. */
function HoverMenu({cutDisabled = false, without = []}: {cutDisabled?: boolean; without?: readonly string[]}) {
  const sub = (label: string, openOnHover = true) => without.includes(label) ? null
    : <MenuSubmenu label={label} openOnHover={openOnHover} triggerTestId={`${label}-trigger`} menuTestId={`${label}-menu`}>
      <MenuItem>{`${label} rows`}</MenuItem><MenuItem>{`${label} columns`}</MenuItem>
    </MenuSubmenu>;
  return <Menu label="Cell" testId="cell-menu"><MenuItem disabled={cutDisabled}>Cut</MenuItem>{sub("Insert")}{sub("Delete")}{sub("Clear")}{sub("Sort", false)}<MenuItem>Paste</MenuItem></Menu>;
}
/** A popover holding HoverMenu, for focus and Escape checks. */
function HoverMenuInPopover(props: Parameters<typeof HoverMenu>[0]) {
  const anchor = useRef<HTMLButtonElement>(null), [isOpen, setOpen] = useState(true);
  return <><button ref={anchor} type="button">Cell</button><output data-testid="state">{isOpen ? "open" : "closed"}</output>
    <Popover open={isOpen} anchorRef={anchor} onClose={() => setOpen(false)}><HoverMenu {...props} /></Popover></>;
}
describe("MenuSubmenu hover intent", () => {
  const setup = (props: Parameters<typeof HoverMenu>[0] = {}) => {
    vi.useFakeTimers();
    const view = render(<HoverMenu {...props} />);
    const trigger = (label: string) => view.getByTestId(`${label}-trigger`);
    /** The labels of the open submenus, in document order. */
    const open = () => view.queryAllByRole("menu").filter(menu => menu.getAttribute("aria-label") !== "Cell").map(menu => menu.getAttribute("aria-label"));
    const advance = (ms: number) => act(() => {vi.advanceTimersByTime(ms);});
    return {view, trigger, open, advance};
  };

  it("opens at once when no submenu is open, and switches to a hovered sibling only after the delay", () => {
    const {trigger, open, advance} = setup();
    fireEvent.mouseEnter(trigger("Insert"));
    expect(open()).toEqual(["Insert"]);
    fireEvent.mouseEnter(trigger("Delete"));
    advance(SUBMENU_HOVER_DELAY_MS - 1);
    expect(open()).toEqual(["Insert"]);
    advance(1);
    expect(open()).toEqual(["Delete"]);
    expect([trigger("Insert").getAttribute("aria-expanded"), trigger("Delete").getAttribute("aria-expanded")]).toEqual(["false", "true"]);
  });

  it("keeps the open submenu when the pointer enters it or returns to its trigger, but not when it enters the parent surface", () => {
    const {view, trigger, open, advance} = setup();
    fireEvent.mouseEnter(trigger("Insert"));
    fireEvent.mouseEnter(trigger("Delete")); fireEvent.mouseEnter(view.getByTestId("Insert-menu"));
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual(["Insert"]);
    fireEvent.mouseEnter(trigger("Delete")); fireEvent.mouseEnter(trigger("Insert"));
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual(["Insert"]);
    fireEvent.mouseEnter(trigger("Delete")); fireEvent.mouseEnter(view.getByTestId("cell-menu"));
    advance(SUBMENU_HOVER_DELAY_MS);
    expect(open()).toEqual(["Delete"]);
  });

  it("replaces a pending switch with a later hover and restarts the delay", () => {
    const {trigger, open, advance} = setup();
    fireEvent.mouseEnter(trigger("Insert"));
    fireEvent.mouseEnter(trigger("Delete")); advance(SUBMENU_HOVER_DELAY_MS - 1);
    fireEvent.mouseEnter(trigger("Clear")); advance(SUBMENU_HOVER_DELAY_MS - 1);
    expect(open()).toEqual(["Insert"]);
    advance(1);
    expect(open()).toEqual(["Clear"]);
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual(["Clear"]);
  });

  it("lets a key or a focus change act at once and drops the pending hover switch", () => {
    const {view, trigger, open, advance} = setup();
    // A key inside the open submenu keeps it and cancels the switch.
    fireEvent.mouseEnter(trigger("Insert"));
    act(() => view.getByRole("menuitem", {name: "Insert rows"}).focus());
    fireEvent.mouseEnter(trigger("Delete"));
    fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
    expect(focused()).toBe("Insert columns");
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual(["Insert"]);
    // ArrowDown from the trigger moves focus to the next trigger, which closes the submenu now; nothing opens later.
    act(() => trigger("Insert").focus());
    fireEvent.mouseEnter(trigger("Clear"));
    fireEvent.keyDown(trigger("Insert"), {key: "ArrowDown"});
    expect(document.activeElement).toBe(trigger("Delete"));
    expect(open()).toEqual([]);
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual([]);
    // Focus reaching another trigger without a key does the same.
    fireEvent.mouseEnter(trigger("Insert"));
    fireEvent.mouseEnter(trigger("Delete"));
    act(() => trigger("Clear").focus());
    expect(open()).toEqual([]);
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual([]);
  });

  it("closes an open submenu, hover-opened or clicked, only after an item has been hovered for the delay", () => {
    const {view, trigger, open, advance} = setup();
    const cut = view.getByRole("menuitem", {name: "Cut"});
    fireEvent.mouseEnter(trigger("Sort"));
    expect(open()).toEqual([]);
    fireEvent.click(trigger("Sort"), {detail: 1});
    expect(open()).toEqual(["Sort"]);
    fireEvent.mouseEnter(cut); advance(SUBMENU_HOVER_DELAY_MS - 1);
    expect(open()).toEqual(["Sort"]);
    advance(1);
    expect(open()).toEqual([]);
    fireEvent.mouseEnter(trigger("Insert"));
    fireEvent.mouseEnter(cut); advance(SUBMENU_HOVER_DELAY_MS - 1);
    expect(open()).toEqual(["Insert"]);
    advance(1);
    expect(open()).toEqual([]);
  });

  it("clears a pending switch when the menu unmounts", () => {
    const {view, trigger, open, advance} = setup();
    const errors = vi.spyOn(console, "error");
    fireEvent.mouseEnter(trigger("Insert")); fireEvent.mouseEnter(trigger("Delete"));
    expect(open()).toEqual(["Insert"]);
    expect(vi.getTimerCount()).toBe(1);
    view.unmount();
    expect(vi.getTimerCount()).toBe(0);
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(errors).not.toHaveBeenCalled();
  });

  it("drops a pending switch to a submenu that became disabled", () => {
    vi.useFakeTimers();
    function Toggle() {
      const [disabled, setDisabled] = useState(false);
      return <><button type="button" onClick={() => setDisabled(true)}>Lock</button>
        <Menu label="Cell"><MenuSubmenu label="Insert" openOnHover triggerTestId="insert"><MenuItem>Rows</MenuItem></MenuSubmenu>
          <MenuSubmenu label="Delete" openOnHover disabled={disabled} triggerTestId="delete"><MenuItem>Rows</MenuItem></MenuSubmenu></Menu></>;
    }
    const view = render(<Toggle />);
    fireEvent.mouseEnter(view.getByTestId("insert")); fireEvent.mouseEnter(view.getByTestId("delete"));
    fireEvent.click(view.getByRole("button", {name: "Lock"}));
    act(() => {vi.advanceTimersByTime(SUBMENU_HOVER_DELAY_MS * 2);});
    expect(view.getByRole("menu", {name: "Insert"})).toBeTruthy();
    expect(view.queryByRole("menu", {name: "Delete"})).toBeNull();
  });

  it("keeps a switch pending at 200 ms and applies it at 250 ms", () => {
    const {trigger, open, advance} = setup();
    fireEvent.mouseEnter(trigger("Insert")); fireEvent.mouseEnter(trigger("Delete"));
    advance(200);
    expect(open()).toEqual(["Insert"]);
    advance(50);
    expect(open()).toEqual(["Delete"]);
  });

  it("schedules an item's close when the item is entered in the same batch that opened the submenu", () => {
    const {view, trigger, open, advance} = setup();
    act(() => {fireEvent.mouseEnter(trigger("Insert")); fireEvent.mouseEnter(view.getByRole("menuitem", {name: "Cut"}));});
    expect(open()).toEqual(["Insert"]);
    advance(SUBMENU_HOVER_DELAY_MS - 1);
    expect(open()).toEqual(["Insert"]);
    advance(1);
    expect(open()).toEqual([]);
  });

  it("keeps a click-opened submenu when the pointer returns to its trigger before the delay", () => {
    const {view, trigger, open, advance} = setup();
    fireEvent.click(trigger("Sort"), {detail: 1});
    fireEvent.mouseEnter(view.getByRole("menuitem", {name: "Cut"})); advance(SUBMENU_HOVER_DELAY_MS - 1);
    fireEvent.mouseEnter(trigger("Sort"));
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual(["Sort"]);
  });

  it("resets the level when the open trigger is removed with a switch pending, and keeps it when only the pending trigger is removed", () => {
    const {view, trigger, open, advance} = setup();
    fireEvent.mouseEnter(trigger("Insert")); fireEvent.mouseEnter(trigger("Delete"));
    view.rerender(<HoverMenu without={["Insert"]} />);
    expect(open()).toEqual([]);
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual([]);
    expect(trigger("Delete").getAttribute("aria-expanded")).toBe("false");
    view.rerender(<HoverMenu />);
    fireEvent.mouseEnter(trigger("Insert"));
    expect(open()).toEqual(["Insert"]);
    fireEvent.mouseEnter(trigger("Delete"));
    view.rerender(<HoverMenu without={["Delete"]} />);
    advance(SUBMENU_HOVER_DELAY_MS * 2);
    expect(open()).toEqual(["Insert"]);
  });

  it("cancels a switch queued inside a nested menu when a key is pressed there", () => {
    vi.useFakeTimers();
    const nested = (label: string) => <MenuSubmenu label={label} openOnHover triggerTestId={`${label}-trigger`}>
      <MenuItem>{`${label} A`}</MenuItem><MenuItem>{`${label} B`}</MenuItem></MenuSubmenu>;
    const view = render(<Menu label="Cell"><MenuItem>Cut</MenuItem>
      <MenuSubmenu label="Insert" openOnHover triggerTestId="Insert-trigger">{nested("Rows")}{nested("Columns")}</MenuSubmenu></Menu>);
    const open = () => view.queryAllByRole("menu").map(menu => menu.getAttribute("aria-label"));
    fireEvent.mouseEnter(view.getByTestId("Insert-trigger")); fireEvent.mouseEnter(view.getByTestId("Rows-trigger"));
    expect(open()).toEqual(["Cell", "Insert", "Rows"]);
    act(() => view.getByRole("menuitem", {name: "Rows A"}).focus());
    fireEvent.mouseEnter(view.getByTestId("Columns-trigger"));
    fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
    expect(focused()).toBe("Rows B");
    act(() => {vi.advanceTimersByTime(SUBMENU_HOVER_DELAY_MS * 2);});
    expect(open()).toEqual(["Cell", "Insert", "Rows"]);
  });

  it("keeps focus in the menu when the hovered item that closes the focused submenu becomes disabled; Escape still closes the menu", async () => {
    const view = render(<HoverMenuInPopover />);
    await nextFrame();
    vi.useFakeTimers();
    const insert = view.getByTestId("Insert-trigger");
    act(() => insert.focus()); fireEvent.keyDown(insert, {key: "ArrowRight"});
    expect(focused()).toBe("Insert rows");
    fireEvent.mouseEnter(view.getByRole("menuitem", {name: "Cut"}));
    view.rerender(<HoverMenuInPopover cutDisabled />);
    act(() => {vi.advanceTimersByTime(SUBMENU_HOVER_DELAY_MS);});
    expect(view.queryByRole("menu", {name: "Insert"})).toBeNull();
    expect(document.activeElement).toBe(insert);
    fireEvent.keyDown(insert, {key: "Escape"});
    expect(view.getByTestId("state").textContent).toBe("closed");
  });

  it("moves focus to the hovered trigger when the delayed switch closes the submenu holding focus; Escape still closes the menu", async () => {
    const view = render(<HoverMenuInPopover />);
    await nextFrame();
    vi.useFakeTimers();
    const insert = view.getByTestId("Insert-trigger"), remove = view.getByTestId("Delete-trigger");
    act(() => insert.focus()); fireEvent.keyDown(insert, {key: "ArrowRight"});
    expect(focused()).toBe("Insert rows");
    fireEvent.mouseEnter(remove);
    act(() => {vi.advanceTimersByTime(SUBMENU_HOVER_DELAY_MS);});
    expect(view.queryByRole("menu", {name: "Insert"})).toBeNull();
    expect(view.getByRole("menu", {name: "Delete"})).toBeTruthy();
    expect(document.activeElement).toBe(remove);
    fireEvent.keyDown(remove, {key: "Escape"});
    expect(view.getByTestId("state").textContent).toBe("closed");
  });
});

function PopoverHost({onReturnFocus, inModal = false}: {onReturnFocus?: () => void; inModal?: boolean}) {
  const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false), [modal, setModal] = useState(true);
  const content = <>
    <button ref={anchor} type="button" onClick={() => setOpen(value => !value)}>Color</button>
    <Popover open={open} anchorRef={anchor} onClose={() => setOpen(false)} onReturnFocus={onReturnFocus} testId="popover">
      <Menu label="Colors" surface={false} onItemActivated={() => setOpen(false)}><MenuItem>Red</MenuItem><MenuItem>Blue</MenuItem></Menu>
    </Popover>
  </>;
  return <>
    <button type="button">Outside</button><output data-testid="state">{`${open ? "open" : "closed"}${inModal ? modal ? " modal" : " modal-closed" : ""}`}</output>
    {inModal ? modal ? <ModalDialog title="Format" onClose={() => setModal(false)}><button type="button">Other</button>{content}</ModalDialog> : null : content}
  </>;
}
async function openPopover(props: Parameters<typeof PopoverHost>[0] = {}) {
  const view = render(<PopoverHost {...props} />);
  await nextFrame();
  const anchor = view.getByRole("button", {name: "Color"});
  act(() => anchor.focus()); fireEvent.click(anchor);
  await nextFrame();
  return {view, anchor, state: () => view.getByTestId("state").textContent};
}

describe("Popover", () => {
  it("focuses its content, closes on Escape and returns focus to the anchor", async () => {
    const {view, anchor, state} = await openPopover();
    expect(document.activeElement).toBe(view.getByRole("menuitem", {name: "Red"}));
    expect(view.getByTestId("popover").className.split(" ")).toContain("z-(--layer-popover)");
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(state()).toBe("closed");
    await nextFrame();
    expect(document.activeElement).toBe(anchor);
  });

  it("keeps a different focus target after Escape when the host gives one", async () => {
    let returned = "";
    await openPopover({onReturnFocus: () => {returned = "sheet";}});
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    await nextFrame();
    expect(returned).toBe("sheet");
  });

  it("closes on an outside press without moving focus, but not on a press inside or on its anchor", async () => {
    const {view, anchor, state} = await openPopover();
    fireEvent.pointerDown(view.getByRole("menuitem", {name: "Blue"}));
    fireEvent.pointerDown(anchor);
    expect(state()).toBe("open");
    fireEvent.pointerDown(view.getByRole("button", {name: "Outside"}));
    expect(state()).toBe("closed");
    await nextFrame();
    // The focused item unmounted; focus was not moved back to the anchor.
    expect(document.activeElement).toBe(document.body);
  });

  it("inside a ModalDialog: layers above it, keeps Tab inside, and a press inside dismisses neither", async () => {
    const {view, state} = await openPopover({inModal: true});
    expect(view.getByTestId("popover").className.split(" ")).toContain("z-(--layer-popover-modal)");
    const red = view.getByRole("menuitem", {name: "Red"}), blue = view.getByRole("menuitem", {name: "Blue"});
    expect(document.activeElement).toBe(red);
    act(() => blue.focus()); fireEvent.keyDown(blue, {key: "Tab"});
    expect(document.activeElement).toBe(red);
    fireEvent.keyDown(red, {key: "Tab", shiftKey: true});
    expect(document.activeElement).toBe(blue);
    fireEvent.pointerDown(blue); fireEvent.mouseDown(blue);
    expect(state()).toBe("open modal");
    fireEvent.keyDown(blue, {key: "Escape"});
    expect(state()).toBe("closed modal");
  });

  it("leaves Escape in a submenu to the submenu: the popover stays open", async () => {
    function WithSubmenu() {
      const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(true);
      return <><button ref={anchor} type="button">Borders</button><output data-testid="state">{open ? "open" : "closed"}</output>
        <Popover open={open} anchorRef={anchor} onClose={() => setOpen(false)}>
          <Menu label="Borders" surface={false}><MenuItem>All</MenuItem><MenuSubmenu label="Style"><MenuItem>Dashed</MenuItem></MenuSubmenu></Menu>
        </Popover></>;
    }
    const view = render(<WithSubmenu />);
    await nextFrame();
    const trigger = view.getByRole("menuitem", {name: "Style"}); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowRight"});
    expect(focused()).toBe("Dashed");
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(view.queryByRole("menu", {name: "Style"})).toBeNull();
    expect(view.getByTestId("state").textContent).toBe("open");
    expect(document.activeElement).toBe(trigger);
    fireEvent.keyDown(trigger, {key: "Escape"});
    expect(view.getByTestId("state").textContent).toBe("closed");
  });

  it("renders the measured placement and follows its anchor on resize and on an ancestor's scroll", async () => {
    let anchorRect = {left: 100, top: 50, right: 130, bottom: 76, width: 30, height: 26};
    const original = Element.prototype.getBoundingClientRect;
    vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function(this: Element) {
      return (this.textContent === "Color" && this.tagName === "BUTTON" ? anchorRect : original.call(this)) as DOMRect;
    });
    const popover = (element: HTMLElement) => element.dataset.testid === "popover";
    vi.spyOn(HTMLElement.prototype, "offsetWidth", "get").mockImplementation(function(this: HTMLElement) {return popover(this) ? 240 : 0;});
    vi.spyOn(HTMLElement.prototype, "scrollHeight", "get").mockImplementation(function(this: HTMLElement) {return popover(this) ? 120 : 0;});
    const height = window.innerHeight;
    try {
      const view = render(<div data-testid="scroller" style={{overflow: "auto"}}><PopoverHost /></div>);
      fireEvent.click(view.getByRole("button", {name: "Color"}));
      const style = () => {const {left, top, maxHeight} = view.getByTestId("popover").style; return [left, top, maxHeight];};
      // Default jsdom viewport 1024x768: below the anchor, start-aligned.
      expect(style()).toEqual(["100px", "80px", "680px"]);
      act(() => {window.innerHeight = 200; window.dispatchEvent(new Event("resize"));});
      expect(style()).toEqual(["100px", "80px", "112px"]);
      anchorRect = {left: 120, top: 150, right: 150, bottom: 176, width: 30, height: 26};
      act(() => {view.getByTestId("scroller").dispatchEvent(new Event("scroll"));});
      expect(style()).toEqual(["120px", "26px", "138px"]);
    } finally {window.innerHeight = height;}
  });

  it("keeps its content mounted and hidden while closed with keepMounted", () => {
    function Kept() {
      const anchor = useRef<HTMLButtonElement>(null);
      return <><button ref={anchor} type="button">Wrap</button>
        <Popover open={false} keepMounted anchorRef={anchor} onClose={() => {}} testId="kept"><Menu label="Wrapping" surface={false}><MenuItem role="menuitemradio" checked>Wrap</MenuItem></Menu></Popover></>;
    }
    const view = render(<Kept />);
    expect(view.getByTestId("kept").hidden).toBe(true);
    expect(view.queryByRole("menu")).toBeNull();
    expect(view.getByTestId("kept").querySelector('[role="menuitemradio"][aria-checked="true"]')?.textContent).toBe("Wrap");
  });
});

describe("Popover options", () => {
  it("names a dialog popover and sizes the surface to its anchor with matchAnchorWidth", () => {
    vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function(this: Element) {
      return (this.tagName === "BUTTON" ? {left: 40, top: 10, right: 220, bottom: 30, width: 180, height: 20} : {left: 0, top: 0, right: 0, bottom: 0, width: 0, height: 0}) as DOMRect;
    });
    function Host({match}: {match: boolean}) {
      const anchor = useRef<HTMLButtonElement>(null);
      return <><button ref={anchor} type="button">Field</button>
        <Popover open anchorRef={anchor} onClose={() => {}} dialog label="Field options" matchAnchorWidth={match} testId="surface"><input aria-label="Value" /></Popover></>;
    }
    const view = render(<Host match />);
    expect(view.getByRole("dialog", {name: "Field options"})).toBe(view.getByTestId("surface"));
    expect(view.getByTestId("surface").style.width).toBe("180px");
    expect(view.getByTestId("surface").style.left).toBe("40px");
    view.rerender(<Host match={false} />);
    expect(view.getByTestId("surface").style.width).toBe("");
  });

  it("is transparent, not visibility-hidden, before its first placement, so its content can take focus as it opens", () => {
    function Unanchored() {
      const anchor = useRef<HTMLButtonElement>(null);
      // No anchor element: the popover cannot be placed and keeps its pre-placement style.
      return <Popover open anchorRef={anchor} onClose={() => {}} testId="unplaced"><button type="button">Item</button></Popover>;
    }
    const view = render(<Unanchored />), style = view.getByTestId("unplaced").style;
    expect([style.opacity, style.pointerEvents, style.visibility]).toEqual(["0", "none", ""]);
  });

  it("is placed again when its host re-renders with the anchor moved, and ignores scrolls inside its surface", () => {
    let anchorRect = {left: 100, top: 50, right: 130, bottom: 76, width: 30, height: 26};
    const original = Element.prototype.getBoundingClientRect;
    vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function(this: Element) {
      return (this.tagName === "BUTTON" ? anchorRect : original.call(this)) as DOMRect;
    });
    vi.spyOn(HTMLElement.prototype, "offsetWidth", "get").mockImplementation(function(this: HTMLElement) {return this.dataset.testid === "follow" ? 200 : 0;});
    vi.spyOn(HTMLElement.prototype, "scrollHeight", "get").mockImplementation(function(this: HTMLElement) {return this.dataset.testid === "follow" ? 100 : 0;});
    function Host({revision}: {revision: number}) {
      const anchor = useRef<HTMLButtonElement>(null);
      return <><button ref={anchor} type="button">Header {revision}</button>
        <Popover open anchorRef={anchor} onClose={() => {}} testId="follow"><div data-testid="list">Values</div></Popover></>;
    }
    const view = render(<Host revision={0} />);
    const position = () => [view.getByTestId("follow").style.left, view.getByTestId("follow").style.top];
    expect(position()).toEqual(["100px", "80px"]);
    anchorRect = {left: 300, top: 200, right: 330, bottom: 226, width: 30, height: 26};
    act(() => {view.getByTestId("list").dispatchEvent(new Event("scroll"));});
    expect(position()).toEqual(["100px", "80px"]);
    view.rerender(<Host revision={1} />);
    expect(position()).toEqual(["300px", "230px"]);
  });

  it("closes on a wheel or scroll outside it only with dismissOnOutsideScroll, and marks its busy state", () => {
    function Host({dismiss, busy}: {dismiss: boolean; busy?: boolean}) {
      const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(true);
      return <><button ref={anchor} type="button">Filter</button><div data-testid="grid">Grid</div><output data-testid="state">{open ? "open" : "closed"}</output>
        <Popover open={open} anchorRef={anchor} onClose={() => setOpen(false)} dismissOnOutsideScroll={dismiss} busy={busy} dialog label="Filter" testId="surface">
          <div data-testid="list">Values</div>
        </Popover></>;
    }
    const kept = render(<Host dismiss={false} />);
    expect(kept.getByTestId("surface").hasAttribute("aria-busy")).toBe(false);
    fireEvent.wheel(kept.getByTestId("grid"));
    expect(kept.getByTestId("state").textContent).toBe("open");
    kept.unmount();
    const view = render(<Host dismiss busy={false} />), state = () => view.getByTestId("state").textContent;
    expect(view.getByTestId("surface").getAttribute("aria-busy")).toBe("false");
    view.rerender(<Host dismiss busy />);
    expect(view.getByTestId("surface").getAttribute("aria-busy")).toBe("true");
    fireEvent.wheel(view.getByTestId("list")); fireEvent.scroll(view.getByTestId("list"));
    expect(state()).toBe("open");
    fireEvent.wheel(view.getByTestId("grid"));
    expect(state()).toBe("closed");
  });

  it("closes on a plain scroll outside it with dismissOnOutsideScroll, but not on one inside or without the flag", () => {
    function Host({dismiss}: {dismiss: boolean}) {
      const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(true);
      return <><button ref={anchor} type="button">Filter</button><div data-testid="pane">Pane</div><output data-testid="state">{open ? "open" : "closed"}</output>
        <Popover open={open} anchorRef={anchor} onClose={() => setOpen(false)} dismissOnOutsideScroll={dismiss}><div data-testid="list">Values</div></Popover></>;
    }
    const kept = render(<Host dismiss={false} />);
    fireEvent.scroll(kept.getByTestId("pane"));
    expect(kept.getByTestId("state").textContent).toBe("open");
    kept.unmount();
    const view = render(<Host dismiss />), state = () => view.getByTestId("state").textContent;
    fireEvent.scroll(view.getByTestId("list"));
    expect(state()).toBe("open");
    fireEvent.scroll(view.getByTestId("pane"));
    expect(state()).toBe("closed");
  });

  it("has the dialog role only while open, so a closed kept-mounted popover is not an open dialog", () => {
    function Kept({open}: {open: boolean}) {
      const anchor = useRef<HTMLButtonElement>(null);
      return <><button ref={anchor} type="button">View</button>
        <Popover open={open} keepMounted anchorRef={anchor} onClose={() => {}} dialog label="View options" testId="kept"><input aria-label="Zoom" /></Popover></>;
    }
    const view = render(<Kept open={false} />);
    expect(view.getByTestId("kept").getAttribute("role")).toBeNull();
    expect(document.querySelector('[role="dialog"]')).toBeNull();
    view.rerender(<Kept open />);
    expect(view.getByRole("dialog", {name: "View options"})).toBe(view.getByTestId("kept"));
  });

  it("matches typeahead against an item's typeahead label instead of its name", () => {
    const view = render(<Menu label="Icons"><MenuItem typeaheadLabel="colored arrows">3 colored arrows</MenuItem>
      <MenuItem typeaheadLabel="traffic lights">3 traffic lights</MenuItem><MenuItem>3 flags</MenuItem></Menu>);
    const now = vi.spyOn(Date, "now").mockReturnValue(1_000);
    act(() => view.getByRole("menuitem", {name: "3 colored arrows"}).focus());
    fireEvent.keyDown(document.activeElement!, {key: "t"});
    expect(focused()).toBe("3 traffic lights");
    // After the typeahead pause, an item without a typeahead label still matches its name.
    now.mockReturnValue(2_000);
    fireEvent.keyDown(document.activeElement!, {key: "3"});
    expect(focused()).toBe("3 flags");
  });
});

describe("PopoverMenu", () => {
  function Picker({onPick, initialFocus}: {onPick(value: string): void; initialFocus?: "checked" | "first" | "last"}) {
    const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false), [value, setValue] = useState("Wrap");
    return <><button ref={anchor} type="button" onClick={() => setOpen(true)}>Wrapping</button><output data-testid="open">{String(open)}</output>
      <PopoverMenu open={open} anchorRef={anchor} onClose={() => setOpen(false)} label="Wrapping options" initialFocus={initialFocus}>
        {["Overflow", "Wrap", "Clip"].map(option => <MenuItem key={option} role="menuitemradio" checked={option === value}
          onClick={() => {setValue(option); onPick(option);}}>{option}</MenuItem>)}
        <MenuItem onClick={event => {event.preventDefault(); setOpen(false); onPick("custom");}}>Custom</MenuItem>
      </PopoverMenu></>;
  }

  it("focuses the checked item, and an activated item closes the menu and returns focus to the anchor", async () => {
    const picked: string[] = [];
    const view = render(<Picker onPick={value => picked.push(value)} />), anchor = view.getByRole("button", {name: "Wrapping"});
    act(() => anchor.focus()); fireEvent.click(anchor);
    expect(focused()).toBe("Wrap");
    fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
    fireEvent.keyDown(document.activeElement!, {key: "Enter"});
    expect(picked).toEqual(["Clip"]);
    expect(view.queryByRole("menu")).toBeNull();
    await nextFrame();
    expect(document.activeElement).toBe(anchor);
    fireEvent.click(anchor);
    expect(focused()).toBe("Clip");
  });

  it("calls returnFocus instead of focusing the anchor after an item is activated", async () => {
    function Moving() {
      const anchor = useRef<HTMLButtonElement>(null), target = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false);
      return <><button ref={anchor} type="button" onClick={() => setOpen(true)}>Options</button><button ref={target} type="button">Moved</button>
        <PopoverMenu open={open} anchorRef={anchor} onClose={() => setOpen(false)} label="Options" returnFocus={() => target.current?.focus()}>
          <MenuItem>Move</MenuItem>
        </PopoverMenu></>;
    }
    const view = render(<Moving />), anchor = view.getByRole("button", {name: "Options"});
    act(() => anchor.focus()); fireEvent.click(anchor);
    fireEvent.keyDown(document.activeElement!, {key: "Enter"});
    expect(view.queryByRole("menu")).toBeNull();
    await nextFrame();
    expect(document.activeElement).toBe(view.getByRole("button", {name: "Moved"}));
  });

  it("focuses the first or last item instead of the checked one when initialFocus asks", () => {
    for (const [initialFocus, expected] of [["first", "Overflow"], ["last", "Custom"], ["checked", "Wrap"]] as const) {
      const view = render(<Picker onPick={() => {}} initialFocus={initialFocus} />);
      fireEvent.click(view.getByRole("button", {name: "Wrapping"}));
      expect(view.getAllByRole("menuitemradio")).toHaveLength(3);
      expect(focused()).toBe(expected);
      view.unmount();
    }
  });

  it("focuses the first item once items become enabled after opening, and arrows then move", async () => {
    function Late({ready}: {ready: boolean}) {
      const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false);
      return <><button ref={anchor} type="button" onClick={() => setOpen(true)}>Cells</button>
        <PopoverMenu open={open} anchorRef={anchor} onClose={() => setOpen(false)} label="Cells">
          <MenuItem disabled={!ready}>Insert</MenuItem><MenuItem disabled={!ready}>Delete</MenuItem>
        </PopoverMenu></>;
    }
    const view = render(<Late ready={false} />), anchor = view.getByRole("button", {name: "Cells"});
    act(() => anchor.focus()); fireEvent.click(anchor);
    await nextFrame();
    expect(document.activeElement).toBe(anchor);
    view.rerender(<Late ready />);
    expect(focused()).toBe("Insert");
    fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
    expect(focused()).toBe("Delete");
    // Later renders leave the user's focus where it is.
    view.rerender(<Late ready />);
    expect(focused()).toBe("Delete");
  });

  it("leaves closing and focus to an item whose click is prevented", async () => {
    const picked: string[] = [];
    const view = render(<><Picker onPick={value => picked.push(value)} /><input aria-label="Pattern" /></>);
    fireEvent.click(view.getByRole("button", {name: "Wrapping"}));
    fireEvent.click(view.getByRole("menuitem", {name: "Custom"}));
    expect(picked).toEqual(["custom"]);
    expect(view.getByTestId("open").textContent).toBe("false");
    act(() => view.getByRole("textbox", {name: "Pattern"}).focus());
    await nextFrame();
    expect(document.activeElement).toBe(view.getByRole("textbox", {name: "Pattern"}));
  });
});
