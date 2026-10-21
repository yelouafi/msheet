// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {useRef, useState} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {Menu, MenuItem, MenuSubmenu} from "../kit/Menu";
import {ModalDialog} from "../kit/ModalDialog";
import {Popover} from "../kit/Popover";

afterEach(() => {cleanup(); vi.restoreAllMocks();});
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
    const {view} = renderMenu();
    const trigger = view.getByRole("menuitem", {name: "More"}); act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowDown"});
    expect(focused()).toBe("Cut"); expect(view.queryByRole("menu", {name: "More"})).toBeNull();
    fireEvent.mouseEnter(trigger); expect(view.getByTestId("more-menu")).toBeTruthy();
    fireEvent.mouseEnter(view.getByRole("menuitem", {name: "Paste"}));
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
