// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, renderHook, waitFor} from "@testing-library/react";
import {useRef, useState} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {ModalDialog, ModalPickSurface, PICK_FIELD_ATTRIBUTE, PICK_TARGET_ATTRIBUTE, type ModalDialogHandle} from "../kit/ModalDialog";
import {OWN_ESCAPE_ATTRIBUTE} from "../kit/Popover";
import {useFocusScope} from "../kit/use-focus-scope";
import {useSessionSubmit} from "../kit/use-session-submit";

afterEach(() => {cleanup(); vi.restoreAllMocks();});
const nextFrame = () => act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
const backdropOf = (dialog: HTMLElement) => dialog.parentElement as HTMLElement;

function Host({dismissOnBackdrop, canClose, collapsed: initialCollapsed = false, onReturnFocus}: {
  dismissOnBackdrop?: boolean; canClose?: () => boolean; collapsed?: boolean; onReturnFocus?: () => void;
}) {
  const [open, setOpen] = useState(false), [closes, setCloses] = useState(0), [collapsed, setCollapsed] = useState(initialCollapsed);
  const dialog = useRef<ModalDialogHandle>(null), name = useRef<HTMLInputElement>(null);
  return <>
    <button type="button" id="opener" onClick={() => setOpen(true)}>Open</button>
    <button type="button" onClick={() => setCollapsed(value => !value)}>Toggle picking</button>
    <output data-testid="closes">{closes}</output>
    {open ? <ModalDialog ref={dialog} title="Rename range" description="Pick a new name" dismissOnBackdrop={dismissOnBackdrop} canClose={canClose}
      collapsed={collapsed} initialFocusRef={name} onReturnFocus={onReturnFocus} onClose={() => {setCloses(count => count + 1); setOpen(false);}}
      footer={<><button type="button" onClick={() => dialog.current?.close()}>Cancel</button><button type="button">OK</button></>}>
      <input ref={name} aria-label="Name" />
    </ModalDialog> : null}
  </>;
}
async function openHost(props: Parameters<typeof Host>[0] = {}) {
  const view = render(<Host {...props} />);
  const opener = view.getByRole("button", {name: "Open"});
  opener.focus(); fireEvent.click(opener);
  await nextFrame();
  return {view, opener, dialog: view.getByRole("dialog")};
}

describe("ModalDialog", () => {
  it("names the dialog by its title, describes it, and focuses the initial field", async () => {
    const {view, dialog} = await openHost();
    expect(view.getByRole("dialog", {name: "Rename range"})).toBe(dialog);
    expect(dialog.getAttribute("aria-modal")).toBe("true");
    expect(document.getElementById(dialog.getAttribute("aria-describedby")!)?.textContent).toBe("Pick a new name");
    expect(document.activeElement).toBe(view.getByRole("textbox", {name: "Name"}));
    expect(backdropOf(dialog).className).toContain("z-(--layer-modal)");
  });

  it("keeps Tab and Shift+Tab inside the dialog", async () => {
    const {view} = await openHost();
    const ok = view.getByRole("button", {name: "OK"}), name = view.getByRole("textbox", {name: "Name"});
    ok.focus(); fireEvent.keyDown(ok, {key: "Tab"});
    expect(document.activeElement).toBe(name);
    fireEvent.keyDown(name, {key: "Tab", shiftKey: true});
    expect(document.activeElement).toBe(ok);
  });

  it("closes once on Escape and returns focus to the opener", async () => {
    const {view, opener} = await openHost();
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(view.queryByRole("dialog")).toBeNull();
    expect(view.getByTestId("closes").textContent).toBe("1");
    await nextFrame();
    expect(document.activeElement).toBe(opener);
  });

  it("uses onReturnFocus instead of the opener", async () => {
    const target = document.createElement("button"); document.body.append(target);
    const {view} = await openHost({onReturnFocus: () => target.focus()});
    fireEvent.click(view.getByRole("button", {name: "Cancel"}));
    await nextFrame();
    expect(document.activeElement).toBe(target);
    target.remove();
  });

  it("stays open, with focus in place, while canClose refuses", async () => {
    const {view, dialog} = await openHost({canClose: () => false});
    const name = view.getByRole("textbox", {name: "Name"});
    fireEvent.keyDown(name, {key: "Escape"});
    fireEvent.click(view.getByRole("button", {name: "Cancel"}));
    await nextFrame();
    expect(view.getByRole("dialog")).toBe(dialog);
    expect(view.getByTestId("closes").textContent).toBe("0");
    expect(document.activeElement).toBe(name);
  });

  it("keeps a form dialog open on a backdrop press", async () => {
    const {view, dialog} = await openHost();
    fireEvent.mouseDown(backdropOf(dialog));
    expect(view.getByRole("dialog")).toBe(dialog);
    expect(view.getByTestId("closes").textContent).toBe("0");
  });

  it("closes a dismissible dialog on a backdrop press, but not on a press inside it", async () => {
    const {view, dialog} = await openHost({dismissOnBackdrop: true});
    fireEvent.mouseDown(view.getByRole("textbox", {name: "Name"}));
    expect(view.getByRole("dialog")).toBe(dialog);
    fireEvent.mouseDown(backdropOf(dialog));
    expect(view.queryByRole("dialog")).toBeNull();
    expect(view.getByTestId("closes").textContent).toBe("1");
  });

  it("is non-blocking while picking: no backdrop, Escape and Tab left alone, draft kept across toggles", async () => {
    const {view, dialog} = await openHost({dismissOnBackdrop: true});
    const name = view.getByRole("textbox", {name: "Name"}) as HTMLInputElement;
    fireEvent.change(name, {target: {value: "Draft"}});
    fireEvent.click(view.getByRole("button", {name: "Toggle picking"}));
    expect(dialog.hasAttribute("aria-modal")).toBe(false);
    expect(backdropOf(dialog).className).not.toContain("bg-backdrop");
    fireEvent.mouseDown(backdropOf(dialog));
    // The strip shows only the body: the footer actions are hidden while collapsed.
    expect(view.queryByRole("button", {name: "OK"})).toBeNull();
    name.focus();
    const tab = fireEvent.keyDown(name, {key: "Tab"}), escape = fireEvent.keyDown(name, {key: "Escape"});
    expect([tab, escape]).toEqual([true, true]);
    expect(document.activeElement).toBe(name);
    expect(view.getByTestId("closes").textContent).toBe("0");
    fireEvent.click(view.getByRole("button", {name: "Toggle picking"}));
    expect(view.getByRole("dialog")).toBe(dialog);
    expect(view.getByRole("textbox", {name: "Name"})).toBe(name);
    expect(name.value).toBe("Draft");
    expect(dialog.getAttribute("aria-modal")).toBe("true");
    const ok = view.getByRole("button", {name: "OK"});
    fireEvent.keyDown(ok, {key: "Escape"});
    expect(view.queryByRole("dialog")).toBeNull();
  });

  it("submits as a form and prevents the browser submission", () => {
    const submitted: string[] = [];
    const view = render(<ModalDialog title="Insert" onClose={() => {}} onSubmit={event => submitted.push(event.currentTarget.tagName)}>
      <input aria-label="Value" />
    </ModalDialog>);
    const event = fireEvent.submit(view.getByRole("dialog"));
    expect(event).toBe(false);
    expect(submitted).toEqual(["FORM"]);
  });
});

function Popover({onClose}: {onClose: () => void}) {
  useFocusScope({mode: "popover", ownerId: "picker", onClose});
  return <div data-menu-owned-by="picker"><button type="button">Red</button><button type="button">Blue</button></div>;
}
function ModalWithPopover() {
  const [modal, setModal] = useState(true), [popover, setPopover] = useState(false);
  return modal ? <ModalDialog title="Format" onClose={() => setModal(false)}>
    <button type="button" onClick={() => setPopover(true)}>Color</button>
    {popover ? <Popover onClose={() => setPopover(false)} /> : null}
  </ModalDialog> : null;
}
async function openPopover() {
  const view = render(<ModalWithPopover />);
  await nextFrame();
  fireEvent.click(view.getByRole("button", {name: "Color"}));
  await nextFrame();
  return view;
}

describe("useFocusScope", () => {
  it("lets only the topmost scope handle Escape: a popover inside a modal closes first", async () => {
    const view = await openPopover();
    expect(document.activeElement).toBe(view.getByRole("button", {name: "Red"}));
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(view.queryByRole("button", {name: "Red"})).toBeNull();
    expect(view.getByRole("dialog", {name: "Format"})).toBeTruthy();
    fireEvent.keyDown(document.body, {key: "Escape"});
    expect(view.queryByRole("dialog")).toBeNull();
  });

  it("keeps a popover rendered inside a modal above it even when both mount together", async () => {
    const closes: string[] = [];
    const view = render(<ModalDialog title="Format" onClose={() => closes.push("modal")}>
      <Popover onClose={() => closes.push("popover")} />
    </ModalDialog>);
    await nextFrame();
    fireEvent.keyDown(document.body, {key: "Escape"});
    expect(closes).toEqual(["popover"]);
    expect(view.getByRole("dialog", {name: "Format"})).toBeTruthy();
  });

  it("gives the initial focus to a popover mounted together with its parent modal", async () => {
    const view = render(<ModalDialog title="Format" onClose={() => {}}>
      <button type="button">Parent action</button>
      <Popover onClose={() => {}} />
    </ModalDialog>);
    await nextFrame();
    expect(document.activeElement).toBe(view.getByRole("button", {name: "Red"}));
  });

  it("contains Tab within the topmost popover's owned surface", async () => {
    const view = await openPopover();
    const blue = view.getByRole("button", {name: "Blue"}); blue.focus();
    fireEvent.keyDown(blue, {key: "Tab"});
    expect(document.activeElement).toBe(view.getByRole("button", {name: "Red"}));
  });

  it("leaves an Escape whose default was already prevented", async () => {
    const prevent = (event: KeyboardEvent) => {if (event.key === "Escape") event.preventDefault();};
    window.addEventListener("keydown", prevent, true);
    try {
      const onClose = vi.fn();
      const view = render(<ModalDialog title="Format" onClose={onClose}><button type="button">Color</button></ModalDialog>);
      await nextFrame();
      fireEvent.keyDown(view.getByRole("button", {name: "Color"}), {key: "Escape"});
      expect(view.getByRole("dialog")).toBeTruthy();
      expect(onClose.mock.calls).toEqual([]);
    } finally {window.removeEventListener("keydown", prevent, true);}
  });
});

describe("useSessionSubmit", () => {
  it("ignores a second submission while one is running", async () => {
    let release!: (value: string) => void;
    const operation = vi.fn(() => new Promise<string>(resolve => {release = resolve;}));
    const {result} = renderHook(() => useSessionSubmit());
    let first!: Promise<string | undefined>, second!: Promise<string | undefined>;
    act(() => {first = result.current.run(operation); second = result.current.run(operation);});
    expect(operation.mock.calls).toHaveLength(1);
    expect(result.current.busy).toBe(true);
    expect(result.current.isBusy()).toBe(true);
    expect(await second).toBeUndefined();
    await act(async () => {release("done");});
    expect(await first).toBe("done");
    expect(result.current.busy).toBe(false);
  });

  it("maps a thrown failure to the error, reports it, and clears it on the next run", async () => {
    const onError = vi.fn(), failure = new Error("Clipboard preparation failed");
    const {result} = renderHook(() => useSessionSubmit({onError}));
    let outcome: string | undefined = "unset";
    await act(async () => {outcome = await result.current.run(() => {throw failure;});});
    expect(outcome).toBeUndefined();
    expect(result.current.error).toBe("Error: Clipboard preparation failed");
    expect(onError.mock.calls).toEqual([[failure]]);
    await act(async () => {await result.current.run(() => "ok");});
    expect(result.current.error).toBeUndefined();
  });

  it("uses toError for the shown error", async () => {
    const {result} = renderHook(() => useSessionSubmit<"invalid">({toError: () => "invalid"}));
    await act(async () => {await result.current.run(() => Promise.reject(new Error("x")));});
    expect(result.current.error).toBe("invalid");
  });

  it("touches no state and reports nothing after unmount", async () => {
    const consoleError = vi.spyOn(console, "error");
    const onError = vi.fn();
    let fail!: (error: unknown) => void, succeed!: (value: string) => void;
    const {result, unmount} = renderHook(() => useSessionSubmit({onError}));
    const failing = result.current.run(() => new Promise<string>((_, reject) => {fail = reject;}));
    unmount();
    fail(new Error("late"));
    expect(await failing).toBeUndefined();
    const second = renderHook(() => useSessionSubmit({onError}));
    const succeeding = second.result.current.run(() => new Promise<string>(resolve => {succeed = resolve;}));
    second.unmount();
    succeed("late");
    expect(await succeeding).toBeUndefined();
    expect(onError.mock.calls).toEqual([]);
    expect(consoleError.mock.calls).toEqual([]);
  });
});

describe("ModalDialog own Escape", () => {
  it("leaves Escape to a control marked as handling its own, and closes on Escape elsewhere", async () => {
    let closes = 0;
    function Search() {
      const [query, setQuery] = useState("draft");
      return <ModalDialog title="Find workbook" onClose={() => {closes++;}}>
        <input aria-label="Search" value={query} onChange={event => setQuery(event.target.value)} {...(query ? {[OWN_ESCAPE_ATTRIBUTE]: ""} : {})}
          onKeyDown={event => {if (event.key === "Escape" && query) setQuery("");}} />
      </ModalDialog>;
    }
    const view = render(<Search />), input = view.getByRole("textbox", {name: "Search"}) as HTMLInputElement;
    fireEvent.keyDown(input, {key: "Escape"});
    expect(input.value).toBe("");
    expect(closes).toBe(0);
    fireEvent.keyDown(input, {key: "Escape"});
    expect(closes).toBe(1);
  });
});

describe("ModalDialog close", () => {
  it("calls onClose at most once even when closed again before unmounting", async () => {
    const closes: string[] = [];
    const ref: {current: ModalDialogHandle | null} = {current: null};
    render(<ModalDialog ref={handle => {ref.current = handle;}} title="Delete" onClose={() => closes.push("close")}><button type="button">Cancel</button></ModalDialog>);
    await nextFrame();
    act(() => {ref.current?.close(); ref.current?.close();});
    fireEvent.keyDown(document.body, {key: "Escape"});
    await waitFor(() => expect(closes).toEqual(["close"]));
  });
});

describe("ModalDialog focus details", () => {
  it("treats a radio group as one tab stop, its checked radio, when wrapping Tab", async () => {
    const view = render(<ModalDialog title="Choose" onClose={() => {}} footer={<button type="button">Done</button>}>
      {(["a", "b"] as const).map(option => <label key={option}><input type="radio" name="choice" value={option} defaultChecked={option === "b"} />{option}</label>)}
      <button type="button">Help</button>
    </ModalDialog>);
    await nextFrame();
    const radios = view.getAllByRole("radio"), done = view.getByRole("button", {name: "Done"});
    expect(radios).toHaveLength(2);
    radios[1].focus();
    expect(fireEvent.keyDown(radios[1], {key: "Tab", shiftKey: true})).toBe(false);
    expect(document.activeElement).toBe(done);
    done.focus();
    expect(fireEvent.keyDown(done, {key: "Tab"})).toBe(false);
    expect(document.activeElement).toBe(radios[1]);
  });

  it("wraps Shift+Tab from any radio of a leading unchecked group", async () => {
    const view = render(<ModalDialog title="Choose" onClose={() => {}} footer={<button type="button">Done</button>}>
      {(["a", "b"] as const).map(option => <label key={option}><input type="radio" name="choice" value={option} />{option}</label>)}
    </ModalDialog>);
    await nextFrame();
    const radios = view.getAllByRole("radio");
    expect(radios).toHaveLength(2);
    radios[1].focus();
    expect(fireEvent.keyDown(radios[1], {key: "Tab", shiftKey: true})).toBe(false);
    expect(document.activeElement).toBe(view.getByRole("button", {name: "Done"}));
  });

  it("holds focus on the dialog itself while busy, and contains Tab normally afterwards", async () => {
    const Busy = ({busy}: {busy: boolean}) => <ModalDialog title="Saving" busy={busy} onClose={() => {}}>
      <button type="button" disabled={busy}>Save</button><button type="button">Help</button>
    </ModalDialog>;
    const view = render(<Busy busy={false} />);
    await nextFrame();
    view.rerender(<Busy busy />);
    const dialog = view.getByRole("dialog");
    expect(dialog.getAttribute("aria-busy")).toBe("true");
    expect(document.activeElement).toBe(dialog);
    expect(fireEvent.keyDown(dialog, {key: "Tab"})).toBe(false);
    expect(document.activeElement).toBe(dialog);
    view.rerender(<Busy busy={false} />);
    const help = view.getByRole("button", {name: "Help"});
    help.focus();
    expect(fireEvent.keyDown(help, {key: "Tab"})).toBe(false);
    expect(document.activeElement).toBe(view.getByRole("button", {name: "Save"}));
  });

  it("leaves focus that moved inside the dialog before the initial-focus frame", async () => {
    const view = render(<ModalDialog title="Series" onClose={() => {}}><input aria-label="Step" /><input aria-label="Stop" /></ModalDialog>);
    const stop = view.getByRole("textbox", {name: "Stop"});
    stop.focus();
    await nextFrame();
    expect(document.activeElement).toBe(stop);
  });
});

describe("ModalDialog header", () => {
  it("names the dialog by label instead of its visible title when given one", () => {
    const view = render(<ModalDialog title="Settings" label="Global settings" onClose={() => {}}><input aria-label="Locale" /></ModalDialog>);
    const dialog = view.getByRole("dialog", {name: "Global settings"});
    expect(dialog.hasAttribute("aria-labelledby")).toBe(false);
    expect(view.getByRole("heading", {level: 2}).textContent).toBe("Settings");
    expect(view.queryByRole("dialog", {name: "Settings"})).toBeNull();
  });

  it("puts a header action in the title row and includes it in Tab containment", async () => {
    const view = render(<ModalDialog title="Workbooks" description="Stored in this browser" onClose={() => {}}
      headerAction={<button type="button">Close</button>}><button type="button">New workbook</button></ModalDialog>);
    await nextFrame();
    const close = view.getByRole("button", {name: "Close"}), create = view.getByRole("button", {name: "New workbook"});
    expect(close.parentElement).toBe(view.getByRole("heading", {level: 2}).parentElement!.parentElement);
    expect(document.activeElement).toBe(close);
    expect(view.getByRole("dialog", {name: "Workbooks"}).getAttribute("aria-describedby")).toBe(view.getByText("Stored in this browser").id);
    create.focus();
    expect(fireEvent.keyDown(create, {key: "Tab"})).toBe(false);
    expect(document.activeElement).toBe(close);
  });

  it("scrolls the whole dialog by default, and with fillHeight lays the body out as a column between title and footer", () => {
    const plain = render(<ModalDialog title="Plain" onClose={() => {}} footer={<button type="button">OK</button>}><p>Body</p></ModalDialog>);
    const plainDialog = plain.getByRole("dialog");
    expect(plainDialog.classList.contains("overflow-y-auto")).toBe(true);
    expect(plainDialog.querySelector("[data-modal-body]")).toBeNull();
    plain.unmount();
    const filled = render(<ModalDialog title="Preview" fillHeight onClose={() => {}} footer={<button type="button">OK</button>}><p>Body</p></ModalDialog>);
    const dialog = filled.getByRole("dialog"), body = dialog.querySelector("[data-modal-body]")!;
    expect([...dialog.classList].filter(name => ["flex", "flex-col", "overflow-hidden", "overflow-y-auto"].includes(name)).sort()).toEqual(["flex", "flex-col", "overflow-hidden"]);
    expect(body.textContent).toBe("Body");
    expect([...body.classList].filter(name => ["min-h-0", "flex-1", "flex-col"].includes(name)).sort()).toEqual(["flex-1", "flex-col", "min-h-0"]);
    expect(Array.from(dialog.children, child => child === body ? "body" : child.textContent)).toEqual(["Preview", "body", "OK"]);
  });
});

describe("ModalDialog picking strip", () => {
  it("collapses to a narrow strip at the top-right while picking and recentres afterwards", async () => {
    const {view, dialog} = await openHost();
    const placement = () => [...backdropOf(dialog).classList, ...dialog.classList]
      .filter(name => ["items-center", "justify-center", "items-start", "justify-start", "justify-end", "max-w-sm", "max-w-md"].includes(name)).sort();
    expect(placement()).toEqual(["items-center", "justify-center", "max-w-sm"]);
    fireEvent.click(view.getByRole("button", {name: "Toggle picking"}));
    expect(placement()).toEqual(["items-start", "justify-end", "max-w-md"]);
    fireEvent.click(view.getByRole("button", {name: "Toggle picking"}));
    expect(placement()).toEqual(["items-center", "justify-center", "max-w-sm"]);
  });

  it("hides the header action with the footer while collapsed", () => {
    const view = render(<ModalDialog title="Names" collapsed headerAction={<button type="button">Close names</button>} onClose={() => {}}
      footer={<button type="button">Save</button>}><input aria-label="Refers to" /></ModalDialog>);
    expect(view.queryByRole("button", {name: "Close names"})).toBeNull();
    expect(view.queryByRole("button", {name: "Save"})).toBeNull();
    expect(view.getByRole("textbox", {name: "Refers to"})).toBeTruthy();
    view.rerender(<ModalDialog title="Names" headerAction={<button type="button">Close names</button>} onClose={() => {}}
      footer={<button type="button">Save</button>}><input aria-label="Refers to" /></ModalDialog>);
    expect(view.getByRole("button", {name: "Close names"})).toBeTruthy();
    expect(view.getByRole("button", {name: "Save"})).toBeTruthy();
  });
});

describe("ModalDialog pick surface", () => {
  // The workspace provides the grid; while a range field in the dialog has focus, the grid's area is open to the pointer.
  function PickHost({collapsed = false, onControl, onTarget}: {collapsed?: boolean; onControl?: (type: string) => void; onTarget?: (type: string) => void}) {
    const surface = useRef<HTMLDivElement>(null);
    return <ModalPickSurface.Provider value={surface}>
      <div ref={node => {
        surface.current = node;
        if (node) node.getBoundingClientRect = () => ({left: 10, top: 40, right: 610, bottom: 440, width: 600, height: 400, x: 10, y: 40, toJSON: () => ({})});
      }} data-testid="grid">
        <div data-testid="cells" {...{[PICK_TARGET_ATTRIBUTE]: ""}} onPointerDown={() => onTarget?.("pointerdown")} onClick={() => onTarget?.("click")}
          onDoubleClick={() => onTarget?.("dblclick")} onContextMenu={() => onTarget?.("contextmenu")} onAuxClick={() => onTarget?.("auxclick")}>
          <button type="button" onPointerDown={() => onControl?.("pointerdown")} onMouseDown={() => onControl?.("mousedown")} onClick={() => onControl?.("click")}
            onContextMenu={() => onControl?.("contextmenu")}>Filter</button>
        </div>
      </div>
      <ModalDialog title="Create table" collapsed={collapsed} dismissOnBackdrop onClose={() => {}}>
        <input aria-label="Range" {...{[PICK_FIELD_ATTRIBUTE]: ""}} />
        <input aria-label="Name" />
      </ModalDialog>
    </ModalPickSurface.Provider>;
  }
  const blocker = (view: ReturnType<typeof render>) => view.container.ownerDocument.querySelector<HTMLElement>("[data-modal-blocker]");

  it("opens the pick surface's rectangle only while a range field has focus, keeping the rest of the page blocked", () => {
    const view = render(<PickHost />), backdrop = backdropOf(view.getByRole("dialog"));
    expect(blocker(view)).toBeNull();
    expect(backdrop.className).not.toContain("pointer-events-none");
    act(() => view.getByRole("textbox", {name: "Range"}).focus());
    expect(backdrop.className).toContain("pointer-events-none");
    expect(backdrop.className).toContain("bg-backdrop");
    expect(blocker(view)!.style.clipPath).toBe("polygon(evenodd, 0 0, 100% 0, 100% 100%, 0 100%, 0 0, 10px 40px, 610px 40px, 610px 440px, 10px 440px, 10px 40px)");
    expect(blocker(view)!.className).toContain("pointer-events-auto");
    act(() => view.getByRole("textbox", {name: "Name"}).focus());
    expect(blocker(view)).toBeNull();
    expect(backdrop.className).not.toContain("pointer-events-none");
    act(() => view.getByRole("textbox", {name: "Range"}).focus());
    act(() => view.getByRole("textbox", {name: "Range"}).blur());
    expect(blocker(view)).toBeNull();
  });

  it("lets only selection gestures on pick targets act while the opening is shown: grid controls stand down", () => {
    const control: string[] = [], target: string[] = [];
    const view = render(<PickHost onControl={type => control.push(type)} onTarget={type => target.push(type)} />);
    const grid = view.getByTestId("grid"), cells = view.getByTestId("cells"), filter = view.getByRole("button", {name: "Filter"});
    act(() => view.getByRole("textbox", {name: "Range"}).focus());
    expect(grid.hasAttribute("data-pick-only")).toBe(true);
    expect([fireEvent.pointerDown(filter), fireEvent.mouseDown(filter), fireEvent.click(filter), fireEvent.contextMenu(filter)]).toEqual([false, false, false, false]);
    expect(control).toEqual([]);
    expect(document.activeElement).toBe(view.getByRole("textbox", {name: "Range"}));
    fireEvent.pointerDown(cells); fireEvent.click(cells);
    expect(target).toEqual(["pointerdown", "click"]);
    // Even on a pick target, a double click (edit), a context menu or an auxiliary click never acts.
    expect([fireEvent.doubleClick(cells), fireEvent.contextMenu(cells), fireEvent(cells, new MouseEvent("auxclick", {bubbles: true, cancelable: true, button: 1}))])
      .toEqual([false, false, false]);
    expect(target).toEqual(["pointerdown", "click"]);
    // Once the field loses focus the grid is itself again.
    act(() => view.getByRole("textbox", {name: "Name"}).focus());
    expect(grid.hasAttribute("data-pick-only")).toBe(false);
    fireEvent.click(filter);
    expect(control).toEqual(["click"]);
  });

  it("needs no opening while collapsed: the whole backdrop lets the pointer through", () => {
    const view = render(<PickHost collapsed />), backdrop = backdropOf(view.getByRole("dialog"));
    // The strip sits at the top-right corner of the pick surface, clear of the name box and formula bar above it.
    expect([backdrop.style.paddingTop, backdrop.style.paddingRight]).toEqual(["48px", `${window.innerWidth - 610 + 8}px`]);
    act(() => view.getByRole("textbox", {name: "Range"}).focus());
    expect(blocker(view)).toBeNull();
    expect(backdrop.className).toContain("pointer-events-none");
  });
});

describe("useFocusScope details", () => {
  it("leaves an Escape that ends an IME composition to the IME", async () => {
    const onClose = vi.fn();
    const view = render(<ModalDialog title="Rename" onClose={onClose}><input aria-label="Name" /></ModalDialog>);
    await nextFrame();
    const name = view.getByRole("textbox", {name: "Name"});
    expect(fireEvent.keyDown(name, {key: "Escape", isComposing: true})).toBe(true);
    expect(fireEvent.keyDown(name, {key: "Escape", keyCode: 229})).toBe(true);
    expect(view.getByRole("dialog")).toBeTruthy();
    expect(onClose.mock.calls).toEqual([]);
  });

  function Card({onClose, onReturnFocus}: {onClose: () => void; onReturnFocus: () => void}) {
    useFocusScope({mode: "card", onClose, onReturnFocus});
    return <div><input aria-label="Find what" /><button type="button">Find next</button></div>;
  }

  it("closes a card on an Escape that reaches the document, after the page's handlers, and holds no Tab", async () => {
    const events: string[] = [];
    const view = render(<div onKeyDown={event => {if (event.key === "Escape") {events.push("grid"); event.preventDefault();}}}>
      <button type="button">Grid</button>
      <Card onClose={() => events.push("close")} onReturnFocus={() => events.push("return")} />
    </div>);
    const next = view.getByRole("button", {name: "Find next"});
    next.focus();
    expect(fireEvent.keyDown(next, {key: "Tab"})).toBe(true);
    expect(document.activeElement).toBe(next);
    fireEvent.keyDown(view.getByRole("button", {name: "Grid"}), {key: "Escape"});
    expect(events).toEqual(["grid", "close"]);
    await nextFrame();
    expect(events).toEqual(["grid", "close", "return"]);
  });

  it("leaves Escape to a modal opened above a card", async () => {
    const events: string[] = [];
    const view = render(<>
      <Card onClose={() => events.push("card")} onReturnFocus={() => {}} />
      <ModalDialog title="Insert" onClose={() => events.push("modal")}><input aria-label="Value" /></ModalDialog>
    </>);
    await nextFrame();
    fireEvent.keyDown(view.getByRole("textbox", {name: "Value"}), {key: "Escape"});
    expect(events).toEqual(["modal"]);
  });
});
