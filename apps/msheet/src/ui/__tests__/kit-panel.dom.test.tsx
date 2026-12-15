// @vitest-environment jsdom
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import {useState} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {ListBox} from "../kit/ListBox";
import {PanelSection, PanelShell, PanelTabs} from "../kit/PanelShell";
import {UiLanguageProvider} from "../kit/ui-language";
import {CommitFieldScopeProvider, createCommitFieldScope, useCommitField} from "../kit/use-commit-field";

afterEach(cleanup);

describe("PanelShell", () => {
  it("names the panel, shows the captured target and wires collapse and close", () => {
    const onCollapse = vi.fn(), onClose = vi.fn();
    const view = render(<UiLanguageProvider displayLanguage="en"><PanelShell label="Chart" title="Chart" target="Chart 1 · Sheet1"
      onCollapse={onCollapse} onClose={onClose}><PanelSection title="Options"><span>body</span></PanelSection></PanelShell></UiLanguageProvider>);
    expect(view.getByRole("complementary", {name: "Chart"})).toBeTruthy();
    expect(view.getByRole("heading", {level: 2}).textContent).toBe("Chart");
    expect(view.getByTestId("panel-target").textContent).toBe("Chart 1 · Sheet1");
    expect(view.getByRole("region", {name: "Options"}).textContent).toBe("Optionsbody");
    fireEvent.click(view.getByRole("button", {name: "Collapse inspector"}));
    fireEvent.click(view.getByRole("button", {name: "Close inspector"}));
    expect(onCollapse).toHaveBeenCalledOnce();
    expect(onClose).toHaveBeenCalledOnce();
  });

  it("shows a blocked draft with a Revert button that reverts the scope's drafts", () => {
    const scope = createCommitFieldScope();
    function Body() {
      const field = useCommitField({value: "A", format: text => text, parse: () => ({ok: false, error: "Invalid"}), commit: () => true, failureMessage: "x"});
      return <input data-testid="field" {...field.inputProps} />;
    }
    const view = render(<UiLanguageProvider displayLanguage="fr"><CommitFieldScopeProvider value={scope}>
      <PanelShell label="Panel" title="Panel" onCollapse={() => {}}><Body /></PanelShell>
    </CommitFieldScopeProvider></UiLanguageProvider>);
    expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
    fireEvent.change(view.getByTestId("field"), {target: {value: "B"}});
    act(() => scope.setBlocked(true));
    expect(view.getByTestId("panel-draft-blocked").textContent).toContain("Corrigez ou annulez");
    fireEvent.click(view.getByRole("button", {name: "Annuler la modification"}));
    expect((view.getByTestId("field") as HTMLInputElement).value).toBe("A");
    expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
  });

  it("shows the panel's own blocked message when it gives one (Draft + Save panels)", () => {
    const scope = createCommitFieldScope();
    function Body() {
      const field = useCommitField({value: "A", format: text => text, parse: () => ({ok: false, error: "Invalid"}), commit: () => true, failureMessage: "x"});
      return <input data-testid="field" {...field.inputProps} />;
    }
    const view = render(<CommitFieldScopeProvider value={scope}>
      <PanelShell label="Panel" title="Panel" blockedMessage="Save or revert to continue." onCollapse={() => {}}><Body /></PanelShell>
    </CommitFieldScopeProvider>);
    fireEvent.change(view.getByTestId("field"), {target: {value: "B"}});
    act(() => scope.setBlocked(true));
    expect(view.getByTestId("panel-draft-blocked").textContent).toBe("Save or revert to continue.Revert");
  });
});

describe("collapsible PanelSection", () => {
  it("is a disclosure button that mounts its content only while open and reports toggles", () => {
    const onOpenChange = vi.fn();
    function Body() {return <span data-testid="body">Content</span>;}
    const view = render(<PanelSection title="Layout" summary="Compact" collapsible testId="section" onOpenChange={onOpenChange}><Body /></PanelSection>);
    const toggle = view.getByRole("button", {name: "Layout", description: "Compact"});
    expect(toggle.getAttribute("aria-expanded")).toBe("false");
    expect(view.queryByTestId("body")).toBeNull();
    expect(view.getByTestId("section").hasAttribute("data-open")).toBe(false);
    fireEvent.click(toggle);
    expect(toggle.getAttribute("aria-expanded")).toBe("true");
    expect(view.getByTestId("body").textContent).toBe("Content");
    expect(document.getElementById(toggle.getAttribute("aria-controls")!)?.contains(view.getByTestId("body"))).toBe(true);
    expect(view.getByTestId("section").hasAttribute("data-open")).toBe(true);
    fireEvent.click(toggle);
    expect(view.queryByTestId("body")).toBeNull();
    expect(onOpenChange.mock.calls).toEqual([[true], [false]]);
  });

  it("starts open with defaultOpen and follows a controlled open value", () => {
    const view = render(<PanelSection title="Sort" collapsible defaultOpen><span data-testid="body" /></PanelSection>);
    expect(view.getByRole("button", {name: "Sort"}).getAttribute("aria-expanded")).toBe("true");
    expect(view.getByTestId("body")).toBeTruthy();
    view.rerender(<PanelSection title="Sort" collapsible open={false}><span data-testid="body" /></PanelSection>);
    expect(view.queryByTestId("body")).toBeNull();
  });
});

describe("invalid kit inputs", () => {
  it("keep the danger border token while invalid, including when focused", async () => {
    const {Field} = await import("../kit/Field");
    const {NumberInput, Select, TextInput} = await import("../kit/inputs");
    const view = render(<>
      <Field label="Bad text" error="Enter a title"><TextInput /></Field>
      <Field label="Bad number" error="Enter a number"><NumberInput /></Field>
      <Field label="Bad choice" error="Choose one"><Select><option>a</option></Select></Field>
      <Field label="Good"><TextInput /></Field>
    </>);
    const classes = (name: string) => view.getByLabelText(name).className.split(" ");
    for (const name of ["Bad text", "Bad number", "Bad choice"]) {
      expect(view.getByLabelText(name).getAttribute("aria-invalid")).toBe("true");
      expect(classes(name)).toEqual(expect.arrayContaining(["border-danger", "aria-invalid:focus:border-danger"]));
    }
    expect(classes("Good")).not.toContain("border-danger");
  });
});

describe("KitGallery panel demo", () => {
  it("shows a panel with its target, a commit field and a list box", async () => {
    const {KitGallery} = await import("../kit/KitGallery");
    const view = render(<KitGallery />);
    const demo = view.getByTestId("kit-panel-demos");
    expect(demo.querySelector('[data-testid="panel-target"]')?.textContent).toBe("Chart 1 · Sheet1");
    const title = view.getByRole("textbox", {name: "Chart title"}) as HTMLInputElement;
    fireEvent.change(title, {target: {value: ""}});
    fireEvent.keyDown(title, {key: "Enter"});
    expect(view.getByText("Enter a title")).toBeTruthy();
    fireEvent.keyDown(title, {key: "Escape"});
    expect(title.value).toBe("Sales by month");
    expect(view.getByRole("listbox", {name: "Fields"}).querySelectorAll('[aria-selected="true"]')).toHaveLength(1);
  });
});

describe("PanelTabs", () => {
  it("selects with click and arrow keys, keeping one tab stop", () => {
    function Tabs() {
      const [active, setActive] = useState<"setup" | "customize" | "data">("setup");
      return <PanelTabs<"setup" | "customize" | "data"> active={active} onChange={setActive} tabs={[{id: "setup", label: "Setup"}, {id: "customize", label: "Customize"}, {id: "data", label: "Data"}]} />;
    }
    const view = render(<Tabs />);
    const tabs = view.getAllByRole("tab");
    expect(tabs).toHaveLength(3);
    expect(tabs.map(tab => [tab.getAttribute("aria-selected"), tab.tabIndex])).toEqual([["true", 0], ["false", -1], ["false", -1]]);
    fireEvent.keyDown(tabs[0], {key: "ArrowLeft"});
    expect(document.activeElement).toBe(view.getByRole("tab", {name: "Data"}));
    expect(view.getByRole("tab", {name: "Data"}).getAttribute("aria-selected")).toBe("true");
    fireEvent.keyDown(document.activeElement!, {key: "ArrowRight"});
    expect(view.getByRole("tab", {name: "Setup"}).getAttribute("aria-selected")).toBe("true");
    fireEvent.click(view.getByRole("tab", {name: "Customize"}));
    expect(view.getAllByRole("tab").map(tab => tab.getAttribute("aria-selected"))).toEqual(["false", "true", "false"]);
  });
});

describe("ListBox", () => {
  function Fields({initial}: {initial?: "region" | "units" | "sales" | "date"}) {
    const [value, setValue] = useState(initial);
    return <ListBox<"region" | "units" | "sales" | "date"> label="Fields" value={value} onChange={setValue} options={[
      {value: "region", label: "Region"}, {value: "units", label: "Units", disabled: true}, {value: "sales", label: "Sales"}, {value: "date", label: "Date"}]} />;
  }
  const selected = (view: ReturnType<typeof render>) => view.getAllByRole("option").filter(option => option.getAttribute("aria-selected") === "true").map(option => option.textContent);

  it("has listbox semantics with one tab stop on the selection, or the first enabled option", () => {
    const empty = render(<Fields />);
    expect(empty.getByRole("listbox", {name: "Fields"})).toBeTruthy();
    expect(empty.getAllByRole("option").map(option => option.tabIndex)).toEqual([0, -1, -1, -1]);
    expect(selected(empty)).toEqual([]);
    empty.unmount();
    const view = render(<Fields initial="sales" />);
    expect(view.getAllByRole("option").map(option => option.tabIndex)).toEqual([-1, -1, 0, -1]);
    expect(view.getByRole("option", {name: "Units"}).getAttribute("aria-disabled")).toBe("true");
  });

  it("moves the selection with arrows, Home and End, skipping disabled options", () => {
    const view = render(<Fields initial="region" />);
    const list = view.getByRole("listbox");
    fireEvent.keyDown(list, {key: "ArrowDown"});
    expect(selected(view)).toEqual(["Sales"]);
    expect(document.activeElement).toBe(view.getByRole("option", {name: "Sales"}));
    fireEvent.keyDown(list, {key: "ArrowUp"});
    expect(selected(view)).toEqual(["Region"]);
    fireEvent.keyDown(list, {key: "End"});
    expect(selected(view)).toEqual(["Date"]);
    fireEvent.keyDown(list, {key: "ArrowDown"});
    expect(selected(view)).toEqual(["Date"]);
    fireEvent.keyDown(list, {key: "Home"});
    expect(selected(view)).toEqual(["Region"]);
  });

  it("selects by click but not a disabled option", () => {
    const view = render(<Fields initial="region" />);
    fireEvent.click(view.getByRole("option", {name: "Units"}));
    expect(selected(view)).toEqual(["Region"]);
    fireEvent.click(view.getByRole("option", {name: "Date"}));
    expect(selected(view)).toEqual(["Date"]);
  });
});

describe("ListBox multi-select", () => {
  type Field = "region" | "units" | "sales" | "date" | "cost";
  function Fields({initial = []}: {initial?: Field[]}) {
    const [state, setState] = useState<{value: readonly Field[]; active?: Field}>({value: initial, active: initial[0]});
    return <ListBox<Field> multiple label="Fields" value={state.value} active={state.active} onChange={(value, active) => setState({value, active})}
      options={[{value: "region", label: "Region"}, {value: "units", label: "Units", disabled: true}, {value: "sales", label: "Sales"},
        {value: "date", label: "Date"}, {value: "cost", label: "Cost"}]} />;
  }
  const selected = (view: ReturnType<typeof render>) => view.getAllByRole("option").filter(option => option.getAttribute("aria-selected") === "true").map(option => option.textContent);
  const option = (view: ReturnType<typeof render>, name: string) => view.getByRole("option", {name});

  it("is aria-multiselectable only when opted in, with one tab stop on the active option", () => {
    const view = render(<Fields initial={["sales", "date"]} />);
    expect(view.getByRole("listbox").getAttribute("aria-multiselectable")).toBe("true");
    expect(view.getAllByRole("option").map(item => item.tabIndex)).toEqual([-1, -1, 0, -1, -1]);
    expect(selected(view)).toEqual(["Sales", "Date"]);
    view.unmount();
    const single = render(<ListBox label="One" value="a" onChange={() => {}} options={[{value: "a", label: "A"}]} />);
    expect(single.getByRole("listbox").hasAttribute("aria-multiselectable")).toBe(false);
  });

  it("selects one option by click, a range by Shift+click and toggles by Ctrl or Cmd+click, skipping disabled options", () => {
    const view = render(<Fields />);
    fireEvent.click(option(view, "Region"));
    expect(selected(view)).toEqual(["Region"]);
    fireEvent.click(option(view, "Date"), {shiftKey: true});
    expect(selected(view)).toEqual(["Region", "Sales", "Date"]);
    expect(document.activeElement).toBe(option(view, "Date"));
    fireEvent.click(option(view, "Sales"), {ctrlKey: true});
    expect(selected(view)).toEqual(["Region", "Date"]);
    fireEvent.click(option(view, "Cost"), {metaKey: true});
    expect(selected(view)).toEqual(["Region", "Date", "Cost"]);
    // The toggled option is the new anchor.
    fireEvent.click(option(view, "Sales"), {shiftKey: true});
    expect(selected(view)).toEqual(["Sales", "Date", "Cost"]);
    fireEvent.click(option(view, "Units"), {ctrlKey: true});
    expect(selected(view)).toEqual(["Sales", "Date", "Cost"]);
    fireEvent.click(option(view, "Date"));
    expect(selected(view)).toEqual(["Date"]);
  });

  it("moves a single selection with arrows, extends with Shift+arrows, toggles with Ctrl+Space and selects all with Ctrl+A", () => {
    const view = render(<Fields initial={["region"]} />);
    const list = view.getByRole("listbox");
    fireEvent.keyDown(list, {key: "ArrowDown"});
    expect(selected(view)).toEqual(["Sales"]);
    fireEvent.keyDown(list, {key: "ArrowDown", shiftKey: true});
    fireEvent.keyDown(list, {key: "ArrowDown", shiftKey: true});
    expect(selected(view)).toEqual(["Sales", "Date", "Cost"]);
    expect(document.activeElement).toBe(option(view, "Cost"));
    fireEvent.keyDown(list, {key: "ArrowUp", shiftKey: true});
    expect(selected(view)).toEqual(["Sales", "Date"]);
    fireEvent.keyDown(list, {key: " ", ctrlKey: true});
    expect(selected(view)).toEqual(["Sales"]);
    fireEvent.keyDown(list, {key: " ", metaKey: true});
    expect(selected(view)).toEqual(["Sales", "Date"]);
    fireEvent.keyDown(list, {key: "Home"});
    expect(selected(view)).toEqual(["Region"]);
    fireEvent.keyDown(list, {key: "a", ctrlKey: true});
    expect(selected(view)).toEqual(["Region", "Sales", "Date", "Cost"]);
  });

  it("extends from the initially active option before anything was chosen", () => {
    const keys = render(<Fields initial={["sales"]} />);
    fireEvent.keyDown(keys.getByRole("listbox"), {key: "ArrowDown", shiftKey: true});
    expect(selected(keys)).toEqual(["Sales", "Date"]);
    keys.unmount();
    const pointer = render(<Fields initial={["sales"]} />);
    fireEvent.click(option(pointer, "Cost"), {shiftKey: true});
    expect(selected(pointer)).toEqual(["Sales", "Date", "Cost"]);
  });
});
