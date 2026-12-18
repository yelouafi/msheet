// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {useState} from "react";
import {afterAll, afterEach, beforeAll, describe, expect, it} from "vitest";
import {Button, IconButton} from "../kit/Button";
import {Checkbox} from "../kit/Checkbox";
import {Choice, ChoiceList} from "../kit/ChoiceList";
import {Field} from "../kit/Field";
import {InlineError} from "../kit/InlineError";
import {NumberInput, Select, TextInput} from "../kit/inputs";
import {RadioGroup} from "../kit/RadioGroup";
import {KitGallery} from "../kit/KitGallery";
import {UiLanguageProvider, useUiStrings} from "../kit/ui-language";

afterEach(cleanup);

describe("Button", () => {
  it("defaults to type=button so it never submits an enclosing form", () => {
    let submitted = 0;
    const view = render(<form onSubmit={event => {event.preventDefault(); submitted += 1;}}><Button>Cancel</Button><Button type="submit" variant="primary">OK</Button></form>);
    const cancel = view.getByRole("button", {name: "Cancel"});
    expect(cancel.getAttribute("type")).toBe("button");
    fireEvent.click(cancel);
    expect(submitted).toBe(0);
    fireEvent.click(view.getByRole("button", {name: "OK"}));
    expect(submitted).toBe(1);
  });

  it("is disabled and inert when disabled, and merges layout classes", async () => {
    const clicks: string[] = [];
    const view = render(<Button disabled className="ml-2" onClick={() => clicks.push("x")}>Apply</Button>);
    const button = view.getByRole("button", {name: "Apply"}) as HTMLButtonElement;
    expect(button.disabled).toBe(true);
    await userEvent.click(button);
    expect(clicks).toEqual([]);
    expect(button.className.split(" ")).toContain("ml-2");
    expect(button.className.split(" ")).toContain("rounded-control");
  });

  it("styles variants with tokens: primary uses the accent", () => {
    const view = render(<><Button variant="primary">P</Button><Button variant="danger">D</Button></>);
    expect(view.getByRole("button", {name: "P"}).className.split(" ")).toContain("bg-accent");
    expect(view.getByRole("button", {name: "D"}).className.split(" ")).toContain("bg-danger");
  });

  it("styles danger-subtle as danger text and border without a fill", () => {
    const view = render(<Button variant="danger-subtle">Remove</Button>);
    const classes = view.getByRole("button", {name: "Remove"}).className.split(" ");
    expect(classes).toEqual(expect.arrayContaining(["text-danger", "border", "border-danger", "bg-surface"]));
    expect(classes.filter(name => name === "bg-danger" || name === "bg-accent")).toEqual([]);
  });
});

describe("IconButton", () => {
  it("exposes its label as accessible name and tooltip", () => {
    const view = render(<IconButton label="Close panel"><svg aria-hidden="true" /></IconButton>);
    const button = view.getByRole("button", {name: "Close panel"});
    expect(button.getAttribute("title")).toBe("Close panel");
    expect(button.getAttribute("type")).toBe("button");
  });
});

describe("ChoiceList", () => {
  const described = (element: HTMLElement) => (element.getAttribute("aria-describedby") ?? "").split(" ").filter(Boolean)
    .map(id => document.getElementById(id)?.textContent);
  it("describes each action by its own consequence and warning, merged with the action's own description", () => {
    const view = render(<><p id="own">Own note</p><ChoiceList>
      <Choice action={<Button aria-describedby="own">Replace</Button>} description="Removes the copy." warning="Edits are lost." />
      <Choice action={<Button>Keep both</Button>} description="Opens a second workbook." />
    </ChoiceList></>);
    expect(view.getAllByRole("listitem")).toHaveLength(2);
    expect(described(view.getByRole("button", {name: "Replace"}))).toEqual(["Own note", "Removes the copy.", "Edits are lost."]);
    expect(described(view.getByRole("button", {name: "Keep both"}))).toEqual(["Opens a second workbook."]);
    expect(view.getByText("Edits are lost.").closest("li")).toBe(view.getByRole("button", {name: "Replace"}).closest("li"));
  });
});

describe("Field", () => {
  it("labels its control and describes it with the hint", () => {
    const view = render(<Field label="Name" hint="Letters only"><TextInput /></Field>);
    const input = view.getByRole("textbox", {name: "Name"});
    const describedBy = input.getAttribute("aria-describedby")!.split(" ");
    expect(describedBy).toHaveLength(1);
    expect(document.getElementById(describedBy[0]!)!.textContent).toBe("Letters only");
    expect(input.getAttribute("aria-invalid")).toBeNull();
  });

  it("marks the control invalid and announces the error, keeping the control's own description", () => {
    const view = render(<><p id="own">Own note</p><Field label="Name" hint="Letters only" error="Name is required"><TextInput aria-describedby="own" /></Field></>);
    const input = view.getByRole("textbox", {name: "Name"});
    expect(input.getAttribute("aria-invalid")).toBe("true");
    const texts = input.getAttribute("aria-describedby")!.split(" ").map(id => document.getElementById(id)!.textContent);
    expect(texts).toEqual(["Own note", "Letters only", "Name is required"]);
    expect(view.getByRole("alert").textContent).toBe("Name is required");
    expect(input.className.split(" ")).toContain("border-danger");
  });

  it("keeps an explicit control id", () => {
    const view = render(<Field label="Rows"><Select id="rows-select"><option>1</option></Select></Field>);
    expect(view.getByRole("combobox", {name: "Rows"}).id).toBe("rows-select");
  });
});

describe("inputs", () => {
  it("NumberInput is a decimal text input, not type=number, and passes the raw text to the caller", () => {
    const values: string[] = [];
    const view = render(<Field label="Step"><NumberInput onChange={event => values.push(event.target.value)} /></Field>);
    const input = view.getByRole("textbox", {name: "Step"}) as HTMLInputElement;
    expect(input.type).toBe("text");
    expect(input.inputMode).toBe("decimal");
    fireEvent.change(input, {target: {value: "1,5"}});
    expect(values).toEqual(["1,5"]);
  });

  it("disabled NumberInput is skipped by Tab and ignores typing", async () => {
    const user = userEvent.setup();
    const view = render(<><button type="button">Before</button><NumberInput aria-label="Step" disabled defaultValue="2" /><button type="button">After</button></>);
    const input = view.getByRole("textbox", {name: "Step"}) as HTMLInputElement;
    expect(input.disabled).toBe(true);
    view.getByRole("button", {name: "Before"}).focus();
    await user.tab();
    expect(document.activeElement).toBe(view.getByRole("button", {name: "After"}));
    await user.type(input, "5");
    expect(input.value).toBe("2");
  });

  it("disabled TextInput and Select are disabled", () => {
    const view = render(<><TextInput aria-label="A" disabled /><Select aria-label="B" disabled><option>x</option></Select></>);
    expect((view.getByRole("textbox", {name: "A"}) as HTMLInputElement).disabled).toBe(true);
    expect((view.getByRole("combobox", {name: "B"}) as HTMLSelectElement).disabled).toBe(true);
  });
});

describe("Checkbox", () => {
  it("is labelled by its text and toggles from the label", async () => {
    const view = render(<Checkbox label="Headers" defaultChecked={false} />);
    const box = view.getByRole("checkbox", {name: "Headers"}) as HTMLInputElement;
    await userEvent.click(view.getByText("Headers"));
    expect(box.checked).toBe(true);
  });

  it("does not toggle when disabled", async () => {
    const view = render(<Checkbox label="Headers" disabled />);
    const box = view.getByRole("checkbox", {name: "Headers"}) as HTMLInputElement;
    await userEvent.click(box);
    expect(box.checked).toBe(false);
  });
});

function Directions({disabled, error}: {disabled?: boolean; error?: string}) {
  const [value, setValue] = useState<"down" | "right" | "up">("down");
  return <><RadioGroup legend="Shift cells" value={value} onChange={setValue} disabled={disabled} error={error} hint="Pick one"
    options={[{value: "down", label: "Down"}, {value: "right", label: "Right"}, {value: "up", label: "Up", disabled: true}]} /><output>{value}</output></>;
}

describe("RadioGroup", () => {
  // user-event walks native radio groups with CSS.escape, which jsdom does not provide.
  const original = Object.getOwnPropertyDescriptor(window, "CSS");
  beforeAll(() => {
    if (typeof window.CSS?.escape === "function") return;
    Object.defineProperty(window, "CSS", {configurable: true, writable: true, value: {...window.CSS, escape: (value: string) => value.replace(/["\\]/g, match => `\\${match}`)}});
  });
  afterAll(() => {
    if (original) Object.defineProperty(window, "CSS", original);
    else Reflect.deleteProperty(window, "CSS");
  });

  it("is a group named by its legend and described by its hint", () => {
    const view = render(<Directions />);
    const group = view.getByRole("group", {name: "Shift cells"});
    expect(group.tagName).toBe("FIELDSET");
    expect(document.getElementById(group.getAttribute("aria-describedby")!)!.textContent).toBe("Pick one");
    const radios = view.getAllByRole("radio") as HTMLInputElement[];
    expect(radios.map(radio => radio.checked)).toEqual([true, false, false]);
    expect(new Set(radios.map(radio => radio.name)).size).toBe(1);
  });

  it("moves the choice with arrow keys and skips disabled options", async () => {
    const user = userEvent.setup();
    const view = render(<Directions />);
    const [down, right] = view.getAllByRole("radio") as HTMLInputElement[];
    down!.focus();
    await user.keyboard("{ArrowDown}");
    expect(document.activeElement).toBe(right);
    expect(view.container.querySelector("output")!.textContent).toBe("right");
    await user.keyboard("{ArrowDown}");
    expect(view.container.querySelector("output")!.textContent).toBe("down");
  });

  it("is one Tab stop that enters at the checked radio", async () => {
    const user = userEvent.setup();
    const view = render(<><button type="button">Before</button><Directions /><button type="button">After</button></>);
    await user.click(view.getByRole("radio", {name: "Right"}));
    view.getByRole("button", {name: "Before"}).focus();
    await user.tab();
    expect(document.activeElement).toBe(view.getByRole("radio", {name: "Right"}));
    await user.tab();
    expect(document.activeElement).toBe(view.getByRole("button", {name: "After"}));
  });

  it("selects on click and ignores clicks while disabled", async () => {
    const view = render(<Directions />);
    await userEvent.click(view.getByRole("radio", {name: "Right"}));
    expect(view.container.querySelector("output")!.textContent).toBe("right");
    cleanup();
    const disabled = render(<Directions disabled />);
    await userEvent.click(disabled.getByRole("radio", {name: "Right"}));
    expect(disabled.container.querySelector("output")!.textContent).toBe("down");
  });

  it("announces its error and links it to the group", () => {
    const view = render(<Directions error="Choose a direction" />);
    const ids = view.getByRole("group", {name: "Shift cells"}).getAttribute("aria-describedby")!.split(" ");
    expect(ids.map(id => document.getElementById(id)!.textContent)).toEqual(["Pick one", "Choose a direction"]);
    expect(view.getByRole("alert").textContent).toBe("Choose a direction");
  });

  it("describes an option by its own description line only", () => {
    const view = render(<RadioGroup legend="Format" value="xlsx" onChange={() => {}}
      options={[{value: "xlsx", label: "Excel workbook (.xlsx)", description: "Opens in Excel."}, {value: "csv", label: "CSV"}]} />);
    const radios = view.getAllByRole("radio") as HTMLInputElement[];
    expect(radios).toHaveLength(2);
    expect(view.getByRole("radio", {name: "Excel workbook (.xlsx)"})).toBe(radios[0]);
    expect(document.getElementById(radios[0]!.getAttribute("aria-describedby")!)!.textContent).toBe("Opens in Excel.");
    expect(radios[1]!.hasAttribute("aria-describedby")).toBe(false);
  });
});

describe("InlineError", () => {
  it("is an alert", () => {
    const view = render(<InlineError>Failed</InlineError>);
    expect(view.getByRole("alert").textContent).toBe("Failed");
  });
});

function Probe() {
  const {t} = useUiStrings();
  return <span data-testid="probe">{t("cellShift.cancel")}</span>;
}

describe("UiLanguageProvider", () => {
  it("gives descendants strings for the provided language and follows changes", () => {
    const view = render(<UiLanguageProvider displayLanguage="fr"><Probe /></UiLanguageProvider>);
    expect(view.getByTestId("probe").textContent).toBe("Annuler");
    view.rerender(<UiLanguageProvider displayLanguage="en"><Probe /></UiLanguageProvider>);
    expect(view.getByTestId("probe").textContent).toBe("Cancel");
  });

  it("lets a nested provider override the root language", () => {
    const view = render(<UiLanguageProvider displayLanguage="en"><UiLanguageProvider displayLanguage="fr"><Probe /></UiLanguageProvider></UiLanguageProvider>);
    expect(view.getByTestId("probe").textContent).toBe("Annuler");
  });
});

describe("KitGallery", () => {
  it("shows every kit component in default, focus, disabled and error states", () => {
    const view = render(<KitGallery />);
    const states = ["default", "focus", "disabled", "error"];
    // The panel demo's sections are regions of their own (pinned in its own test); the state rows come first.
    const panelDemo = view.getByTestId("kit-panel-demos");
    expect(view.getAllByRole("region").filter(region => !panelDemo.contains(region)).map(region => region.getAttribute("aria-label"))).toEqual(states);
    expect(within(panelDemo).getAllByRole("region").map(region => region.getAttribute("aria-label"))).toEqual(["Layout and style", "Group Sales"]);
    for (const state of states) {
      const section = view.getByTestId(`kit-gallery-${state}`);
      const buttons = [...section.querySelectorAll("button")];
      expect(buttons.map(button => button.getAttribute("aria-label") ?? button.textContent)).toEqual(["primary", "secondary", "danger", "danger-subtle", "ghost", "small", "Copy"]);
      expect(buttons.every(button => button.disabled === (state === "disabled"))).toBe(true);
      expect(section.querySelectorAll("input[type=text]")).toHaveLength(2);
      expect(section.querySelectorAll("select")).toHaveLength(1);
      expect(section.querySelectorAll("input[type=checkbox]")).toHaveLength(1);
      expect(section.querySelectorAll("input[type=radio]")).toHaveLength(2);
      expect(section.querySelectorAll("[role=alert]").length).toBe(state === "error" ? 5 : 0);
    }
    expect(document.activeElement).toBe(view.getByTestId("kit-gallery-focus").querySelector("input[type=text]"));
  });

  it("shows a lazy panel slot loading and after a failed load", async () => {
    const view = render(<KitGallery />);
    const demos = within(view.getByTestId("kit-lazy-surface-demos"));
    const error = await demos.findByTestId("lazy-surface-error");
    expect(demos.getAllByRole("status").map(status => status.textContent)).toEqual(["Loading Chart…"]);
    expect(within(error).getAllByRole("button").map(button => button.textContent)).toEqual(["Retry"]);
    expect(demos.getAllByTestId("lazy-surface-frame")).toHaveLength(2);
  });

  it("opens the modal and full-screen lazy slots, which Cancel and Close dismiss", async () => {
    const view = render(<KitGallery />);
    const demos = within(view.getByTestId("kit-lazy-surface-demos"));
    for (const [open, heading] of [["Modal loading", null], ["Full-screen loading", "Print preview"]] as const) {
      fireEvent.click(demos.getByRole("button", {name: open}));
      const frame = await within(document.body).findByTestId("lazy-surface-cancel");
      expect(within(document.body).getAllByRole("status").some(status => status.textContent === `Loading ${heading ?? "Settings"}…`)).toBe(true);
      expect(within(frame.closest('[data-testid="lazy-surface-frame"]') as HTMLElement).queryByRole("heading", {level: 2})?.textContent ?? null).toBe(heading);
      fireEvent.click(frame);
      expect(within(document.body).queryByTestId("lazy-surface-cancel")).toBeNull();
    }
    fireEvent.click(demos.getByRole("button", {name: "Modal failed"}));
    const failed = await within(document.body).findByRole("dialog", {name: "Couldn’t open Settings"});
    expect(within(failed).getAllByRole("button").map(button => button.textContent)).toEqual(["Close", "Retry"]);
    fireEvent.click(within(failed).getByRole("button", {name: "Close"}));
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Couldn’t open Settings"})).toBeNull());
  });

  it("opens ModalDialog as a form, a confirmation and a picking dialog", () => {
    const view = render(<KitGallery />);
    const dialogs = within(view.getByTestId("kit-dialog-demos"));
    fireEvent.click(dialogs.getByRole("button", {name: "Open form dialog"}));
    const form = view.getByRole("dialog", {name: "Create table"});
    expect(form.tagName).toBe("FORM");
    fireEvent.mouseDown(form.parentElement!);
    expect(view.getAllByRole("dialog")).toHaveLength(1);
    fireEvent.click(within(form).getByRole("button", {name: "Cancel"}));
    expect(view.queryByRole("dialog")).toBeNull();
    fireEvent.click(dialogs.getByRole("button", {name: "Open confirmation"}));
    fireEvent.mouseDown(view.getByRole("dialog", {name: "Delete sheet?"}).parentElement!);
    expect(view.queryByRole("dialog")).toBeNull();
    fireEvent.click(dialogs.getByRole("button", {name: "Open choices dialog"}));
    const choices = view.getByRole("dialog", {name: "Open workbook"});
    expect(within(choices).getAllByRole("button").map(button => button.textContent)).toEqual(["Open saved copy", "Replace saved copy", "Keep both", "Cancel"]);
    fireEvent.click(within(choices).getByRole("button", {name: "Cancel"}));
    expect(view.queryByRole("dialog")).toBeNull();
    fireEvent.click(dialogs.getByRole("button", {name: "Open picking dialog"}));
    expect(view.getByRole("dialog", {name: "Create table (picking)"}).hasAttribute("aria-modal")).toBe(false);
  });

  it("shows a sortable table with badges whose header button toggles the order and aria-sort", () => {
    const view = render(<KitGallery />);
    const table = within(view.getByTestId("kit-table-demos")).getByRole("table", {name: "Workbooks"});
    const names = () => within(table).getAllByRole("row").slice(1).map(row => row.querySelector("td")!.textContent);
    expect(within(table).getAllByRole("columnheader").map(cell => cell.textContent)).toEqual(["Name", "Source", "Size", "Actions"]);
    const name = within(table).getAllByRole("columnheader")[0];
    expect(name.getAttribute("aria-sort")).toBe("ascending");
    expect(within(table).getAllByRole("columnheader").slice(1).map(cell => cell.hasAttribute("aria-sort"))).toEqual([false, false, false]);
    expect(names()).toEqual(["BudgetCurrent", "Plan", "Scratch"]);
    fireEvent.click(within(name).getByRole("button", {name: "Name"}));
    expect(name.getAttribute("aria-sort")).toBe("descending");
    expect(names()).toEqual(["Scratch", "Plan", "BudgetCurrent"]);
    // Only sortable headers are buttons; a hidden header label still names its column.
    expect(within(table).getAllByRole("columnheader").map(cell => cell.querySelector("button") !== null)).toEqual([true, false, false, false]);
    expect(within(table).getAllByRole("columnheader")[3].querySelector(".sr-only")?.textContent).toBe("Actions");
  });

  it("shows menu item states, a submenu and a menu in a popover", async () => {
    const view = render(<KitGallery />);
    const demos = within(view.getByTestId("kit-menu-demos"));
    const inline = demos.getByRole("menu", {name: "Menu items"});
    expect([...inline.querySelectorAll<HTMLButtonElement>('[role^="menuitem"]')].map(item => [item.textContent, item.getAttribute("role"), item.disabled]))
      .toEqual([["CopyCtrl+C", "menuitem", false], ["Wrap", "menuitemradio", false], ["Unavailable", "menuitem", true], ["Delete sheet", "menuitem", false], ["Paste special", "menuitem", false], ["Open recent", "menuitem", false]]);
    fireEvent.mouseEnter(within(inline).getByRole("menuitem", {name: "Paste special"}));
    expect(within(inline).getByRole("menu", {name: "Paste special"})).toBeTruthy();
    // A submenu loaded when it opens: loading first, then two items of the same name told apart by their second line.
    fireEvent.click(within(inline).getByRole("menuitem", {name: "Open recent"}), {detail: 1});
    const recent = within(inline).getByRole("menu", {name: "Open recent"});
    expect(within(recent).getAllByRole("menuitem").map(item => [item.textContent, (item as HTMLButtonElement).disabled])).toEqual([["Loading…", true]]);
    expect(await within(recent).findByRole("menuitem", {name: "Budget Jan 2, 2026, 9:05 AM"})).toBeTruthy();
    expect(within(recent).getAllByRole("menuitem").map(item => item.textContent))
      .toEqual(["Budget Mar 5, 2026, 2:30 PM", "Budget Jan 2, 2026, 9:05 AM"]);
    expect(demos.queryByRole("menu", {name: "Popover menu"})).toBeNull();
    fireEvent.click(demos.getByRole("button", {name: "Open popover menu"}));
    fireEvent.click(within(demos.getByRole("menu", {name: "Popover menu"})).getByRole("menuitemradio", {name: "Wrap"}));
    expect(demos.queryByRole("menu", {name: "Popover menu"})).toBeNull();
    expect(demos.queryByRole("dialog", {name: "Popover dialog"})).toBeNull();
    fireEvent.click(demos.getByRole("button", {name: "Open popover dialog"}));
    expect((within(demos.getByRole("dialog", {name: "Popover dialog"})).getByRole("textbox", {name: "Table name"}) as HTMLInputElement).value).toBe("Table1");
  });
});
