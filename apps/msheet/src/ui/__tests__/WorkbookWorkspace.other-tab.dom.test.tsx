// @vitest-environment jsdom
// "This workbook is also open in another tab" in a React-mounted tab (B), with a second tab (A) mounted on the same
// IndexedDB library and both sharing a fake origin lock manager.
import {installIndexedDb} from "../../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, fireEvent, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createRoot, type Root} from "react-dom/client";
import type {ComponentProps, ReactElement} from "react";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {seedLibrary} from "../../__tests__/workbook-library-test-storage";
import {FakeWebLocks} from "../../__tests__/fake-web-locks";
import {mountWorkbookWorkspace} from "../../mount-workbook-workspace";
import type {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Other-tab tests must not load the legacy store.");});

type Props = ComponentProps<typeof WorkbookWorkspace>;
type Tree = ReactElement<{children: ReactElement<{children: ReactElement<Props>}>}>;
const disposers: (() => void)[] = [];
let locks: FakeWebLocks, element: HTMLDivElement | undefined;
beforeEach(async () => {
  localStorage.clear(); mockGridLayout();
  vi.stubGlobal("ResizeObserver", class {observe() {} disconnect() {} unobserve() {}});
  vi.stubGlobal("Worker", undefined); installIndexedDb();
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const seed = await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).export(runtime.snapshot().document()); runtime.dispose();
  await seedLibrary(seed.bytes);
  locks = new FakeWebLocks();
});
afterEach(async () => {
  await act(async () => {for (const dispose of disposers.splice(0)) dispose();});
  element?.remove(); element = undefined;
  vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();
});

/** Tab A: a workspace whose renders are only recorded. */
async function openRecordedTab() {
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root;
  disposers.push(await mountWorkbookWorkspace(root, {tabLocks: locks.tab()}));
  return {props: () => (render.mock.calls.at(-1)![0] as Tree).props.children.props.children.props};
}
/** Tab B: a workspace rendered into the document. */
async function openRenderedTab() {
  element = document.createElement("div"); document.body.appendChild(element);
  const root = createRoot(element), render = root.render.bind(root);
  let props!: Props;
  vi.spyOn(root, "render").mockImplementation(tree => {props = (tree as Tree).props.children.props.children.props; render(tree);});
  await act(async () => {disposers.push(await mountWorkbookWorkspace(root, {tabLocks: locks.tab()}));});
  return {container: element, props: () => props};
}
/** Two tabs on the same workbook: B shows the warning. */
async function twoTabs() {
  const a = await openRecordedTab();
  await act(async () => {for (let index = 0; index < 20; index++) await Promise.resolve();});
  const b = await openRenderedTab();
  const warning = await within(b.container).findByTestId("workbook-other-tab-warning");
  return {a, b, warning};
}
/** A switches to a copy of the workbook: B takes the workbook over and its warning goes. */
async function aSwitchesAway(a: Awaited<ReturnType<typeof openRecordedTab>>, b: Awaited<ReturnType<typeof openRenderedTab>>) {
  const before = a.props().workbookId;
  await act(async () => {await a.props().onMakeCopy!();});
  await waitFor(() => expect(a.props().workbookId).not.toBe(before));
  await waitFor(() => expect(within(b.container).queryByTestId("workbook-other-tab-warning")).toBeNull());
}

it("lets the tab edit cells through the grid while the warning is shown", async () => {
  const {b, warning} = await twoTabs(), user = userEvent.setup();
  expect(within(b.container).getByTestId("workbook-workspace-root").hasAttribute("inert")).toBe(false);
  const grid = within(b.container).getByTestId("workbook-grid");
  act(() => grid.focus());
  await user.keyboard("Plan{Enter}");
  await waitFor(() => expect(b.props().session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Plan"));
  expect(b.props().session.snapshot().editing).toBeNull();
  expect(within(b.container).getByTestId("workbook-other-tab-warning")).toBe(warning);
  expect(within(b.container).getByTestId("workbook-workspace-root").hasAttribute("inert")).toBe(false);
});

it.each([["without", false], ["with", true]])("returns focus to the grid when the warning goes away while its Dismiss button has focus (%s a blur on removal)", async (_name, blurOnRemoval) => {
  const {a, b, warning} = await twoTabs(), user = userEvent.setup();
  const dismiss = within(warning).getByRole("button", {name: "Dismiss notification"});
  act(() => dismiss.focus());
  // Some browsers report a blur with no new target as the focused button is removed.
  if (blurOnRemoval) fireEvent.blur(dismiss, {relatedTarget: null});
  await aSwitchesAway(a, b);
  expect(document.activeElement).toBe(within(b.container).getByTestId("workbook-grid"));
  await user.keyboard("x");
  await waitFor(() => expect(b.props().session.snapshot().editing?.input).toBe("x"));
});

it("lets later information notices expire after the hovered warning goes away", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  const {a, b} = await twoTabs();
  fireEvent.mouseEnter(within(b.container).getByTestId("workbook-message-area"));
  await aSwitchesAway(a, b);
  await act(async () => {await b.props().session.createSheet("Next");});
  expect(within(b.container).getByTestId("workbook-sheet-feedback").textContent).toBe("Sheet added");
  vi.setSystemTime(Date.now() + 5_001);
  // Any render re-selects the notices.
  await act(async () => {b.props().onDisplayLanguageChange!("en");});
  expect(within(b.container).queryByTestId("workbook-sheet-feedback")).toBeNull();
});
