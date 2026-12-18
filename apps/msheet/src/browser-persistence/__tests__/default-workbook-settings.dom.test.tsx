// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import type {ComponentProps, ReactElement} from "react";
import type {Root} from "react-dom/client";
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {writeXlsx} from "@msheet/xlsx";
import type {WorkbookWorkspace} from "../../ui/WorkbookWorkspace";
import {WorkbookFileWarnings} from "../../ui/WorkbookFileWarnings";
import {mountWorkbookWorkspace} from "../../mount-workbook-workspace";
import {installIndexedDb} from "./indexeddb-test-storage";
import {updatePersistedUiSettings} from "../../store/display-language-persistence";
import {WorkbookSettingsDialog} from "../../ui/WorkbookSettingsDialog";
import {getUiStrings} from "../../ui/ui-messages";

afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

type WorkspaceProps = ComponentProps<typeof WorkbookWorkspace>;
type Tree = ReactElement<{children: ReactElement<{children: ReactElement<WorkspaceProps>}>}>;
const english = {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""} as const;
const french = {...english, locale: "fr-FR"};

async function mountImportWorkspace() {
  installIndexedDb();
  vi.stubGlobal("navigator", {language: "fr-FR"});
  vi.stubGlobal("Worker", undefined);
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  let current: WorkspaceProps;
  const root = {render: (tree: Tree) => {current = tree.props.children.props.children.props;}, unmount() {}} as unknown as Root;
  const dispose = await mountWorkbookWorkspace(root);
  return {workspace: () => current, dispose};
}

// Author caches directly: the runtime exporter requests recalculation on load,
// which would skip the cached-result comparison that produces the hint.
async function regionalXlsx() {
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}], sheets: [{
    name: "Regional", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], merges: [], cells: [
      {row: 0, col: 0, formula: {kind: "dynamic-array", reference: "A1", expression: 'TEXT(1.5,"General")'}, value: {kind: "string", value: "1.5"}},
      {row: 0, col: 1, formula: {kind: "dynamic-array", reference: "B1", expression: "FIXED(1.5,2,TRUE())"}, value: {kind: "string", value: "1.50"}},
    ],
  }]});
  return {name: "Regional.xlsx", size: bytes.length, lastModified: 1234, arrayBuffer: async () => new Uint8Array(bytes).buffer} as File;
}

it("reads changed stored defaults for successive XLSX imports through one mounted host", async () => {
  updatePersistedUiSettings({defaultWorkbookSettings: french});
  const {workspace, dispose} = await mountImportWorkspace();
  try {
    const file = await regionalXlsx();
    await workspace().onOpenFile!(file, async () => "both");
    const first = workspace().session;
    expect(first.snapshot().workbook.settings).toEqual({...french, workbookName: null});
    expect(first.snapshot().workbook.document().sheetOrder).toEqual(["sheet-1"]);
    expect(first.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(2);
    expect(first.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("1,5");
    expect(first.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("1,50");
    expect(first.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});

    // Simulate another tab updating the shared record between operations.
    localStorage.setItem("msheet-ui-settings", JSON.stringify({defaultWorkbookSettings: english}));
    await workspace().onOpenFile!(file, async () => "both");
    const second = workspace().session;
    expect(second).not.toBe(first);
    expect(second.snapshot().workbook.settings).toEqual({...english, workbookName: null});
    expect(second.snapshot().workbook.document().sheetOrder).toEqual(["sheet-1"]);
    expect(second.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(2);
    expect(second.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("1.5");
    expect(second.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("1.50");
    expect(second.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
    expect(workspace().fileNotice).toEqual({fileName: "Regional.xlsx", operation: "open", diagnostics: []});
    expect(await workspace().library!.list()).toHaveLength(3);
  } finally {dispose();}
});

it("publishes and renders the regional-settings hint from a mounted XLSX import with English caches", async () => {
  updatePersistedUiSettings({defaultWorkbookSettings: french, displayLanguage: "en"});
  const {workspace, dispose} = await mountImportWorkspace();
  try {
    await workspace().onOpenFile!(await regionalXlsx(), async () => "both");
    const {session, fileNotice} = workspace();
    expect(session.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(2);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("1,5");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("1,50");
    expect(fileNotice).toEqual({fileName: "Regional.xlsx", operation: "open", diagnostics: [
      {severity: "warning", code: "formula-result", sheetName: "Regional", message: "2 formula(s) compute differently than the results saved in the file (for example A1, B1). msheet shows its own results."},
      {severity: "warning", code: "regional-settings-hint", message: "The file appears to have been calculated with different decimal/thousands separators. Check the workbook's regional settings."},
    ]});
    const view = render(<WorkbookFileWarnings displayLanguage={workspace().displayLanguage} notice={fileNotice} />);
    expect(view.container.querySelector("p")?.textContent).toBe("You are editing a copy saved in this browser. The original file “Regional.xlsx” is not changed.");
    expect(view.container.querySelector("summary")?.textContent).toBe("2 compatibility warnings");
    expect(view.getAllByRole("listitem").map(item => item.textContent)).toEqual([
      "Regional: 2 formula(s) compute differently than the results saved in the file (for example A1, B1). msheet shows its own results.",
      "The file appears to have been calculated with different decimal/thousands separators. Check the workbook's regional settings.",
    ]);
  } finally {dispose();}
});

it("wires browser defaults and operation-time preference reads into the mounted host", async () => {
  installIndexedDb();
  vi.stubGlobal("navigator", {language: "de-DE"});
  vi.stubGlobal("Worker", undefined);
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  const rendered: Tree[] = [];
  const root = {render: (tree: Tree) => {rendered.push(tree);}, unmount() {}} as unknown as Root;
  const dispose = await mountWorkbookWorkspace(root);
  try {
    expect(rendered).toHaveLength(1);
    const first = rendered[0].props.children.props.children.props;
    expect(first.session.snapshot().workbook.settings).toEqual({locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: ",", thousandsSeparator: ".", currencySymbol: "", workbookName: null});
    expect(localStorage.getItem("msheet-ui-settings")).toBeNull();
    updatePersistedUiSettings({defaultWorkbookSettings: {locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy", decimalSeparator: "", thousandsSeparator: "", currencySymbol: "€"}});
    expect((await first.session.pasteText("Existing workbook")).status).toBe("committed");
    await first.onNewWorkbook?.();
    const next = rendered.at(-1)!.props.children.props.children.props;
    expect(next.session).not.toBe(first.session);
    expect(next.session.snapshot().workbook.settings).toEqual({locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy", decimalSeparator: "", thousandsSeparator: "", currencySymbol: "€", workbookName: null});
    expect(next.session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  } finally {dispose();}
});

it("uses the default saved from the Settings dialog for the next new workbook and XLSX import", async () => {
  const {workspace, dispose} = await mountImportWorkspace();
  try {
    const {t} = getUiStrings("en"), current = workspace().session, close = vi.fn();
    expect(current.snapshot().workbook.settings).toEqual({...french, workbookName: null});
    const view = render(<WorkbookSettingsDialog session={current} displayLanguage="en" onDisplayLanguageChange={() => {}} onSaveDefaultWorkbookSettings={workspace().onSaveDefaultWorkbookSettings} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
    fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "en-US"}});
    fireEvent.change(view.getByLabelText(t("settings.functionLanguage")), {target: {value: "fr"}});
    fireEvent.change(view.getByLabelText(t("settings.defaultCurrency")), {target: {value: "CHF"}});
    fireEvent.click(view.getByRole("checkbox", {name: t("settings.saveRegionalDefault")}));
    fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
    await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
    view.unmount();
    const saved = {...english, functionLanguage: "fr", currencySymbol: "CHF", workbookName: null};
    expect((await current.pasteText("Existing workbook")).status).toBe("committed");
    await workspace().onNewWorkbook!();
    const created = workspace().session;
    expect(created).not.toBe(current);
    expect(created.snapshot().workbook.settings).toEqual(saved);
    expect(created.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
    await workspace().onOpenFile!(await regionalXlsx(), async () => "both");
    const imported = workspace().session;
    expect(imported).not.toBe(created);
    expect(imported.snapshot().workbook.settings).toEqual(saved);
    expect(imported.snapshot().workbook.document().sheets["sheet-1"].cells).toHaveLength(2);
    expect(imported.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toBe("1.50");
  } finally {dispose();}
});
