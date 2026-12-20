// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement print preview must not load the legacy store.");});
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {getPrintTextFontCss, type PrintTextFont} from "@msheet/renderer";
import {WorkbookPrintPreview} from "../WorkbookPrintPreview";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
// Round CSS serialization noise only; expectations remain literal millimetres.
const mm = (style: string) => `${Number(Number.parseFloat(style).toFixed(6))}mm`;
it("renders an outside owner in the independent text layer at its page-window clip", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "abcdefghijklmnopqrstuvwxyzabcdefghij"}]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {fontSize: 16, bgColor: "#ff0000", strikethrough: true}}]})).status).toBe("committed");
  expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
    orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "custom", topMm: 0, leftMm: 5, bottomMm: 0, rightMm: 0},
    scaling: {kind: "actual"}, printGridlines: true, printHeadings: false,
    printArea: [{start: {row: 0, col: 3}, end: {row: 1, col: 7}}],
  }})).status).toBe("committed");
  expect((await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 2, hyperlink: {kind: "external", target: "https://example.com"}}]})).status).toBe("committed");
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
  expect(view.getAllByTestId("print-preview-page")).toHaveLength(1);
  expect(view.queryAllByTestId("print-cell")).toHaveLength(0);
  const clips = view.getAllByTestId("print-cell-text-clip");
  expect(clips).toHaveLength(1);
  expect(mm(clips[0].style.left)).toBe("5mm");
  expect(mm(clips[0].style.width)).toBe("132.291667mm");
  const text = view.getByText("abcdefghijklmnopqrstuvwxyzabcdefghij").parentElement!;
  expect(mm(text.style.left)).toBe("-26.458333mm");
  expect(text.style.textDecoration).toBe("underline line-through");
  expect(text.style.color).toBe("rgb(5, 99, 193)");
  expect(text.closest('[data-testid="print-cell"]')).toBeNull();
  const lines = view.getAllByTestId("print-gridline-vertical");
  expect(lines).toHaveLength(6);
  expect(lines.map(line => [line.getAttribute("data-segment-key"), mm(line.style.top), mm(line.style.height)])).toEqual([
    ["v:0:0", "0mm", "12.7mm"], ["v:1:1", "6.35mm", "6.35mm"], ["v:2:1", "6.35mm", "6.35mm"],
    ["v:3:1", "6.35mm", "6.35mm"], ["v:4:0", "0mm", "12.7mm"], ["v:5:0", "0mm", "12.7mm"],
  ]);
  expect(view.container.querySelector('[data-segment-key="v:1:0"]')).toBeNull();
  view.unmount(); session.dispose();
});
it("blocks printing an oversized preview and recovers when the scope is reduced", async () => {
  const session = createWorkbookSession({rows: 200_000, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "First"}, {row: 150_000, col: 0, input: "Last"}]});
  const print = vi.spyOn(window, "print").mockImplementation(() => {});
  const view = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} onClose={() => {}} />);
  expect(view.getByRole("alert").textContent).toContain("row/column limit");
  expect((view.getByTestId("print-browser-button") as HTMLButtonElement).disabled).toBe(true);
  expect(view.queryByTestId("print-preview-page")).toBeNull();
  fireEvent.change(view.getByTestId("print-scope"), {target: {value: "selection"}});
  await waitFor(() => expect(view.queryByRole("alert")).toBeNull());
  expect(view.getByTestId("print-cell-text").textContent).toBe("First");
  fireEvent.click(view.getByTestId("print-browser-button")); expect(print).toHaveBeenCalledTimes(1);
  view.unmount(); session.dispose();
});
it("reports invalid settings without changing the committed preview", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const view = render(<WorkbookPrintPreview measureTextWidthPx={(text, font) => text.length * font.sizePt} session={session} onClose={() => {}} displayLanguage="en" />);
  fireEvent.change(view.getByTestId("print-scaling"), {target: {value: "percentage"}});
  const percentage = await view.findByRole("spinbutton", {name: "%"});
  await waitFor(() => expect(view.getByTestId("print-preview").getAttribute("aria-busy")).toBe("false"));
  const before = session.snapshot().workbook.document();
  fireEvent.change(percentage, {target: {value: "500"}});
  await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect((view.getByTestId("print-browser-button") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.change(percentage, {target: {value: "80"}});
  await waitFor(() => expect(view.queryByRole("alert")).toBeNull());
  expect(session.snapshot().workbook.sheet("sheet-1").printSettings?.scaling).toEqual({kind: "percentage", percentage: 80});
  view.unmount(); session.dispose();
});

it("renders each gridline segment and uses renderer text placement and font", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), sheetId = "sheet-1";
  expect((await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 1, col: 1, input: "abcdefghijkl"}, {row: 2, col: 0, input: "block"}, {row: 2, col: 1, input: "right blocked"},
  ]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId, writes: [
    {row: 1, col: 1, format: {align: "center", fontSize: 16, fontFamily: "Georgia", bold: true, italic: true, strikethrough: true}},
    {row: 2, col: 1, format: {align: "right", fontSize: 16}},
  ]})).status).toBe("committed");
  expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
    orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "custom", topMm: 10, leftMm: 5, bottomMm: 0, rightMm: 0},
    scaling: {kind: "actual"}, printGridlines: true, printHeadings: false,
    printArea: [{start: {row: 0, col: 0}, end: {row: 2, col: 3}}],
  }})).status).toBe("committed");
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
  const lines = view.getAllByTestId("print-gridline-vertical");
  expect(lines).toHaveLength(7);
  expect(lines.map(line => [line.getAttribute("data-segment-key"), mm(line.style.left), mm(line.style.top), mm(line.style.height)])).toEqual([
    ["v:0:0", "5mm", "10mm", "19.05mm"], ["v:1:0", "31.458333mm", "10mm", "6.35mm"],
    ["v:1:2", "31.458333mm", "22.7mm", "6.35mm"], ["v:2:0", "57.916667mm", "10mm", "6.35mm"], ["v:2:2", "57.916667mm", "22.7mm", "6.35mm"],
    ["v:3:0", "84.375mm", "10mm", "19.05mm"],
    ["v:4:0", "110.833333mm", "10mm", "19.05mm"],
  ]);
  expect(view.container.querySelector('[data-segment-key="v:1:1"]')).toBeNull();
  const horizontal = view.getAllByTestId("print-gridline-horizontal");
  expect(horizontal).toHaveLength(4);
  expect(horizontal.map(line => [line.getAttribute("data-segment-key"), mm(line.style.left), mm(line.style.top), mm(line.style.width)])).toEqual([
    ["h:0", "5mm", "10mm", "105.833333mm"], ["h:1", "5mm", "16.35mm", "105.833333mm"],
    ["h:2", "5mm", "22.7mm", "105.833333mm"], ["h:3", "5mm", "29.05mm", "105.833333mm"],
  ]);
  const centered = view.getByText("abcdefghijkl").parentElement!;
  expect(mm(centered.style.left)).toBe("26.458333mm");
  expect(mm(centered.style.width)).toBe("26.458333mm");
  expect(mm(centered.parentElement!.style.left)).toBe("5mm");
  expect(mm(centered.parentElement!.style.width)).toBe("105.833333mm");
  expect(centered.style.textAlign).toBe("center");
  expect(centered.style.fontFamily).toBe('"Georgia"');
  expect(centered.style.fontSize).toBe("12pt");
  expect(centered.style.fontWeight).toBe("bold");
  expect(centered.style.fontStyle).toBe("italic");
  expect(centered.style.textDecoration).toBe("line-through");
  expect(centered.style.paddingLeft).toBe("1.0583333333333333mm"); expect(centered.style.paddingRight).toBe("1.0583333333333333mm");
  const blocked = view.getByText("right blocked").parentElement!;
  expect(blocked.style.textAlign).toBe("right"); expect(blocked.style.justifyContent).toBe("flex-end");
  expect(mm(blocked.parentElement!.style.width)).toBe("26.458333mm");
  expect(blocked.style.fontFamily).toBe('ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif');
  expect(blocked.style.left).toBe("0mm"); expect(blocked.style.width).toBe("26.458333333333332mm");
  view.unmount(); session.dispose();
});

it("renders an icon-bearing cell's text inset and reduced text-box width", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), sheetId = "sheet-1";
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "90"}]})).status).toBe("committed");
  expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {type: "iconSet", iconSet: "3TrafficLights2", thresholds: [{type: "number", value: 33}, {type: "number", value: 67}], showValue: true}, format: {},
  }})).status).toBe("committed");
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
  expect(view.getAllByTestId("print-preview-page")).toHaveLength(1);
  expect(view.getAllByTestId("print-cell")).toHaveLength(1);
  expect(view.getAllByTestId("print-icon-set")).toHaveLength(1);
  const textBox = view.getByText("90").parentElement!;
  expect(textBox).toBe(view.getByTestId("print-cell-text"));
  expect(mm(textBox.parentElement!.style.left)).toBe("23.071667mm");
  expect(mm(textBox.parentElement!.style.width)).toBe("21.166667mm");
  expect(textBox.style.left).toBe("0mm");
  expect(mm(textBox.style.width)).toBe("21.166667mm");
  view.unmount(); session.dispose();
});

it("surfaces measurement failure and blocks browser printing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "text"}]})).status).toBe("committed");
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={() => {throw new Error("Print measurement unavailable");}} />);
  expect(view.getByRole("alert").textContent).toBe("Print measurement unavailable");
  expect(view.queryAllByTestId("print-preview-page")).toHaveLength(0);
  expect((view.getByTestId("print-browser-button") as HTMLButtonElement).disabled).toBe(true);
  view.unmount(); session.dispose();
});

it("round trips a numbered print family through CSS and passes the same family to measurement", async () => {
  const font = {family: "Wingdings 2", sizePt: 12, weight: "bold", style: "italic"} as const;
  const parsed = document.createElement("div").style;
  parsed.font = getPrintTextFontCss(font);
  expect(parsed.fontFamily).toBe('"Wingdings 2"');
  expect(parsed.fontSize).toBe("12pt");
  expect(parsed.fontWeight).toBe("bold");
  expect(parsed.fontStyle).toBe("italic");
  const session = createWorkbookSession({rows: 1, cols: 1}, () => {}), sheetId = "sheet-1";
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "symbols"}]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId, writes: [
    {row: 0, col: 0, format: {fontFamily: "Wingdings 2", fontSize: 16, bold: true, italic: true}},
  ]})).status).toBe("committed");
  const measured: {text: string; font: PrintTextFont}[] = [];
  const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => {
    measured.push({text, font}); return 40;
  }} />);
  expect(measured).toEqual([{text: "symbols", font: {family: "Wingdings 2", sizePt: 12, weight: "bold", style: "italic"}}]);
  expect(view.getAllByTestId("print-cell-text")).toHaveLength(1);
  const text = view.getByTestId("print-cell-text");
  expect(text.style.fontFamily).toBe('"Wingdings 2"');
  expect(text.style.fontSize).toBe("12pt");
  expect(text.style.fontWeight).toBe("bold");
  expect(text.style.fontStyle).toBe("italic");
  view.unmount(); session.dispose();
});

it("preserves print text line height when scaling an open preview", async () => {
  const session = createWorkbookSession({rows: 1, cols: 1}, () => {}), sheetId = "sheet-1";
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "scaled"}]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {fontSize: 13, fontFamily: "Georgia"}}]})).status).toBe("committed");
  expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
    orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
    scaling: {kind: "percentage", percentage: 100}, printGridlines: false, printHeadings: false,
  }})).status).toBe("committed");
  const view = render(<WorkbookPrintPreview session={session} displayLanguage="en" onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
  expect(view.getAllByTestId("print-cell-text")).toHaveLength(1);
  const text = view.getByTestId("print-cell-text");
  expect(text.style.fontSize).toBe("9.75pt");
  expect(text.style.font.replaceAll(" ", "")).toContain("/15pt");
  expect((text.firstElementChild as HTMLElement).style.lineHeight).toBe("");
  fireEvent.change(view.getByRole("spinbutton", {name: "%"}), {target: {value: "50"}});
  await waitFor(() => expect(text.style.fontSize).toBe("4.875pt"));
  expect(view.getAllByTestId("print-cell-text")).toHaveLength(1);
  expect(view.getByTestId("print-cell-text")).toBe(text);
  expect(text.style.lineHeight).toBe("7.5pt");
  expect(session.snapshot().workbook.sheet(sheetId).printSettings?.scaling).toEqual({kind: "percentage", percentage: 50});
  view.unmount(); session.dispose();
});
it("renders every axis fill after gridlines and before every cell", async () => {
  const seed = createWorkbookSession({rows: 10, cols: 6}, () => {}), sheetId = "sheet-1";
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00"}}];
  const loaded = loadWorkbookSession(doc, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "A"}, {row: 1, col: 2, input: "C"}]});
    await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
      orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
      scaling: {kind: "actual"}, printGridlines: true, printHeadings: false,
    }});
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
    const pages = view.getAllByTestId("print-preview-page"); expect(pages).toHaveLength(1);
    const lines = view.getAllByTestId("print-gridlines-container"); expect(lines).toHaveLength(1);
    const fills = view.getAllByTestId("print-fill-run"); expect(fills).toHaveLength(2);
    const cells = view.getAllByTestId("print-cell"); expect(cells).toHaveLength(2);
    for (const fill of fills) {
      expect(fill.style.backgroundColor).toBe("rgb(255, 255, 0)");
      expect(lines[0].compareDocumentPosition(fill) & Node.DOCUMENT_POSITION_FOLLOWING).toBe(4);
      for (const cell of cells) expect(fill.compareDocumentPosition(cell) & Node.DOCUMENT_POSITION_FOLLOWING).toBe(4);
    }
    view.unmount();
  } finally {session.dispose();}
});

it("passes nonsquare fill geometry to CSS on both column pages", async () => {
  const seed = createWorkbookSession({rows: 5, cols: 6}, () => {}), sheetId = "sheet-1";
  const doc = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [{start: 1, end: 4, format: {bgColor: "#ffff00"}}];
  doc.sheets[sheetId].columnWidths = {0: 96, 1: 96, 2: 96, 3: 96, 4: 96, 5: 96};
  doc.sheets[sheetId].rowHeights = {0: 24, 1: 48};
  const loaded = loadWorkbookSession(doc, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {
      orientation: "portrait", paperSize: {kind: "preset", id: "a4"},
      margins: {kind: "custom", topMm: 10, leftMm: 5, bottomMm: 10, rightMm: 5},
      scaling: {kind: "actual"}, printGridlines: true, printHeadings: false, manualColumnBreaks: [3],
      printArea: [{start: {row: 0, col: 0}, end: {row: 1, col: 5}}],
    }})).status).toBe("committed");
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
    const pages = view.getAllByTestId("print-preview-page"); expect(pages).toHaveLength(2);
    expect(view.queryAllByTestId("print-cell")).toHaveLength(0);
    expect(pages.map(page => Array.from(page.querySelectorAll<HTMLElement>('[data-testid="print-fill-run"]'))
      .map(fill => [mm(fill.style.left), mm(fill.style.top), mm(fill.style.width), mm(fill.style.height)])))
      .toEqual([[["30.4mm", "10mm", "50.8mm", "6.35mm"], ["30.4mm", "16.35mm", "50.8mm", "12.7mm"]],
        [["5mm", "10mm", "50.8mm", "6.35mm"], ["5mm", "16.35mm", "50.8mm", "12.7mm"]]]);
    view.unmount();
  } finally {session.dispose();}
});

it("renders measured repeat fill as fixed before/after spans and a clipped flexible leader", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1235"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {displayFormat: '"x"*.0', align: "center", wrapStyle: "wrap"}}]},
    ]})).status).toBe("committed");
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={text => text.length * 8} />);
    expect(view.getAllByTestId("print-cell-text")).toHaveLength(1);
    const text = view.getByTestId("print-cell-text"), spans = Array.from(text.querySelectorAll("span"));
    expect(spans.map(span => span.textContent)).toEqual(["x", ".......", "1235"]);
    expect(spans.map(span => span.style.flexShrink)).toEqual(["0", "1", "0"]);
    expect(spans[1].style.overflow).toBe("hidden"); expect(spans[1].style.whiteSpace).toBe("pre");
    expect(text.style.justifyContent).toBe("flex-start");
    expect(text.style.lineHeight).toBe("15pt");
    view.unmount();
  } finally {session.dispose();}
});

it.each([
  {percentage: 100, lineHeight: "15pt", rowHeight: "6.35mm"},
  {percentage: 50, lineHeight: "7.5pt", rowHeight: "3.175mm"},
])("centres a default-font single line in a 24px row at $percentage percent", async ({percentage, lineHeight, rowHeight}) => {
  const session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Centred"}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {
      orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
      scaling: {kind: "percentage", percentage}, printGridlines: true, printHeadings: false,
    }})).status).toBe("committed");
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
    const texts = view.getAllByTestId("print-cell-text"); expect(texts).toHaveLength(1);
    const text = texts[0], wrapper = text.firstElementChild as HTMLElement;
    expect(text.children).toHaveLength(1); expect(wrapper.children).toHaveLength(0);
    expect(text.textContent).toBe("Centred");
    expect(text.style.height).toBe(rowHeight); expect(text.style.lineHeight).toBe(lineHeight);
    expect(text.style.alignItems).toBe("center"); expect(wrapper.style.lineHeight).toBe("");
  } finally {session.dispose();}
});

it("renders 11px repeat-fill leader and value and merged plain text with 6.375pt line height at fifty percent", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  const sheetId = "sheet-1";
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1235"}, {row: 1, col: 0, input: "Merged"}]},
      {kind: "cells.format", sheetId, writes: [
        {row: 0, col: 0, format: {fontSize: 11, displayFormat: '"x"*.0'}},
        {row: 1, col: 0, format: {fontSize: 11}},
      ]},
      {kind: "cells.merge", sheetId, range: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"},
      {kind: "sheet.setPrintSettings", sheetId, settings: {
        orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
        scaling: {kind: "percentage", percentage: 50}, printGridlines: true, printHeadings: false,
      }},
    ]})).status).toBe("committed");
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={text => text.length * 8} />);
    const texts = view.getAllByTestId("print-cell-text"); expect(texts).toHaveLength(2);
    const fill = texts.find(text => text.textContent?.includes("1235"))!;
    const spans = Array.from(fill.children) as HTMLElement[]; expect(spans).toHaveLength(3);
    expect(spans.map(span => span.textContent)).toEqual(["x", ".", "1235"]);
    expect(fill.style.lineHeight).toBe("6.375pt");
    expect(spans.map(span => getComputedStyle(span).lineHeight)).toEqual(["6.375pt", "6.375pt", "6.375pt"]);
    const merged = texts.find(text => text.textContent === "Merged")!;
    expect(merged.closest('[data-testid="print-cell"]')).not.toBeNull();
    expect(merged.children).toHaveLength(1);
    expect(merged.style.fontSize).toBe("4.125pt"); expect(merged.style.lineHeight).toBe("6.375pt");
    expect((merged.firstElementChild as HTMLElement).style.lineHeight).toBe("");
  } finally {session.dispose();}
});

it.each(["wrap", "clip", "overflow"] as const)("uses breakable flex text only for %s cells", async wrapStyle => {
  const session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "UnbreakableLongWord"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {wrapStyle}}]})).status).toBe("committed");
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={text => text.length * 8} />);
    const texts = view.getAllByTestId("print-cell-text"); expect(texts).toHaveLength(1);
    expect(texts[0].children).toHaveLength(1); const wrapper = texts[0].firstElementChild as HTMLElement;
    expect(wrapper.textContent).toBe("UnbreakableLongWord");
    expect(wrapper.style.overflowWrap).toBe(wrapStyle === "wrap" ? "anywhere" : "normal");
    expect(wrapper.style.minWidth).toBe(wrapStyle === "wrap" ? "0px" : "");
    expect(wrapper.style.whiteSpace).toBe(wrapStyle === "wrap" ? "pre-wrap" : "pre");
  } finally {session.dispose();}
});
