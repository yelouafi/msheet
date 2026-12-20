// @vitest-environment jsdom
import {cleanup, render} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {WorkbookPrintPreview} from "../WorkbookPrintPreview";
import {PrintPreviewView} from "../PrintPreviewView";
import {getWorkbookPrintReadModel, getWorkbookPrintControlsReadModel} from "../spreadsheet-ui-session";
import {createSpreadsheetPrintPreviewViewModel} from "@msheet/renderer";

afterEach(cleanup);
it("renders rich print spans mechanically and cancels hyperlink container decoration while preserving plain and wrap lanes", async () => {
  const sheetId = "sheet-1", seed = createWorkbookSession({rows: 4, cols: 2}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "BoldRed23"}, {row: 1, col: 0, input: "Link"}, {row: 2, col: 0, input: "Plain"},
  ]})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells[0].data.format = {fontFamily: "Arial", fontSize: 16, textColor: "#111827", wrapStyle: "wrap"};
  document.sheets[sheetId].cells[2].data.format = {fontFamily: "Arial", fontSize: 16, underline: true};
  document.sheets[sheetId].cells[0].data.content.runs = [
    {text: "Bold", font: {bold: true}},
    {text: "Red", font: {fontFamily: "Georgia", fontSize: 20, textColor: "#ff0000", italic: true, strikethrough: true}},
    {text: "2", font: {fontSize: 12, vertAlign: "superscript"}},
    {text: "3", font: {fontSize: 12, vertAlign: "subscript"}},
  ];
  document.sheets[sheetId].cells[1].data.content.runs = [{text: "Link", font: {underline: false}}];
  const loaded = loadWorkbookSession(document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 0, hyperlink: {kind: "external", target: "https://example.com"}}]})).status).toBe("committed");
    const view = render(<WorkbookPrintPreview session={session} onClose={() => {}} measureTextWidthPx={(text, font) => text.length * font.sizePt} />);
    const texts = view.getAllByTestId("print-cell-text"); expect(texts).toHaveLength(3);
    const rich = texts[0], wrapper = rich.firstElementChild as HTMLElement;
    const spans = Array.from(wrapper.children) as HTMLElement[]; expect(spans).toHaveLength(4);
    expect(spans.map(span => (span.firstElementChild as HTMLElement | null) ?? span).map(span => ({text: span.textContent, family: span.style.fontFamily, size: span.style.fontSize,
      weight: span.style.fontWeight, fontStyle: span.style.fontStyle, color: span.style.color,
      decoration: span.style.textDecoration, shift: span.style.verticalAlign, position: span.style.position, top: span.style.top, lineHeight: span.style.lineHeight}))).toEqual([
      {text: "Bold", family: '"Arial"', size: "12pt", weight: "bold", fontStyle: "normal", color: "rgb(17, 24, 39)", decoration: "none", shift: "baseline", position: "relative", top: "0pt", lineHeight: "18.75pt"},
      {text: "Red", family: '"Georgia"', size: "15pt", weight: "normal", fontStyle: "italic", color: "rgb(255, 0, 0)", decoration: "line-through", shift: "baseline", position: "relative", top: "0pt", lineHeight: "23.25pt"},
      {text: "2", family: '"Arial"', size: "6pt", weight: "normal", fontStyle: "normal", color: "rgb(17, 24, 39)", decoration: "none", shift: "baseline", position: "relative", top: "-3pt", lineHeight: "0pt"},
      {text: "3", family: '"Arial"', size: "6pt", weight: "normal", fontStyle: "normal", color: "rgb(17, 24, 39)", decoration: "none", shift: "baseline", position: "relative", top: "1.5pt", lineHeight: "0pt"},
    ]);
    expect(spans.map(span => span.children.length)).toEqual([0, 0, 1, 1]);
    expect(spans.slice(2).map(span => ({size: span.style.fontSize, lineHeight: span.style.lineHeight,
      family: span.style.fontFamily, weight: span.style.fontWeight, fontStyle: span.style.fontStyle,
      position: span.style.position, top: span.style.top, shift: span.style.verticalAlign,
      color: span.style.color, decoration: span.style.textDecoration}))).toEqual([
      {size: "9pt", lineHeight: "13.5pt", family: '"Arial"', weight: "normal", fontStyle: "normal",
        position: "", top: "", shift: "baseline", color: "", decoration: ""},
      {size: "9pt", lineHeight: "13.5pt", family: '"Arial"', weight: "normal", fontStyle: "normal",
        position: "", top: "", shift: "baseline", color: "", decoration: ""},
    ]);
    expect(spans.map(span => getComputedStyle(span).display || "inline")).toEqual(["inline", "inline", "inline", "inline"]);
    expect(rich.style.textDecoration).toBe("none");
    expect(wrapper.style.lineHeight).toBe("0");
    expect((texts[2].firstElementChild as HTMLElement).style.lineHeight).toBe("");
    expect(wrapper.style.whiteSpace).toBe("pre-wrap"); expect(wrapper.style.overflowWrap).toBe("anywhere");
    expect(wrapper.style.minWidth).toBe("0px"); expect(wrapper.style.width).toBe("100%");
    const linkSpans = texts[1].querySelectorAll("span > span"); expect(linkSpans).toHaveLength(1);
    expect(texts[1].style.textDecoration).toBe("none");
    expect((linkSpans[0] as HTMLElement).style.textDecoration).toBe("none");
    expect((texts[1].firstElementChild as HTMLElement).style.whiteSpace).toBe("pre");
    expect(texts[2].children).toHaveLength(1); expect(texts[2].firstElementChild?.children).toHaveLength(0);
    expect(texts[2].textContent).toBe("Plain"); expect(texts[2].style.textDecoration).toBe("underline");
    expect(texts[2].style.fontSize).toBe("12pt");
  } finally {session.dispose();}
});


it("keeps identical plain and fontless rich print line boxes", async () => {
  const sheetId = "sheet-1", seed = createWorkbookSession({rows: 3, cols: 1}, error => {throw error;});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Same\nlines"}, {row: 1, col: 0, input: "Same\nlines"},
  ]})).status).toBe("committed");
  expect((await seed.execute({kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 0,
    format: {fontFamily: "Arial", fontSize: 16, wrapStyle: "wrap" as const}}))})).status).toBe("committed");
  const session = seed;
  try {
    const snapshot = session.snapshot(), published = getWorkbookPrintReadModel(snapshot);
    // Native loading canonicalises an entirely fontless run to plain text. Supply
    // the equivalent read fixture here to exercise PrintText's rich rendering lane.
    const readModel = {...published, sheets: published.sheets.map(sheet => ({...sheet,
      cells: sheet.cells.map(cell => cell.row === 1 ? {...cell, runs: [{text: "Same\nlines"}]} : cell),
    }))};
    const viewModel = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    const view = render(<PrintPreviewView readModel={readModel} viewModel={viewModel}
      activeSettings={getWorkbookPrintControlsReadModel(snapshot).activeSettings} onClose={() => {}}
      actions={{setScope() {}, updateActiveSheetSettings() {}, dispatchPrintCommand() {}}} />);
    const texts = view.getAllByTestId("print-cell-text"); expect(texts).toHaveLength(2);
    expect(texts.map(text => [text.textContent, text.style.fontSize, text.style.lineHeight, text.style.height])).toEqual([
      ["Same\nlines", "12pt", "18.75pt", "6.35mm"], ["Same\nlines", "12pt", "18.75pt", "6.35mm"],
    ]);
    expect((texts[0].firstElementChild as HTMLElement).style.lineHeight).toBe("");
    expect((texts[1].firstElementChild as HTMLElement).style.lineHeight).toBe("0");
    const spans = texts[1].querySelectorAll("span > span"); expect(spans).toHaveLength(1);
    expect((spans[0] as HTMLElement).style.fontSize).toBe("12pt");
    expect((spans[0] as HTMLElement).style.lineHeight).toBe("18.75pt");
  } finally {session.dispose();}
});


it.each([
  {percentage: 100, nominal: "13.5pt", glyph: "9pt", lineHeight: "21pt", superTop: "-4.5pt", subTop: "2.25pt"},
  {percentage: 50, nominal: "6.75pt", glyph: "4.5pt", lineHeight: "10.5pt", superTop: "-2.25pt", subTop: "1.125pt"},
])("keeps equal-nominal script line boxes unshifted and decorates only glyphs at $percentage percent", async ({percentage, nominal, glyph, lineHeight, superTop, subTop}) => {
  const sheetId = "sheet-1", session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "x23"}]})).status).toBe("committed");
    const snapshot = session.snapshot(), published = getWorkbookPrintReadModel(snapshot);
    const readModel = {...published, sheets: published.sheets.map(sheet => ({...sheet,
      settings: {...sheet.settings, scaling: {kind: "percentage" as const, percentage}},
      cells: sheet.cells.map(cell => ({...cell, format: {fontFamily: "Arial", fontSize: 18, bold: true, italic: true}, runs: [
        {text: "x"},
        {text: "2", font: {vertAlign: "superscript" as const, textColor: "#ff0000", underline: true}},
        {text: "3", font: {vertAlign: "subscript" as const, textColor: "#0000ff", strikethrough: true}},
      ]})),
    }))};
    const viewModel = createSpreadsheetPrintPreviewViewModel(readModel, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    const view = render(<PrintPreviewView readModel={readModel} viewModel={viewModel}
      activeSettings={getWorkbookPrintControlsReadModel(snapshot).activeSettings} onClose={() => {}}
      actions={{setScope() {}, updateActiveSheetSettings() {}, dispatchPrintCommand() {}}} />);
    const texts = view.getAllByTestId("print-cell-text"); expect(texts).toHaveLength(1);
    const segments = Array.from(texts[0].firstElementChild!.children) as HTMLElement[];
    expect(segments).toHaveLength(3);
    expect(segments.map(span => [span.textContent, span.style.fontFamily, span.style.fontSize, span.style.fontWeight,
      span.style.fontStyle, span.style.lineHeight, span.style.position, span.style.top, span.children.length])).toEqual([
      ["x", '"Arial"', nominal, "bold", "italic", lineHeight, "relative", "0pt", 0],
      ["2", '"Arial"', nominal, "bold", "italic", lineHeight, "", "", 1],
      ["3", '"Arial"', nominal, "bold", "italic", lineHeight, "", "", 1],
    ]);
    expect(segments.slice(1).map(span => [span.style.color, span.style.textDecoration, span.style.verticalAlign])).toEqual([
      ["", "", "baseline"], ["", "", "baseline"],
    ]);
    const glyphs = segments.slice(1).map(span => span.firstElementChild as HTMLElement);
    expect(glyphs.map(span => [span.style.fontFamily, span.style.fontSize, span.style.fontWeight, span.style.fontStyle,
      span.style.lineHeight, span.style.position, span.style.top, span.style.color, span.style.textDecoration, span.children.length])).toEqual([
      ['"Arial"', glyph, "bold", "italic", "0pt", "relative", superTop, "rgb(255, 0, 0)", "underline", 0],
      ['"Arial"', glyph, "bold", "italic", "0pt", "relative", subTop, "rgb(0, 0, 255)", "line-through", 0],
    ]);
  } finally {session.dispose();}
});
