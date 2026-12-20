// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookBrowserRowHeightResolver} from "../workbook-row-height-measurement";

afterEach(() => {vi.restoreAllMocks();});
it("mechanically renders measurement segments and styles, then removes the element; plain text has no spans", async () => {
  const seed = createWorkbookSession({rows: 4, cols: 4}, () => {});
  await seed.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "ab"}]});
  await seed.formatSelection({wrapStyle: "wrap"});
  const documentModel = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  documentModel.sheets["sheet-1"].cells[0].data.content.runs = [{text: "a", font: {fontSize: 18, fontFamily: "Georgia", bold: true, italic: true}}, {text: "b", font: {vertAlign: "superscript"}}];
  const loaded = loadWorkbookSession(documentModel, {resultAgreement: "strict"}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session, observed: {text: string | null; lineHeight: string; segments: unknown[]}[] = [];
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
    if (this.dataset.autofitMeasure) {
      const content = this.firstElementChild as HTMLElement;
      observed.push({text: content.textContent, lineHeight: content.style.lineHeight, segments: [...content.children].map(node => {
        const span = node as HTMLElement;
        return {tag: span.tagName, text: span.textContent, family: span.style.fontFamily, size: span.style.fontSize, weight: span.style.fontWeight, style: span.style.fontStyle, lineHeight: span.style.lineHeight, verticalAlign: span.style.verticalAlign};
      })});
    }
    return {x: 0, y: 0, width: 100, height: 64, top: 0, left: 0, bottom: 64, right: 100, toJSON: () => ({})};
  });
  try {
    session.attachRowHeightResolver(createWorkbookBrowserRowHeightResolver(document));
    await session.refreshRowHeights().result;
    expect(observed).toEqual([{text: "ab", lineHeight: "0", segments: [
      {tag: "SPAN", text: "a", family: "Georgia", size: "18px", weight: "700", style: "italic", lineHeight: "28px", verticalAlign: "top"},
      {tag: "SPAN", text: "b", family: 'ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif', size: "8.666666666666666px", weight: "400", style: "normal", lineHeight: "20px", verticalAlign: "top"},
    ]}]);
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 64});
    expect(document.querySelector('[data-autofit-measure="true"]')).toBeNull();
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "plain"}]});
    expect(observed).toHaveLength(2); expect(observed[1]).toEqual({text: "plain", lineHeight: "28px", segments: []});
    expect(document.querySelector('[data-autofit-measure="true"]')).toBeNull();
  } finally {session.dispose();}
});
