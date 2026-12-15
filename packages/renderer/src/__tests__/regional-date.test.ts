import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";

it.each([["en-US", "1/2/2024"], ["fr-FR", "02/01/2024"]])("renders regional dates in print preview in %s", async (locale, text) => {
  const session = createWorkbookSession({rows: 5, cols: 5, settings: {locale}}, error => {throw error;});
  try {
    await session.pasteText("45293");
    await session.formatSelection({displayFormat: "m/d/yy"});
    const preview = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 4});
    expect(preview.pages).toHaveLength(1);
    expect(preview.pages[0].cells).toHaveLength(1);
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(preview.pages[0].texts[0].text).toBe(text);
  } finally {session.dispose();}
});
