import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  rightClickCell,
  selectCellFromNameBox,
  waitForClipboardMode,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";
import { clickToolbarCommand } from "./smoke-test-helpers";

const captureRichCells = `(async () => {
  const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
  const { engine, session } = getSpreadsheetRuntime();
  const sheetId = session.getState().activeSheetId;
  const project = (row, col) => {
    const cell = engine.getCellData(sheetId, row, col);
    if (!cell) return null;
    const value = cell.value;
    return {
      input: cell.input,
      value: value?.kind === 'number' ? value.value : value,
      format: cell.format
        ? { bgColor: cell.format.bgColor, bold: cell.format.bold }
        : null,
      hyperlink: cell.hyperlink ?? null,
      note: cell.note ?? null,
      commentThread: cell.commentThread ?? null,
    };
  };
  return JSON.stringify({
    source: project(0, 0),
    copied: project(1, 2),
    moved: project(2, 4),
  });
})()`;

const thread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z",
    text: "Preserve the cell bundle",
  }],
};

const richSource = {
  input: "=B1+1",
  value: 5,
  format: { bgColor: "#fef3c7", bold: true },
  hyperlink: {
    kind: "external",
    target: "https://example.test/range-mutation",
    tooltip: "Range mutation",
  },
  note: { author: "Ada", text: "Keep this note" },
  commentThread: thread,
};

const richCopy = {
  ...richSource,
  input: "=D2+1",
  value: 10,
};

const initial = JSON.stringify({
  source: richSource,
  copied: {
    input: "old target",
    value: "old target",
    format: null,
    hyperlink: null,
    note: { author: "Lin", text: "Replace this note" },
    commentThread: null,
  },
  moved: null,
});

const copied = JSON.stringify({
  source: richSource,
  copied: richCopy,
  moved: null,
});

const moved = JSON.stringify({
  source: richSource,
  copied: null,
  moved: richCopy,
});

async function clickContextMenuCommand(
  view: Bun.WebView,
  cell: string,
  row: number,
  col: number,
  command: "copy" | "cut" | "paste",
): Promise<void> {
  await selectCellFromNameBox(view, cell);
  await rightClickCell(view, row, col);
  await waitForExpression(
    view,
    `String(document.querySelector('[data-testid="grid-context-menu-${command}"]') instanceof HTMLButtonElement)`,
    "true",
  );
  await view.click(`[data-testid="grid-context-menu-${command}"]`);
}

test("preserves the rich cell bundle through context-menu copy, cut, and history", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    await view.evaluate(`(async () => {
      const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 1, '4');
      engine.setCellInput(sheetId, 1, 3, '9');
      const result = engine.writeCells([{
        kind: 'input',
        sheetId,
        row: 0,
        col: 0,
        input: '=B1+1',
        format: { bgColor: '#fef3c7', bold: true },
        hyperlink: {
          kind: 'external',
          target: 'https://example.test/range-mutation',
          tooltip: 'Range mutation',
        },
        note: { author: 'Ada', text: 'Keep this note' },
        commentThread: ${JSON.stringify(thread)},
      }, {
        kind: 'input',
        sheetId,
        row: 1,
        col: 2,
        input: 'old target',
        note: { author: 'Lin', text: 'Replace this note' },
      }]);
      if (!result.ok) throw new Error('Expected rich source setup to succeed');
    })()`);
    await waitForExpression(view, captureRichCells, initial);

    await clickContextMenuCommand(view, "A1", 0, 0, "copy");
    await waitForClipboardMode(view, "copy");
    await clickContextMenuCommand(view, "C2", 1, 2, "paste");
    await waitForExpression(view, captureRichCells, copied);

    await clickContextMenuCommand(view, "C2", 1, 2, "cut");
    await waitForClipboardMode(view, "cut");
    await clickContextMenuCommand(view, "E3", 2, 4, "paste");
    await waitForExpression(view, captureRichCells, moved);

    await clickToolbarCommand(view, "undo");
    await waitForExpression(view, captureRichCells, copied);

    await clickToolbarCommand(view, "redo");
    await waitForExpression(view, captureRichCells, moved);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-range-mutation-integrity-failure");
    throw new Error(
      `Bun WebView range-mutation integrity test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);
