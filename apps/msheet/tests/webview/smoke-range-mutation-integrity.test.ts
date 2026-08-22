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

const insertedRichCopy = (input: string, value: number, commentId: string) => ({
  ...richSource,
  input,
  value,
  commentThread: {
    ...thread,
    comments: [{ ...thread.comments[0]!, id: commentId }],
  },
});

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

const captureInsertedCutCells = `(async () => {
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
    target: project(1, 2),
    shifted: project(2, 2),
    tail: project(3, 2),
  });
})()`;

const insertCutInitial = JSON.stringify({
  source: richSource,
  target: {
    input: "lane",
    value: "lane",
    format: null,
    hyperlink: null,
    note: null,
    commentThread: null,
  },
  shifted: {
    input: "tail",
    value: "tail",
    format: null,
    hyperlink: null,
    note: null,
    commentThread: null,
  },
  tail: null,
});

const insertCutMoved = JSON.stringify({
  source: null,
  target: richSource,
  shifted: {
    input: "lane",
    value: "lane",
    format: null,
    hyperlink: null,
    note: null,
    commentThread: null,
  },
  tail: {
    input: "tail",
    value: "tail",
    format: null,
    hyperlink: null,
    note: null,
    commentThread: null,
  },
});

const captureInsertedCopyCells = `(async () => {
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
  const state = session.getState();
  return JSON.stringify({
    source: project(0, 0),
    firstTarget: project(1, 2),
    firstShifted: project(2, 2),
    firstTail: project(3, 2),
    secondTarget: project(1, 4),
    secondShifted: project(2, 4),
    secondTail: project(3, 4),
    clipboard: session.clipboard.getOverlayModel(),
    undoLength: state.undoStack.length,
    redoLength: state.redoStack.length,
  });
})()`;

const plainCell = (input: string) => ({
  input,
  value: input,
  format: null,
  hyperlink: null,
  note: null,
  commentThread: null,
});

const insertCopyInitial = JSON.stringify({
  source: richSource,
  firstTarget: plainCell("first lane"),
  firstShifted: plainCell("first tail"),
  firstTail: null,
  secondTarget: plainCell("second lane"),
  secondShifted: plainCell("second tail"),
  secondTail: null,
  clipboard: { hasClipboard: false, mode: null, visible: false },
  undoLength: 0,
  redoLength: 0,
});

const firstInsertCopyState = {
  source: richSource,
  firstTarget: insertedRichCopy(
    "=D2+1",
    10,
    "00000000-0000-4000-8000-000000000001",
  ),
  firstShifted: plainCell("first lane"),
  firstTail: plainCell("first tail"),
  secondTarget: plainCell("second lane"),
  secondShifted: plainCell("second tail"),
  secondTail: null,
  clipboard: { hasClipboard: true, mode: "copy", visible: false },
  undoLength: 1,
  redoLength: 0,
};

const firstInsertCopy = JSON.stringify(firstInsertCopyState);
const firstInsertCopyAfterUndo = JSON.stringify({
  ...firstInsertCopyState,
  redoLength: 1,
});

const secondInsertCopy = JSON.stringify({
  source: richSource,
  firstTarget: firstInsertCopyState.firstTarget,
  firstShifted: plainCell("first lane"),
  firstTail: plainCell("first tail"),
  secondTarget: insertedRichCopy(
    "=F2+1",
    15,
    "00000000-0000-4000-8000-000000000002",
  ),
  secondShifted: plainCell("second lane"),
  secondTail: plainCell("second tail"),
  clipboard: { hasClipboard: true, mode: "copy", visible: false },
  undoLength: 2,
  redoLength: 0,
});

const captureRejectedInsertCopy = `(async () => {
  const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
  const { engine, session } = getSpreadsheetRuntime();
  const state = session.getState();
  const sheetId = state.activeSheetId;
  return JSON.stringify({
    source: engine.getCellData(sheetId, 0, 0)?.input ?? null,
    target: engine.getCellData(sheetId, 1, 2)?.input ?? null,
    merge: engine.getMergeInfo(sheetId, { row: 1, col: 2 })?.region ?? null,
    clipboard: session.clipboard.getOverlayModel(),
    undoLength: state.undoStack.length,
    redoLength: state.redoStack.length,
  });
})()`;

const rejectedInsertCopy = JSON.stringify({
  source: "copy source",
  target: "protected lane",
  merge: {
    start: { row: 1, col: 2 },
    end: { row: 1, col: 3 },
  },
  clipboard: { hasClipboard: true, mode: "copy", visible: true },
  undoLength: 0,
  redoLength: 0,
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

test("inserts a context-menu cut cell while shifting the target lane down", async () => {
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
        input: 'lane',
      }, {
        kind: 'input',
        sheetId,
        row: 2,
        col: 2,
        input: 'tail',
      }]);
      if (!result.ok) throw new Error('Expected insert-cut setup to succeed');
    })()`);
    await waitForExpression(view, captureInsertedCutCells, insertCutInitial);

    await clickContextMenuCommand(view, "A1", 0, 0, "cut");
    await waitForClipboardMode(view, "cut");
    await selectCellFromNameBox(view, "C2");
    await rightClickCell(view, 1, 2);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="grid-context-menu-insert-clipboard-cells"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-insert-clipboard-cells"]');
    await waitForExpression(view, captureInsertedCutCells, insertCutMoved);

    await clickToolbarCommand(view, "undo");
    await waitForExpression(view, captureInsertedCutCells, insertCutInitial);

    await clickToolbarCommand(view, "redo");
    await waitForExpression(view, captureInsertedCutCells, insertCutMoved);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-insert-cut-cells-failure");
    throw new Error(
      `Bun WebView insert-cut-cells test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("reuses context-menu Insert Copied Cells and preserves its undo/redo history", async () => {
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
        kind: 'input', sheetId, row: 0, col: 1, input: '4',
      }, {
        kind: 'input', sheetId, row: 1, col: 2, input: 'first lane',
      }, {
        kind: 'input', sheetId, row: 2, col: 2, input: 'first tail',
      }, {
        kind: 'input', sheetId, row: 1, col: 3, input: '9',
      }, {
        kind: 'input', sheetId, row: 1, col: 4, input: 'second lane',
      }, {
        kind: 'input', sheetId, row: 2, col: 4, input: 'second tail',
      }, {
        kind: 'input', sheetId, row: 1, col: 5, input: '14',
      }]);
      if (!result.ok) throw new Error('Expected insert-copy setup to succeed');
    })()`);
    await waitForExpression(view, captureInsertedCopyCells, insertCopyInitial);

    await clickContextMenuCommand(view, "A1", 0, 0, "copy");
    await waitForClipboardMode(view, "copy");
    await selectCellFromNameBox(view, "C2");
    await rightClickCell(view, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector(
          '[data-testid="grid-context-menu-insert-clipboard-cells"]',
        );
        return String(
          button instanceof HTMLButtonElement
          && !button.disabled
          && button.textContent?.toLowerCase().includes('insert copied cells'),
        );
      })()`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-insert-clipboard-cells"]');
    await waitForExpression(view, captureInsertedCopyCells, firstInsertCopy);

    await selectCellFromNameBox(view, "E2");
    await rightClickCell(view, 1, 4);
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector(
          '[data-testid="grid-context-menu-insert-clipboard-cells"]',
        );
        return String(
          button instanceof HTMLButtonElement
          && !button.disabled
          && button.textContent?.toLowerCase().includes('insert copied cells'),
        );
      })()`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-insert-clipboard-cells"]');
    await waitForExpression(view, captureInsertedCopyCells, secondInsertCopy);

    await clickToolbarCommand(view, "undo");
    await waitForExpression(view, captureInsertedCopyCells, firstInsertCopyAfterUndo);

    await clickToolbarCommand(view, "redo");
    await waitForExpression(view, captureInsertedCopyCells, secondInsertCopy);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-insert-copy-cells-failure");
    throw new Error(
      `Bun WebView Insert Copied Cells test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("retains the copy overlay when context-menu Insert Copied Cells is rejected", async () => {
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
      engine.setCellInput(sheetId, 0, 0, 'copy source');
      engine.setCellInput(sheetId, 1, 2, 'protected lane');
      const merge = engine.mergeRange(sheetId, {
        topLeft: { row: 1, col: 2 },
        bottomRight: { row: 1, col: 3 },
      });
      if (!merge.ok || !merge.changed) {
        throw new Error('Expected rejected insert-copy merge setup to succeed');
      }
    })()`);

    await clickContextMenuCommand(view, "A1", 0, 0, "copy");
    await waitForClipboardMode(view, "copy");
    await selectCellFromNameBox(view, "C2");
    await view.evaluate(`(async () => {
      const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
      const { session } = getSpreadsheetRuntime();
      session.getState().clipboardOverlayVisible = true;
    })()`);
    await waitForExpression(view, captureRejectedInsertCopy, rejectedInsertCopy);
    await rightClickCell(view, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector(
          '[data-testid="grid-context-menu-insert-clipboard-cells"]',
        );
        return String(
          button instanceof HTMLButtonElement
          && !button.disabled
          && button.textContent?.toLowerCase().includes('insert copied cells'),
        );
      })()`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-insert-clipboard-cells"]');
    await waitForExpression(view, captureRejectedInsertCopy, rejectedInsertCopy);
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-rejected-insert-copy-cells-failure",
    );
    throw new Error(
      `Bun WebView rejected Insert Copied Cells test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("disables context-menu Insert Cut Cells when the cut source is stale", async () => {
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
      engine.setCellInput(sheetId, 0, 0, 'old source');
      engine.setCellInput(sheetId, 1, 2, 'target lane');
    })()`);

    await clickContextMenuCommand(view, "A1", 0, 0, "cut");
    await waitForClipboardMode(view, "cut");
    await view.evaluate(`(async () => {
      const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, 'newer source');
    })()`);

    await selectCellFromNameBox(view, "C2");
    await rightClickCell(view, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector(
          '[data-testid="grid-context-menu-insert-clipboard-cells"]',
        );
        return String(button instanceof HTMLButtonElement && button.disabled);
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = getSpreadsheetRuntime();
        const state = session.getState();
        const sheetId = state.activeSheetId;
        return JSON.stringify({
          source: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          target: engine.getCellData(sheetId, 1, 2)?.input ?? null,
          clipboardMode: state.clipboardMode,
          historyLength: state.undoStack.length,
        });
      })()`,
      JSON.stringify({
        source: "newer source",
        target: "target lane",
        clipboardMode: "cut",
        historyLength: 0,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-stale-insert-cut-cells-failure");
    throw new Error(
      `Bun WebView stale Insert Cut Cells test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);
