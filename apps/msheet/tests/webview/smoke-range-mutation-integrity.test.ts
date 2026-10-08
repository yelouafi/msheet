import {exerciseRichCopyMove, exerciseRichInsertCut, exerciseRichInsertCopy, exerciseRejectedRichCopy, exerciseRichDelete, exerciseGuardedRichDelete, exerciseStaleRichCut} from "./workbook-rich-clipboard-behavior";
import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";

for (const [name, exercise] of [
  ["deletes rich cells up and left from the context menu with undo/redo isolation", exerciseRichDelete],
  ["keeps a guarded Delete Cells context menu and all runtime state intact", exerciseGuardedRichDelete],
  ["disables context-menu Insert Cut Cells when the cut source is stale", exerciseStaleRichCut],
  ["retains the copy overlay when context-menu Insert Copied Cells is rejected", exerciseRejectedRichCopy],
  ["reuses context-menu Insert Copied Cells and preserves its undo/redo history", exerciseRichInsertCopy],
  ["preserves the rich cell bundle through context-menu copy, cut, and history", exerciseRichCopyMove],
  ["inserts a context-menu cut cell while shifting the target lane down", exerciseRichInsertCut],
] as const) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, "workbook-rich-clipboard-failure"); throw error;}
}, 30_000);
