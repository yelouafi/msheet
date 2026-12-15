import {gzipNativeTestFile} from "../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookFileOpen} from "../workbook-file-open";

it.each([0, 1])("keeps the active workbook intact when opening unsupported native v%s", async version => {
  const session = createWorkbookSession({}, error => {throw error;});
  const replaceDocument = vi.fn(() => session);
  const files = createWorkbookFileOpen({session, replaceDocument}, {});
  try {
    expect(await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Keep me"}]}))
      .toMatchObject({status: "committed"});
    const before = session.snapshot();
    const bytes = await gzipNativeTestFile(JSON.stringify({format: "msheet", version,
      [version === 0 ? "workbook" : "document"]: {}}));
    await expect(files.open({name: "old.msheet", size: bytes.byteLength, arrayBuffer: async () => bytes.buffer}))
      .rejects.toMatchObject({code: "unsupported-version"});
    expect(replaceDocument).not.toHaveBeenCalled();
    expect(session.snapshot()).toBe(before);
    expect(files.diagnostics).toEqual([]);
  } finally {files.dispose(); session.dispose();}
});
