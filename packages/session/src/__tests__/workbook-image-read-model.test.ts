import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookImageReadModel} from "../workbook-image";

const sheetId = "sheet-1";
const anchor = {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 300, height: 200};

async function withImageAndChart() {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  await session.pasteText("1\t2\n3\t4");
  expect(await session.execute({kind: "image.create", definition: {sheetId, name: "Logo", zIndex: 1, anchor,
    image: {contentType: "image/png", data: "AQ==", title: "T", description: "D"}}})).toMatchObject({status: "committed"});
  expect(await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 2,
    anchor: {...anchor, cell: {row: 8, col: 3}}, chart: {type: "column", dataOptions: {includeHiddenRows: false},
      source: {kind: "range", orientation: "columns", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}}}}))
    .toMatchObject({status: "committed"});
  return session;
}

it("describes only image objects and offers a delete command for the image id", async () => {
  const session = await withImageAndChart();
  const image = getWorkbookImageReadModel(session.snapshot(), "object-1");
  expect(image?.object.kind).toBe("image");
  expect(image?.deleteCommand).toEqual({kind: "image.delete", objectIds: ["object-1"]});
  expect(session.snapshot().workbook.object("object-2")?.kind).toBe("chart");
  expect(getWorkbookImageReadModel(session.snapshot(), "object-2")).toBeNull();
  expect(getWorkbookImageReadModel(session.snapshot(), "missing")).toBeNull();
  session.dispose();
});

it("withholds the delete command on a protected sheet unless object editing is permitted", async () => {
  const session = await withImageAndChart();
  expect(await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}))
    .toMatchObject({status: "committed"});
  const locked = getWorkbookImageReadModel(session.snapshot(), "object-1");
  expect(locked?.object.kind).toBe("image");
  expect(locked?.deleteCommand).toBeNull();
  expect(await session.execute({kind: "sheet.unprotect", sheetId})).toMatchObject({status: "committed"});
  expect(getWorkbookImageReadModel(session.snapshot(), "object-1")?.deleteCommand).toEqual({kind: "image.delete", objectIds: ["object-1"]});
  expect(await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: true}}}))
    .toMatchObject({status: "committed"});
  expect(getWorkbookImageReadModel(session.snapshot(), "object-1")?.deleteCommand).toEqual({kind: "image.delete", objectIds: ["object-1"]});
  session.dispose();
});

it("offers a delete command that the session accepts exactly when the read model does", async () => {
  const session = await withImageAndChart();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  expect(await session.execute({kind: "image.delete", objectIds: ["object-1"]})).toMatchObject({status: "rejected"});
  await session.execute({kind: "sheet.unprotect", sheetId});
  const command = getWorkbookImageReadModel(session.snapshot(), "object-1")?.deleteCommand;
  if (!command) throw new Error("Expected delete command");
  expect(await session.execute(command)).toMatchObject({status: "committed"});
  expect(getWorkbookImageReadModel(session.snapshot(), "object-1")).toBeNull();
  session.dispose();
});
