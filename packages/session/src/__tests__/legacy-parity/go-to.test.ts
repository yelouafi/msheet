import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../../workbook-session";

it("resolves Go To references across cells, ranges, sheets, and whole axes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const sheetId = session.snapshot().activeSheetId;
  try {
    expect((await session.createSheet("Sheet2")).status).toBe("committed");
    const otherSheetId = session.snapshot().activeSheetId;
    expect((await session.execute({kind: "sheet.rename", sheetId: otherSheetId, name: "Sales Q1"})).status).toBe("committed");
    await withReload(session, subject => {
      for (const [input, targetSheetId, start, end, label] of [
        ["A1", sheetId, {row: 0, col: 0}, {row: 0, col: 0}, "A1"],
        ["$B$2:$C$3", sheetId, {row: 1, col: 1}, {row: 2, col: 2}, "B2:C3"],
        ["'Sales Q1'!B4", otherSheetId, {row: 3, col: 1}, {row: 3, col: 1}, "'Sales Q1'!B4"],
        ["A:C", sheetId, {row: 0, col: 0}, {row: 19, col: 2}, "A:C"],
        ["2:4", sheetId, {row: 1, col: 0}, {row: 3, col: 9}, "2:4"],
      ] as const) {
        subject.activateSheet(sheetId);
        const document = subject.snapshot().workbook.document();
        const intent = input === "A:C" ? {whole: "columns" as const} : input === "2:4" ? {whole: "rows" as const} : {};
        expect(subject.goTo(input)).toEqual({ok: true, sheetId: targetSheetId, range: {start, end, ...intent}, ...intent});
        expect(subject.snapshot().recentGoToTargets[0]).toBe(label);
        expect(subject.snapshot().activeSheetId).toBe(targetSheetId);
        expect(subject.snapshot().selection.ranges).toEqual([{start, end, ...intent}]);
        expect(subject.snapshot().workbook.document()).toEqual(document);
      }
    });
  } finally {session.dispose();}
});

it("resolves Go To named ranges and reports invalid targets", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const sheetId = session.snapshot().activeSheetId;
  try {
    expect((await session.execute({kind: "name.setRange", name: "Sales", sheetId, start: {row: 2, col: 1}, end: {row: 3, col: 2}})).status).toBe("committed");
    expect((await session.createSheet("Sheet2")).status).toBe("committed");
    const otherSheetId = session.snapshot().activeSheetId;
    expect((await session.execute({kind: "name.setRange", name: "Sales", sheetId: otherSheetId, start: {row: 5, col: 4}, scope: {kind: "worksheet", sheetId: otherSheetId}})).status).toBe("committed");
    await withReload(session, subject => {
      for (const [host, start, end] of [
        [sheetId, {row: 2, col: 1}, {row: 3, col: 2}],
        [otherSheetId, {row: 5, col: 4}, {row: 5, col: 4}],
      ] as const) {
        subject.activateSheet(host);
        expect(subject.goTo("sales")).toEqual({ok: true, sheetId: host, range: {start, end}});
        expect(subject.snapshot().recentGoToTargets[0]).toBe("Sales");
        expect(subject.snapshot().selection.ranges).toEqual([{start, end}]);
      }
      subject.activateSheet(sheetId);
      for (const [input, code] of [["", "empty"], ["MissingName", "unknownName"], ["Missing!A1", "unknownSheet"], ["A999", "invalidReference"]] as const) {
        const before = subject.snapshot();
        expect(subject.goTo(input)).toEqual({ok: false, code});
        expect(subject.snapshot()).toBe(before);
      }
    });
  } finally {session.dispose();}
});

async function withReload(session: WorkbookSession, check: (subject: WorkbookSession) => void) {
  check(session);
  const document = session.snapshot().workbook.document();
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  try {
    expect(loaded.session.snapshot().workbook.document()).toEqual(document);
    check(loaded.session);
  } finally {loaded.session.dispose();}
}
