import { describe, expect, it, vi } from "vitest";
import type { CellCommentThread } from "@msheet/core/types";
import {
  captureWorkbookCellTransferPayload,
  createPivotRangeSource,
  createWorkbookCellTransferWrite,
  SpreadsheetEngine,
  type PersistenceAdapter,
  type WorkbookRangeFillMetadataPlan,
  type WorkbookRangePlacementBundleInput,
} from "../index";

const COMMENT_PERSON_ID = "11111111-1111-4111-8111-111111111111";
const MENTION_PERSON_ID = "22222222-2222-4222-8222-222222222222";
const SOURCE_ROOT_COMMENT_ID = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
const SOURCE_REPLY_COMMENT_ID = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
const SOURCE_MENTION_ID = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";
const CANONICAL_UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

function richCommentThread(): CellCommentThread {
  return {
    persons: [{
      id: COMMENT_PERSON_ID,
      displayName: "Ada",
      userId: "ada@example.test",
    }, {
      id: MENTION_PERSON_ID,
      displayName: "Lin",
      providerId: "Microsoft",
    }],
    comments: [{
      id: SOURCE_ROOT_COMMENT_ID,
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Please ask Lin",
      done: true,
      mentions: [{
        id: SOURCE_MENTION_ID,
        personId: MENTION_PERSON_ID,
        startIndex: 11,
        length: 3,
      }],
    }, {
      id: SOURCE_REPLY_COMMENT_ID,
      parentId: SOURCE_ROOT_COMMENT_ID,
      personId: MENTION_PERSON_ID,
      createdAt: "2026-08-22T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
}

function foreignParticipantThread(displayName = "Foreign Ada"): CellCommentThread {
  return {
    persons: [{
      id: COMMENT_PERSON_ID,
      displayName,
      userId: "foreign-ada@example.test",
    }],
    comments: [{
      id: SOURCE_ROOT_COMMENT_ID,
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Ask Ada",
      mentions: [{
        id: SOURCE_MENTION_ID,
        personId: COMMENT_PERSON_ID,
        startIndex: 4,
        length: 3,
      }],
    }, {
      id: SOURCE_REPLY_COMMENT_ID,
      parentId: SOURCE_ROOT_COMMENT_ID,
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
}

function residentParticipantThread(displayName: string): CellCommentThread {
  return {
    persons: [{
      id: COMMENT_PERSON_ID,
      displayName,
      userId: displayName === "Foreign Ada"
        ? "foreign-ada@example.test"
        : "resident-ada@example.test",
    }],
    comments: [{
      id: "dddddddd-dddd-4ddd-8ddd-dddddddddddd",
      personId: COMMENT_PERSON_ID,
      createdAt: "2026-08-22T09:00:00.000Z",
      text: "Resident thread",
    }],
  };
}

function writeThreadedCell(
  engine: SpreadsheetEngine,
  sheetId: string,
  row = 0,
  col = 0,
  commentThread: CellCommentThread = richCommentThread(),
): void {
  expect(engine.writeCells([createWorkbookCellTransferWrite(
    { sheetId, row, col },
    { input: "Review", commentThread },
  )])).toEqual({ ok: true });
}

function getWorkbookThreadIds(engine: SpreadsheetEngine): {
  commentIds: string[];
  mentionIds: string[];
} {
  const commentIds: string[] = [];
  const mentionIds: string[] = [];
  for (const sheet of Object.values(engine.getState().sheets)) {
    for (const cell of Object.values(sheet.cells)) {
      for (const comment of cell.commentThread?.comments ?? []) {
        commentIds.push(comment.id);
        mentionIds.push(...(comment.mentions ?? []).map((mention) => mention.id));
      }
    }
  }
  return { commentIds, mentionIds };
}

function expectXlsxCompatibleThreadIdentityUniqueness(engine: SpreadsheetEngine): void {
  const { commentIds, mentionIds } = getWorkbookThreadIds(engine);
  const personSemanticsById = new Map<string, string>();
  for (const sheet of Object.values(engine.getState().sheets)) {
    for (const cell of Object.values(sheet.cells)) {
      for (const person of cell.commentThread?.persons ?? []) {
        const semantics = JSON.stringify({
          displayName: person.displayName,
          userId: person.userId ?? null,
          providerId: person.providerId ?? null,
        });
        expect(personSemanticsById.get(person.id) ?? semantics).toBe(semantics);
        personSemanticsById.set(person.id, semantics);
      }
    }
  }
  expect(new Set(commentIds).size).toBe(commentIds.length);
  expect(new Set(mentionIds).size).toBe(mentionIds.length);
  expect(commentIds.every((id) => CANONICAL_UUID.test(id))).toBe(true);
  expect(mentionIds.every((id) => CANONICAL_UUID.test(id))).toBe(true);
  const allDomainIds = [
    ...personSemanticsById.keys(),
    ...commentIds,
    ...mentionIds,
  ];
  expect(new Set(allDomainIds).size).toBe(
    personSemanticsById.size + commentIds.length + mentionIds.length,
  );
}

function emptyMetadataPlan(): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [],
    targetCoords: [],
    targetRanges: [],
  };
}

function singleCellPlacement(
  engine: SpreadsheetEngine,
  referenceSheetName: string,
  sourceSheetId: string,
  targetSheetId: string,
  shift: "down" | "right",
  target = { row: 4, col: 4 },
): WorkbookRangePlacementBundleInput {
  return {
    referenceOrigin: {
      sheetName: referenceSheetName,
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    },
    targetSheetId,
    targetStart: target,
    targetWrites: [createWorkbookCellTransferWrite(
      { sheetId: targetSheetId, ...target },
      captureWorkbookCellTransferPayload(engine.getCellData(sourceSheetId, 0, 0)!),
    )],
    targetMetadataPlan: emptyMetadataPlan(),
    targetPlacement: { kind: "insertCells", shift },
  };
}

function detachedThreadPlacement(
  targetSheetId: string,
  commentThread: CellCommentThread,
  target = { row: 4, col: 4 },
): WorkbookRangePlacementBundleInput {
  return {
    referenceOrigin: {
      sheetName: "Foreign Origin",
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    },
    targetSheetId,
    targetStart: target,
    targetWrites: [createWorkbookCellTransferWrite(
      { sheetId: targetSheetId, ...target },
      { input: "Foreign review", commentThread },
    )],
    targetMetadataPlan: emptyMetadataPlan(),
    targetPlacement: { kind: "insertCells", shift: "down" },
  };
}

describe("Workbook atomic detached range placement", () => {
  it.each([
    {
      scope: "same",
      shift: "down",
      structuralRef: "E6",
      placedFormula: "=F5+I10",
    },
    {
      scope: "same",
      shift: "right",
      structuralRef: "F5",
      placedFormula: "=F5+J9",
    },
    {
      scope: "cross",
      shift: "down",
      structuralRef: "E6",
      placedFormula: "=F5+Report!I10",
    },
    {
      scope: "cross",
      shift: "right",
      structuralRef: "F5",
      placedFormula: "=F5+Report!J9",
    },
  ] as const)(
    "$scope-sheet $shift structurally adjusts detached references before relative placement",
    ({ scope, shift, structuralRef, placedFormula }) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, scope === "same" ? "Report" : "Inputs"))
        .toBe(true);
      const targetSheetId = scope === "same" ? sourceSheetId : engine.addSheet();
      if (scope === "cross") expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      const targetQualifier = scope === "cross" ? "Report!" : "";
      const sourceFormula = `=B1+${targetQualifier}E5`;
      expect(engine.setCellInput(sourceSheetId, 0, 0, sourceFormula)).toEqual({ ok: true });
      expect(engine.setCellHyperlink(sourceSheetId, 0, 0, {
        kind: "range",
        sheetId: targetSheetId,
        range: { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } },
      })).toBe(true);
      const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } };
      const input = singleCellPlacement(
        engine,
        scope === "same" ? "Report" : "Inputs",
        sourceSheetId,
        targetSheetId,
        shift,
      );
      input.targetMetadataPlan = {
        ...emptyMetadataPlan(),
        conditionalFormats: [{
          id: "",
          priority: 0,
          ranges: [targetRange],
          condition: { type: "formula", formula: `${sourceFormula}>0` },
          format: { bold: true },
        }],
        dataValidationRules: [{
          id: "",
          ranges: [targetRange],
          condition: {
            kind: "customFormula",
            formula: `${sourceFormula}>0`,
            formulaAnchor: { row: 4, col: 4 },
          },
          invalidBehavior: "allow",
          allowBlank: true,
        }],
        targetRanges: [targetRange],
      };

      expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });
      expect(engine.getCellData(targetSheetId, 4, 4)).toMatchObject({
        input: placedFormula,
        hyperlink: {
          kind: "range",
          sheetId: targetSheetId,
          range: {
            start: shift === "down" ? { row: 5, col: 4 } : { row: 4, col: 5 },
            end: shift === "down" ? { row: 5, col: 4 } : { row: 4, col: 5 },
          },
        },
      });
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input)
        .toBe(`=B1+${targetQualifier}${structuralRef}`);
      expect(engine.getSheet(targetSheetId)?.conditionalFormats).toEqual(
        expect.arrayContaining([expect.objectContaining({
          ranges: [targetRange],
          condition: { type: "formula", formula: `${placedFormula}>0` },
        })]),
      );
      expect(engine.getDataValidationRules(targetSheetId)).toEqual(
        expect.arrayContaining([expect.objectContaining({
          ranges: [targetRange],
          condition: expect.objectContaining({
            kind: "customFormula",
            formula: `${placedFormula}>0`,
          }),
        })]),
      );
    },
  );

  it.each([
    { scope: "same", placedFormula: "='Renamed Origin'!I10" },
    { scope: "cross", placedFormula: "='Renamed Origin'!I9" },
  ] as const)(
    "renames quoted explicit qualifiers before $scope-sheet structural and relative translation",
    ({ scope, placedFormula }) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Copy Origin")).toBe(true);
      const targetSheetId = scope === "same" ? sourceSheetId : engine.addSheet();
      if (scope === "cross") expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
      const authoredFormula = "='Copy Origin'!E5";
      expect(engine.setCellInput(sourceSheetId, 0, 0, authoredFormula))
        .toEqual({ ok: true });
      const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } };
      const input = singleCellPlacement(
        engine,
        "Copy Origin",
        sourceSheetId,
        targetSheetId,
        "down",
      );
      input.targetMetadataPlan = {
        ...emptyMetadataPlan(),
        conditionalFormats: [{
          id: "",
          priority: 0,
          ranges: [targetRange],
          condition: { type: "formula", formula: `${authoredFormula}>0` },
          format: { bold: true },
        }],
        dataValidationRules: [{
          id: "",
          ranges: [targetRange],
          condition: {
            kind: "customFormula",
            formula: `${authoredFormula}>0`,
            formulaAnchor: { row: 4, col: 4 },
          },
          invalidBehavior: "allow",
          allowBlank: true,
        }],
        targetRanges: [targetRange],
      };
      expect(engine.renameSheet(sourceSheetId, "Renamed Origin")).toBe(true);
      input.referenceOrigin = {
        authoredSheetName: "Copy Origin",
        sheetName: "Renamed Origin",
        range: input.referenceOrigin.range,
      };

      expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });

      expect(engine.getCellData(targetSheetId, 4, 4)?.input).toBe(placedFormula);
      expect(engine.getSheet(targetSheetId)?.conditionalFormats).toEqual(
        expect.arrayContaining([expect.objectContaining({
          condition: { type: "formula", formula: `${placedFormula}>0` },
        })]),
      );
      expect(engine.getDataValidationRules(targetSheetId)).toEqual(
        expect.arrayContaining([expect.objectContaining({
          condition: expect.objectContaining({
            kind: "customFormula",
            formula: `${placedFormula}>0`,
          }),
        })]),
      );
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe(
        scope === "same"
          ? "='Renamed Origin'!E6"
          : "='Renamed Origin'!E5",
      );
    },
  );

  it.each([
    { scope: "same", shift: "down", nextSource: { row: 5, col: 4 } },
    { scope: "same", shift: "right", nextSource: { row: 4, col: 5 } },
    { scope: "cross", shift: "down", nextSource: { row: 5, col: 4 } },
    { scope: "cross", shift: "right", nextSource: { row: 4, col: 5 } },
  ] as const)(
    "$scope-sheet $shift structurally adjusts a detached DV range-list source",
    ({ scope, shift, nextSource }) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, scope === "same" ? "Target" : "Origin"))
        .toBe(true);
      const targetSheetId = scope === "same" ? sourceSheetId : engine.addSheet();
      if (scope === "cross") expect(engine.renameSheet(targetSheetId, "Target")).toBe(true);
      expect(engine.setCellInput(sourceSheetId, 0, 0, "Allowed")).toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, 4, 4, "Allowed")).toEqual({ ok: true });
      const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } };
      const input = singleCellPlacement(
        engine,
        scope === "same" ? "Target" : "Origin",
        sourceSheetId,
        targetSheetId,
        shift,
      );
      input.targetMetadataPlan = {
        ...emptyMetadataPlan(),
        dataValidationRules: [{
          id: "",
          ranges: [targetRange],
          condition: {
            kind: "list",
            source: { kind: "range", sheetId: targetSheetId, range: targetRange },
          },
          invalidBehavior: "allow",
          allowBlank: true,
        }],
        targetRanges: [targetRange],
      };

      expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });
      expect(engine.getDataValidationRules(targetSheetId)).toEqual(
        expect.arrayContaining([expect.objectContaining({
          condition: {
            kind: "list",
            source: {
              kind: "range",
              sheetId: targetSheetId,
              range: { start: nextSource, end: nextSource },
            },
          },
        })]),
      );
    },
  );

  it("accepts a detached payload after its source sheet was removed", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sourceSheetId, "Origin")).toBe(true);
    const targetSheetId = engine.addSheet();
    expect(engine.renameSheet(targetSheetId, "Target")).toBe(true);
    expect(engine.setCellInput(sourceSheetId, 0, 0, "=B1")).toEqual({ ok: true });
    const input = singleCellPlacement(
      engine,
      "Origin",
      sourceSheetId,
      targetSheetId,
      "down",
    );
    input.referenceOrigin.authoredSheetName = "Origin";
    expect(engine.removeSheet(sourceSheetId)).toBe(true);

    expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });
    expect(engine.getCellData(targetSheetId, 4, 4)?.input).toBe("=F5");
  });

  it("keeps equal authored/effective host names stable for a foreign payload", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const targetSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
    const target = { row: 4, col: 4 };
    const input: WorkbookRangePlacementBundleInput = {
      referenceOrigin: {
        authoredSheetName: "Copy Origin",
        sheetName: "Copy Origin",
        range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      },
      targetSheetId,
      targetStart: target,
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId: targetSheetId, ...target },
        { input: "='Copy Origin'!E5" },
      )],
      targetMetadataPlan: emptyMetadataPlan(),
      targetPlacement: { kind: "insertCells", shift: "down" },
    };

    expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });
    expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
      .toBe("='Copy Origin'!I9");
  });

  it.each(["same", "cross"] as const)(
    "rebases copied threaded-comment and mention identities for a %s-sheet placement",
    (scope) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      expect(engine.renameSheet(sourceSheetId, "Origin")).toBe(true);
      const targetSheetId = scope === "same" ? sourceSheetId : engine.addSheet();
      if (scope === "cross") expect(engine.renameSheet(targetSheetId, "Target")).toBe(true);
      writeThreadedCell(engine, sourceSheetId);
      const sourceBefore = engine.getCellData(sourceSheetId, 0, 0)?.commentThread;
      const input = singleCellPlacement(
        engine,
        "Origin",
        sourceSheetId,
        targetSheetId,
        "down",
      );

      expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });

      const sourceAfter = engine.getCellData(sourceSheetId, 0, 0)?.commentThread;
      const placed = engine.getCellData(targetSheetId, 4, 4)?.commentThread;
      expect(sourceAfter).toEqual(sourceBefore);
      expect(placed?.persons).toEqual(sourceBefore?.persons);
      expect(placed?.comments).toHaveLength(2);
      expect(placed?.comments[0]).toMatchObject({
        personId: COMMENT_PERSON_ID,
        createdAt: "2026-08-22T10:00:00.000Z",
        text: "Please ask Lin",
        done: true,
        mentions: [expect.objectContaining({
          personId: MENTION_PERSON_ID,
          startIndex: 11,
          length: 3,
        })],
      });
      expect(placed?.comments[1]).toMatchObject({
        parentId: placed?.comments[0]?.id,
        personId: MENTION_PERSON_ID,
        createdAt: "2026-08-22T10:05:00.000Z",
        text: "Reviewed",
      });
      expect(placed?.comments.map((comment) => comment.id)).not.toContain(
        SOURCE_ROOT_COMMENT_ID,
      );
      expect(placed?.comments.map((comment) => comment.id)).not.toContain(
        SOURCE_REPLY_COMMENT_ID,
      );
      expect(placed?.comments[0]?.mentions?.[0]?.id).not.toBe(SOURCE_MENTION_ID);
      expectXlsxCompatibleThreadIdentityUniqueness(engine);
    },
  );

  it("allocates deterministic batch-wide identities for repeated detached placements", () => {
    const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 14 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sheetId, "Origin")).toBe(true);
    writeThreadedCell(engine, sheetId);
    const firstInput = singleCellPlacement(
      engine,
      "Origin",
      sheetId,
      sheetId,
      "down",
    );
    const secondTarget = { row: 8, col: 8 };
    const secondInput = singleCellPlacement(
      engine,
      "Origin",
      sheetId,
      sheetId,
      "right",
      secondTarget,
    );

    expect(engine.placeRangeBundle(firstInput)).toEqual({ ok: true, changed: true });
    expect(engine.placeRangeBundle(secondInput)).toEqual({ ok: true, changed: true });

    const first = engine.getCellData(sheetId, 4, 4)?.commentThread;
    const second = engine.getCellData(
      sheetId,
      secondTarget.row,
      secondTarget.col,
    )?.commentThread;
    expect(first?.comments.map((comment) => comment.id)).toEqual([
      "00000000-0000-4000-8000-000000000001",
      "00000000-0000-4000-8000-000000000002",
    ]);
    expect(first?.comments[0]?.mentions?.[0]?.id)
      .toBe("00000000-0000-4000-8000-000000000003");
    expect(second?.comments.map((comment) => comment.id)).toEqual([
      "00000000-0000-4000-8000-000000000004",
      "00000000-0000-4000-8000-000000000005",
    ]);
    expect(second?.comments[0]?.mentions?.[0]?.id)
      .toBe("00000000-0000-4000-8000-000000000006");
    expect(firstInput.targetWrites[0]?.kind === "transfer"
      ? firstInput.targetWrites[0].payload.commentThread
      : undefined).toEqual(richCommentThread());
    expect(secondInput.targetWrites[0]?.kind === "transfer"
      ? secondInput.targetWrites[0].payload.commentThread
      : undefined).toEqual(richCommentThread());
    expectXlsxCompatibleThreadIdentityUniqueness(engine);
  });

  it("rebases a foreign participant UUID when resident metadata conflicts", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const targetSheetId = engine.getState().sheetOrder[0]!;
    const residentThread = residentParticipantThread("Resident Ada");
    writeThreadedCell(engine, targetSheetId, 0, 0, residentThread);
    const foreignThread = foreignParticipantThread();
    const input = detachedThreadPlacement(targetSheetId, foreignThread);
    const before = engine.createDocumentSnapshot();

    expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });

    expect(engine.getCellData(targetSheetId, 0, 0)?.commentThread)
      .toEqual(residentThread);
    const placed = engine.getCellData(targetSheetId, 4, 4)?.commentThread;
    const rebasedPersonId = placed?.persons[0]?.id;
    expect(rebasedPersonId).toBe("00000000-0000-4000-8000-000000000001");
    expect(rebasedPersonId).not.toBe(COMMENT_PERSON_ID);
    expect(placed?.persons[0]).toEqual({
      id: rebasedPersonId,
      displayName: "Foreign Ada",
      userId: "foreign-ada@example.test",
    });
    expect(placed?.comments.map((comment) => comment.personId))
      .toEqual([rebasedPersonId, rebasedPersonId]);
    expect(placed?.comments[0]?.mentions?.[0]?.personId).toBe(rebasedPersonId);
    expect(placed?.comments[1]?.parentId).toBe(placed?.comments[0]?.id);
    expect(input.targetWrites[0]?.kind === "transfer"
      ? input.targetWrites[0].payload.commentThread
      : undefined).toEqual(foreignThread);
    expect(before.sheets[targetSheetId]?.cells["0,0"]?.commentThread)
      .toEqual(residentThread);
    expectXlsxCompatibleThreadIdentityUniqueness(engine);
  });

  it("reuses a foreign participant UUID when resident metadata is identical", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const targetSheetId = engine.getState().sheetOrder[0]!;
    const residentThread = residentParticipantThread("Foreign Ada");
    writeThreadedCell(engine, targetSheetId, 0, 0, residentThread);
    const foreignThread = foreignParticipantThread();
    const input = detachedThreadPlacement(targetSheetId, foreignThread);

    expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });

    const placed = engine.getCellData(targetSheetId, 4, 4)?.commentThread;
    expect(placed?.persons).toEqual(foreignThread.persons);
    expect(placed?.comments.map((comment) => comment.personId))
      .toEqual([COMMENT_PERSON_ID, COMMENT_PERSON_ID]);
    expect(placed?.comments[0]?.mentions?.[0]?.personId).toBe(COMMENT_PERSON_ID);
    expect(placed?.comments.map((comment) => comment.id)).toEqual([
      "00000000-0000-4000-8000-000000000001",
      "00000000-0000-4000-8000-000000000002",
    ]);
    expect(placed?.comments[0]?.mentions?.[0]?.id)
      .toBe("00000000-0000-4000-8000-000000000003");
    expectXlsxCompatibleThreadIdentityUniqueness(engine);
  });

  it("allows same-sheet origin overlap because the target payload is detached", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sheetId, "Target")).toBe(true);
    expect(engine.setCellInput(sheetId, 6, 4, "snapshot")).toEqual({ ok: true });
    const input: WorkbookRangePlacementBundleInput = {
      referenceOrigin: {
        sheetName: "Target",
        range: { start: { row: 6, col: 4 }, end: { row: 6, col: 4 } },
      },
      targetSheetId: sheetId,
      targetStart: { row: 4, col: 4 },
      targetWrites: [createWorkbookCellTransferWrite(
        { sheetId, row: 4, col: 4 },
        captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 6, 4)!),
      )],
      targetMetadataPlan: emptyMetadataPlan(),
      targetPlacement: { kind: "insertCells", shift: "down" },
    };

    expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("snapshot");
    expect(engine.getCellData(sheetId, 7, 4)?.input).toBe("snapshot");
  });

  it("publishes and persists exactly once", () => {
    let saves = 0;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => { saves += 1; },
    };
    const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    const input = singleCellPlacement(engine, "Sheet1", sheetId, sheetId, "down");
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    saves = 0;

    expect(engine.placeRangeBundle(input)).toEqual({ ok: true, changed: true });
    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(saves).toBe(1);
  });

  it("rolls a rejecting DV write back without publishing or persisting", () => {
    let saves = 0;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => { saves += 1; },
    };
    const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "Invalid")).toEqual({ ok: true });
    const input = singleCellPlacement(engine, "Sheet1", sheetId, sheetId, "down");
    const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } };
    input.targetMetadataPlan = {
      ...emptyMetadataPlan(),
      dataValidationRules: [{
        id: "",
        ranges: [targetRange],
        condition: { kind: "list", source: { kind: "literal", values: ["Allowed"] } },
        invalidBehavior: "reject",
        allowBlank: false,
      }],
      targetRanges: [targetRange],
    };
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    saves = 0;

    expect(engine.placeRangeBundle(input)).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    expect(saves).toBe(0);
  });

  it("commits once and preserves a warning from the final DV write", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "Invalid")).toEqual({ ok: true });
    const input = singleCellPlacement(engine, "Sheet1", sheetId, sheetId, "down");
    const targetRange = { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } };
    input.targetMetadataPlan = {
      ...emptyMetadataPlan(),
      dataValidationRules: [{
        id: "",
        ranges: [targetRange],
        condition: { kind: "list", source: { kind: "literal", values: ["Allowed"] } },
        invalidBehavior: "warn",
        allowBlank: false,
      }],
      targetRanges: [targetRange],
    };

    expect(engine.placeRangeBundle(input)).toEqual({
      ok: true,
      changed: true,
      warnings: [{
        code: "dataValidationWarning",
        message: "This value is not in the allowed list: Allowed",
        sheetId,
        coord: { row: 4, col: 4 },
        ruleId: "dv-1",
        behavior: "warn",
        conditionKind: "list",
      }],
    });
  });

  it("restores document and Pivot runtime when final persistence fails", () => {
    let fail = false;
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: () => {
        if (fail) throw new Error("disk unavailable");
      },
    };
    const engine = new SpreadsheetEngine({ cols: 12, persistence, rows: 20 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "new")).toEqual({ ok: true });
    writeThreadedCell(engine, sheetId);
    expect(engine.setCellInput(sheetId, 0, 1, "new-2")).toEqual({ ok: true });
    const values = [["Region", "Sales"], ["East", "10"], ["West", "20"]];
    values.forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      expect(engine.setCellInput(sheetId, 4 + rowIndex, 4 + colIndex, value))
        .toEqual({ ok: true });
    }));
    const sourceId = "insert-copy-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 4, col: 4 }, end: { row: 6, col: 5 } },
      refreshPolicy: "onSourceChange",
    }))).not.toBeNull();
    const pivot = engine.createPivotTable({
      anchor: { row: 12, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId,
      sourceId,
    });
    expect(pivot.ok).toBe(true);
    if (!pivot.ok) return;
    const input: WorkbookRangePlacementBundleInput = {
      referenceOrigin: {
        sheetName: "Sheet1",
        range: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
      },
      targetSheetId: sheetId,
      targetStart: { row: 4, col: 4 },
      targetWrites: [0, 1].map((col) => createWorkbookCellTransferWrite(
        { sheetId, row: 4, col: 4 + col },
        captureWorkbookCellTransferPayload(engine.getCellData(sheetId, 0, col)!),
      )),
      targetMetadataPlan: emptyMetadataPlan(),
      targetPlacement: { kind: "insertCells", shift: "down" },
    };
    const before = engine.createDocumentSnapshot();
    const pivotBefore = engine.getPivotTableResultState(pivot.pivotTable.id);
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    fail = true;

    expect(() => engine.placeRangeBundle(input)).toThrow("disk unavailable");
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getPivotTableResultState(pivot.pivotTable.id)).toEqual(pivotBefore);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
  });

  it.each([
    ["null input", null, "invalidPlacementInput"],
    ["missing reference host", { sheetName: "", range: {} }, "invalidPlacementInput"],
    ["invalid authored reference host", {
      sheetName: "Sheet1",
      authoredSheetName: "",
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    }, "invalidPlacementInput"],
    ["unknown field", { extra: true }, "invalidPlacementInput"],
  ] as const)("runtime-rejects %s atomically", (_name, malformed, code) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    const base = singleCellPlacement(engine, "Sheet1", sheetId, sheetId, "down");
    const input = malformed === null
      ? null
      : "extra" in malformed
        ? { ...base, extra: malformed.extra }
        : { ...base, referenceOrigin: malformed };
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);

    expect(engine.placeRangeBundle(
      input as unknown as WorkbookRangePlacementBundleInput,
    )).toMatchObject({ ok: false, error: { code } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
  });

  it.each([
    [
      "top-level key enumeration",
      (base: WorkbookRangePlacementBundleInput) => new Proxy(base, {
        ownKeys: () => { throw new Error("hostile top-level envelope"); },
      }),
      "invalidPlacementInput",
    ],
    [
      "revoked outer proxy",
      (base: WorkbookRangePlacementBundleInput) => {
        const hostile = Proxy.revocable(base, {});
        hostile.revoke();
        return hostile.proxy;
      },
      "invalidPlacementInput",
    ],
    [
      "reference-origin getter",
      (base: WorkbookRangePlacementBundleInput) => Object.defineProperty(
        { ...base },
        "referenceOrigin",
        {
          enumerable: true,
          get: () => { throw new Error("hostile reference origin"); },
        },
      ),
      "invalidPlacementInput",
    ],
    [
      "reference-origin host getter",
      (base: WorkbookRangePlacementBundleInput) => ({
        ...base,
        referenceOrigin: Object.defineProperty(
          { range: base.referenceOrigin.range },
          "sheetName",
          {
            enumerable: true,
            get: () => { throw new Error("hostile reference host"); },
          },
        ),
      }),
      "invalidPlacementInput",
    ],
    [
      "reference-origin range getter",
      (base: WorkbookRangePlacementBundleInput) => ({
        ...base,
        referenceOrigin: Object.defineProperty(
          { sheetName: base.referenceOrigin.sheetName },
          "range",
          {
            enumerable: true,
            get: () => { throw new Error("hostile reference range"); },
          },
        ),
      }),
      "invalidSourceRange",
    ],
    [
      "nested range coordinate getter",
      (base: WorkbookRangePlacementBundleInput) => ({
        ...base,
        referenceOrigin: {
          ...base.referenceOrigin,
          range: Object.defineProperty(
            { end: base.referenceOrigin.range.end },
            "start",
            {
              enumerable: true,
              get: () => { throw new Error("hostile range coordinate"); },
            },
          ),
        },
      }),
      "invalidSourceRange",
    ],
    [
      "destination-writes getter",
      (base: WorkbookRangePlacementBundleInput) => Object.defineProperty(
        { ...base },
        "targetWrites",
        {
          enumerable: true,
          get: () => { throw new Error("hostile destination writes"); },
        },
      ),
      "invalidTargetWrite",
    ],
    [
      "nested destination-write getter",
      (base: WorkbookRangePlacementBundleInput) => ({
        ...base,
        targetWrites: [Object.defineProperty({}, "kind", {
          enumerable: true,
          get: () => { throw new Error("hostile destination write"); },
        })],
      }),
      "invalidTargetWrite",
    ],
    [
      "destination-metadata getter",
      (base: WorkbookRangePlacementBundleInput) => Object.defineProperty(
        { ...base },
        "targetMetadataPlan",
        {
          enumerable: true,
          get: () => { throw new Error("hostile destination metadata"); },
        },
      ),
      "invalidTargetMetadata",
    ],
    [
      "nested destination-metadata getter",
      (base: WorkbookRangePlacementBundleInput) => ({
        ...base,
        targetMetadataPlan: Object.defineProperty(
          { ...emptyMetadataPlan() },
          "borderPatches",
          {
            enumerable: true,
            get: () => { throw new Error("hostile border patches"); },
          },
        ),
      }),
      "invalidTargetMetadata",
    ],
    [
      "placement getter",
      (base: WorkbookRangePlacementBundleInput) => Object.defineProperty(
        { ...base },
        "targetPlacement",
        {
          enumerable: true,
          get: () => { throw new Error("hostile placement"); },
        },
      ),
      "invalidPlacementInput",
    ],
    [
      "nested placement getter",
      (base: WorkbookRangePlacementBundleInput) => ({
        ...base,
        targetPlacement: Object.defineProperty(
          { kind: "insertCells" },
          "shift",
          {
            enumerable: true,
            get: () => { throw new Error("hostile placement shift"); },
          },
        ),
      }),
      "invalidPlacementInput",
    ],
  ] as const)("runtime-totalizes a hostile %s without mutation or publication", (
    _name,
    makeHostile,
    code,
  ) => {
    const save = vi.fn();
    const persistence: PersistenceAdapter = { load: () => null, save };
    const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });
    const base = singleCellPlacement(engine, "Sheet1", sheetId, sheetId, "down");
    const hostile = makeHostile(base);
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    engine.subscribe(listener);

    expect(engine.placeRangeBundle(
      hostile as unknown as WorkbookRangePlacementBundleInput,
    )).toMatchObject({ ok: false, error: { code } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    expect(save).toHaveBeenCalledTimes(saveCount);
  });
});
