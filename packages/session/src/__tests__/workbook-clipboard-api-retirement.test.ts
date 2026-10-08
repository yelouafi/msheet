import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
it("preserves original A/B clipboard text, selection, retained capture and overlay transitions", async () => {
  const s = create();
  try {
    await s.pasteText("A\tB"); s.goTo("A1:B1");
    expect(s.copySelection()).toMatchObject({status: "copied", text: "A\tB"});
    const copied = s.snapshot().clipboard;
    expect(copied).toMatchObject({mode: "copy"}); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    s.goTo("C3"); const before = s.snapshot().workbook.document();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toBe("A");
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 3})?.value).toBe("B");
    expect(s.snapshot().selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 2, col: 3}}]});
    expect(s.snapshot().clipboard).toBe(copied); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
    const pasted = s.snapshot().workbook.document();
    expect(await s.pasteText("C\tD")).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toBe("C");
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 3})?.value).toBe("D");
    const replaced = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(pasted);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(pasted);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(replaced);
  } finally {s.dispose();}
});
it("tiles the original copied Fill cell across C3:E4 with exact history", async () => {
  const s = create();
  try {
    await s.pasteText("Fill"); s.goTo("A1"); expect(s.copySelection()).toMatchObject({status: "copied"}); s.goTo("C3:E4");
    const before = s.snapshot().workbook.document();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    for (let row = 2; row <= 3; row++) for (let col = 2; col <= 4; col++) expect(s.snapshot().workbook.cell(sheetId, {row, col})?.value).toBe("Fill");
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 2}, end: {row: 3, col: 4}}]);
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
it("translates the original A1 times two formula at each tiled destination", async () => {
  const s = create();
  try {
    await s.pasteText("1\t=A1*2\n2\n3"); s.goTo("B1"); expect(s.copySelection()).toMatchObject({status: "copied"}); s.goTo("B2:B3");
    const before = s.snapshot().workbook.document();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 1})).toMatchObject({input: "=A2*2", value: {kind: "number", value: 4}});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "=A3*2", value: {kind: "number", value: 6}});
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
it("retains the original clipboard when an A1/C1 disjoint cut is rejected", async () => {
  const s = create();
  try {
    await s.pasteText("A\t\tC\t\tkeep clipboard"); s.goTo("E1"); expect(s.copySelection()).toMatchObject({status: "copied", text: "keep clipboard"});
    const clipboard = s.snapshot().clipboard;
    s.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [0, 2].map(col => ({start: {row: 0, col}, end: {row: 0, col}}))});
    const before = s.snapshot();
    expect(s.cutSelection()).toMatchObject({status: "rejected", code: "clipboardSelection"});
    expect(s.snapshot().clipboard).toBe(clipboard); expect(s.snapshot().clipboard?.mode).toBe("copy");
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
  } finally {s.dispose();}
});
it("uses the submitted tiled selection and keeps a newer copy overlay", async () => {
  const s = create();
  try {
    await s.pasteText("Old\tNew"); s.goTo("A1"); s.copySelection(); s.goTo("C3:D4");
    const pending = s.pasteClipboard();
    s.goTo("B1"); s.copySelection(); const newer = s.snapshot().clipboard;
    expect(await pending).toMatchObject({status: "committed"});
    for (let row = 2; row <= 3; row++) for (let col = 2; col <= 3; col++) expect(s.snapshot().workbook.cell(sheetId, {row, col})?.value).toBe("Old");
    expect(s.snapshot().clipboard).toBe(newer); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    expect(s.snapshot().selection.activeCell).toEqual({row: 0, col: 1});
  } finally {s.dispose();}
});
it("dismisses a successful unchanged copy without adding history", async () => {
  const s = create();
  try {
    await s.pasteText("Same"); s.goTo("A1"); s.copySelection(); const depth = s.snapshot().history.undoDepth;
    expect(await s.pasteClipboard()).toMatchObject({status: "unchanged"});
    expect(s.snapshot().clipboardOverlayVisible).toBe(false); expect(s.snapshot().clipboard?.mode).toBe("copy");
    expect(s.snapshot().history.undoDepth).toBe(depth);
  } finally {s.dispose();}
});
it("does not repeat cuts or copies into a nonmultiple selection", async () => {
  const s = create();
  try {
    await s.pasteText("Left\tRight"); s.goTo("A1:B1"); s.copySelection(); s.goTo("C3:E4");
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 2}, end: {row: 2, col: 3}}]);
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 2})).toBeUndefined();
    s.goTo("A1:B1"); s.cutSelection(); s.goTo("C6:F7");
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 5, col: 2}, end: {row: 5, col: 3}}]);
    expect(s.snapshot().workbook.cell(sheetId, {row: 6, col: 2})).toBeUndefined();
  } finally {s.dispose();}
});

it("rejects the entire tiled paste when its final tile is protected", async () => {
  const s = create();
  try {
    await s.pasteText("Blocked");
    await s.execute({kind: "cells.format", sheetId, writes: [[0, 0], [2, 2], [2, 3], [3, 2]].map(([row, col]) => ({row, col, format: {locked: false}}))});
    await s.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
    s.goTo("A1"); s.copySelection(); s.goTo("C3:D4"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().selection).toEqual(before.selection); expect(s.snapshot().clipboard).toBe(before.clipboard);
    expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {s.dispose();}
});
