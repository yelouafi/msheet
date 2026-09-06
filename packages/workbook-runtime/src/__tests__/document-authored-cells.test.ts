import { expect, it, vi } from "vitest";
import type { CellCommentThread } from "@msheet/core/types";
import { decodeDocumentCommentThread } from "../model/document-comments";
import { prepareDocumentAuthoredCells } from "../features/document-authored-cells";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { storedCells } from "../internal/cell-store";

const id = (n: number) => `aaaaaaaa-0000-0000-0000-${String(n).padStart(12, "0")}`;
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
function thread(): CellCommentThread {
  return {persons: [{id: id(1), displayName: " Author "}, {id: id(2), displayName: "Mentioned"}, {id: id(3), displayName: "Unused"}],
    comments: [{id: id(4), personId: id(1), createdAt: "2026-01-01T00:00:00.000Z", text: "😀 hi", done: false,
      mentions: [{id: id(6), personId: id(2), startIndex: 0, length: 2}]},
    {id: id(5), parentId: id(4), personId: id(1), createdAt: "2026-01-02T00:00:00.000Z", text: " Reply "}]};
}

it("owns a valid thread without pruning unused persons or altering text", () => {
  const input = thread(), expected = JSON.parse(JSON.stringify(input));
  const result = decodeDocumentCommentThread(input, budget());
  expect(result).toEqual(expected);
  input.comments[0].text = "Changed";
  input.persons[0].displayName = "Changed";
  expect(result).toEqual(expected);
  expect(Object.isFrozen(result.comments[0].mentions![0])).toBe(true);
  expect(result.persons).toHaveLength(3);
});

it.each([
  {name: "missing author", change: (t: CellCommentThread) => {t.comments[0].personId = id(99);}},
  {name: "missing parent", change: (t: CellCommentThread) => {t.comments[1].parentId = id(99);}},
  {name: "multiple roots", change: (t: CellCommentThread) => {delete t.comments[1].parentId;}},
  {name: "duplicate comment", change: (t: CellCommentThread) => {t.comments[1].id = t.comments[0].id;}},
  {name: "duplicate person", change: (t: CellCommentThread) => {t.persons[1].id = t.persons[0].id;}},
  {name: "mention bounds", change: (t: CellCommentThread) => {t.comments[0].mentions![0].length = 99;}},
  {name: "missing mention person", change: (t: CellCommentThread) => {t.comments[0].mentions![0].personId = id(99);}},
  {name: "noncanonical UUID", change: (t: CellCommentThread) => {t.persons[0].id = t.persons[0].id.toUpperCase();}},
  {name: "noncanonical time", change: (t: CellCommentThread) => {t.comments[0].createdAt = "2026-01-01";}},
  {name: "overlong text", change: (t: CellCommentThread) => {t.comments[0].text = "x".repeat(32768);}},
])("rejects invalid comment graphs: $name", ({change}) => {
  const input = thread(); change(input);
  expect(() => decodeDocumentCommentThread(input, budget())).toThrow(TypeError);
});

it("checks collection budgets and accessors before entering domain validation", () => {
  expect(() => decodeDocumentCommentThread(thread(), budget({maxMaterializedCells: 5}))).toThrow("maxMaterializedCells");
  const input = thread(), getter = vi.fn(() => input.comments[0]);
  Object.defineProperty(input.comments, "0", {get: getter});
  expect(() => decodeDocumentCommentThread(input, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(decodeDocumentCommentThread(thread(), budget()).comments).toHaveLength(2);
});

it("combines complete authored cell metadata into one private owned sparse store", () => {
  const cell = {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}, format: {bold: false, bgColor: "#ABC"},
    hyperlink: {kind: "namedRange", name: "Totals"}, note: {author: "Author", text: "Note"}, commentThread: thread()};
  const input = [{row: 2, col: 3, data: cell}];
  const restored = prepareDocumentAuthoredCells(input, {rows: 10, cols: 10}, budget());
  cell.note.text = "Changed";
  const entries = [...storedCells(restored)];
  expect(entries).toHaveLength(1);
  expect(entries[0]).toMatchObject([2, 3, {content: {value: {kind: "number", value: 7}}, format: {bold: false, bgColor: "#aabbcc"},
    hyperlink: {kind: "namedRange", name: "Totals"}, note: {text: "Note"}}]);
  expect(entries[0][2].commentThread).toEqual(thread());
});

it("rejects malformed later cell metadata without returning a partial store", () => {
  const content = {kind: "literal", input: "", value: null};
  const input = [{row: 0, col: 0, data: {content}}, {row: 1, col: 0, data: {content, note: {author: "A"}}}];
  expect(() => prepareDocumentAuthoredCells(input, {rows: 10, cols: 10}, budget())).toThrow(TypeError);
  expect([...storedCells(prepareDocumentAuthoredCells([input[0]], {rows: 10, cols: 10}, budget()))]).toHaveLength(1);
});
