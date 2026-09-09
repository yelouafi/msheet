import {expect, it} from "vitest";
import {createCellTransferRecord} from "../features/cell-transfer-record";
import type {AuthoredCell} from "../model/workbook";
const literal = (input: string): AuthoredCell["content"] => ({kind: "literal", input, value: input});
it("copies all authored annotations and formatting with explicitly prepared formula content", () => {
  const source: AuthoredCell = {content: {kind: "formula", formula: "=A1"}, format: {bold: true},
    commentThread: {persons: [{id: "person", displayName: "Ada"}], comments: [{id: "comment", personId: "person", createdAt: "2024-01-01T00:00:00.000Z", text: "thread"}]},
    note: {author: "Ada", text: "source note"}, hyperlink: {kind: "external", target: "https://example.com"}};
  const result = createCellTransferRecord({operation: "copy", source,
    destination: {content: literal("old"), format: {italic: true}, note: {author: "Other", text: "old note"}},
    content: {kind: "formula", formula: "=B2"}});
  expect(result).toEqual({...source, content: {kind: "formula", formula: "=B2"}});
  source.format!.bold = false; source.note!.text = "changed"; source.commentThread!.comments[0].text = "changed";
  expect(result.format?.bold).toBe(true); expect(result.note?.text).toBe("source note");
  expect(result.commentThread?.comments[0].text).toBe("thread");
  expect(Object.isFrozen(result)).toBe(true); expect(Object.isFrozen(result.note)).toBe(true);
});
it("fill series takes source formatting but retains destination annotations", () => {
  const source: AuthoredCell = {content: literal("1"), format: {bold: true}, note: {author: "Source", text: "source"}};
  const destination: AuthoredCell = {content: literal("old"), format: {italic: true}, note: {author: "Target", text: "target"},
    hyperlink: {kind: "external", target: "https://example.org"}};
  const result = createCellTransferRecord({operation: "fillSeries", source, destination, content: literal("2")});
  expect(result).toEqual({...destination, content: literal("2"), format: {bold: true}});
  expect(createCellTransferRecord({operation: "fillCopy", source, destination, content: source.content})).toEqual(source);
});
it("blank copy clears destination metadata and never imports calculated or spill fields", () => {
  const blank = {kind: "literal" as const, input: "", value: null};
  const destination: AuthoredCell = {content: literal("old"), note: {author: "Ada", text: "old"}, format: {bold: true}};
  expect(createCellTransferRecord({operation: "copy", source: undefined, destination, content: blank})).toEqual({content: blank});
  const source = {...destination, value: 100, spill: {kind: "anchor"}, compiledProgram: {}};
  expect(createCellTransferRecord({operation: "copy", source, destination: undefined, content: blank})).toEqual({...destination, content: blank});
});
