import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "../index";
const sheetId = "sheet-1", c5 = {row: 4, col: 2};
function fixture() {
  const seed = createWorkbookRuntime({rows: 20, cols: 26}, () => {});
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  document.sheets[sheetId].columnFormats = [
    {start: 2, end: 2, format: {bgColor: "#00FF00"}}, {start: 7, end: 7, format: {displayFormat: "0%"}},
    {start: 8, end: 8, format: {displayFormat: "@"}}, {start: 12, end: 12, format: {locked: false}},
  ];
  document.sheets[sheetId].rowFormats = [{start: 9, end: 9, format: {bgColor: "#0000FF"}}];
  return document;
}
function load(document: unknown = fixture()) {
  const result = loadWorkbookRuntime(document, {}, () => {});
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}
const range = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
it.each([
  {input: "7", value: {kind: "number", value: 7}},
  {input: "text", value: "text"},
  {input: "=1+1", value: {kind: "number", value: 2}},
  {input: "", value: null},
])("retains the sticky percent format over explicit default after input changes to $input", async ({input, value}) => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [range(4, 2)]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...c5, input: "7%"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({displayFormat: "0%"});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...c5, input}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({displayFormat: "0%"});
    expect(runtime.snapshot().format(sheetId, c5).format?.bgColor).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, c5)?.value).toEqual(value);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});
it("patches record-less C5 from the authored axis base with exact undo and redo", async () => {
  const runtime = load();
  try {
    const result = await runtime.execute({kind: "cells.format", sheetId, writes: [{...c5, format: {bold: true}}]});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(result.status);
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({bgColor: "#00ff00", bold: true});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().cell(sheetId, c5)).toBeUndefined();
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({bgColor: "#00ff00", bold: true});
  } finally {runtime.dispose();}
});
it("patches record-less A10 and C10 from the row base with exact undo and redo", async () => {
  const runtime = load(), a10 = {row: 9, col: 0}, c10 = {row: 9, col: 2};
  try {
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    const result = await runtime.execute({kind: "cells.format", sheetId, writes: [{...a10, format: {bold: true}}, {...c10, format: {bold: true}}]});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(result.status);
    expect(runtime.snapshot().cell(sheetId, a10)?.format).toEqual({bgColor: "#0000ff", bold: true});
    expect(runtime.snapshot().cell(sheetId, c10)?.format).toEqual({bgColor: "#0000ff", bold: true});
    expect(runtime.snapshot().format(sheetId, c10).format?.bgColor).toEqual({hex: "#0000ff"});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, a10)).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, c10)).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, a10)?.format).toEqual({bgColor: "#0000ff", bold: true});
    expect(runtime.snapshot().cell(sheetId, c10)?.format).toEqual({bgColor: "#0000ff", bold: true});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it("clears formats to explicit default only inside axis coverage and reloads it", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{...c5, input: "7"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{...c5, format: {bold: true}}, {row: 4, col: 0, format: {bold: true}}]});
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [range(4, 0), range(4, 2)]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({});
    expect(runtime.snapshot().format(sheetId, c5).format?.bgColor).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.format).toBeUndefined();
    const reloaded = load(runtime.snapshot().document());
    try {expect(reloaded.snapshot().cell(sheetId, c5)?.format).toEqual({});} finally {reloaded.dispose();}
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});
it("Clear All materializes a default empty only inside axes and content clearing retains it", async () => {
  const runtime = load();
  try {
    const cleared = await runtime.execute({kind: "cells.clearAll", sheetId, ranges: [range(5, 0), range(5, 2)]});
    expect(cleared.status).toBe("committed"); if (cleared.status !== "committed") throw Error(cleared.status);
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 2})).toMatchObject({input: "", value: null});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 2})?.format).toEqual({});
    expect(runtime.snapshot().format(sheetId, {row: 5, col: 2}).format?.bgColor).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    const reloaded = load(runtime.snapshot().document());
    try {
      expect(reloaded.snapshot().cell(sheetId, {row: 5, col: 2})).toMatchObject({input: "", value: null});
      expect(reloaded.snapshot().cell(sheetId, {row: 5, col: 2})?.format).toEqual({});
      expect(reloaded.snapshot().format(sheetId, {row: 5, col: 2}).format?.bgColor).toBeUndefined();
      expect(reloaded.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    } finally {reloaded.dispose();}
    expect((await runtime.restore(cleared.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 2})).toBeUndefined();
    expect(runtime.snapshot().format(sheetId, {row: 5, col: 2}).format?.bgColor).toEqual({hex: "#00ff00"});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    expect((await runtime.restore(cleared.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 2})?.format).toEqual({});
    expect(runtime.snapshot().format(sheetId, {row: 5, col: 2}).format?.bgColor).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [range(4, 2)]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{...c5, format: {bold: true}}]});
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({bold: true});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{...c5, format: {bold: null}}]});
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{...c5, input: "7"}]});
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({});
    await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [range(4, 2)]});
    expect(runtime.snapshot().cell(sheetId, c5)?.input).toBe("");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({});
    expect(runtime.snapshot().format(sheetId, c5).format?.bgColor).toBeUndefined();
    await runtime.execute({kind: "cells.write", sheetId, writes: [{...c5, input: "7"}, {...c5, input: ""}]});
    expect(runtime.snapshot().cell(sheetId, c5)?.input).toBe("");
    expect(runtime.snapshot().cell(sheetId, c5)?.format).toEqual({});
    expect(runtime.snapshot().format(sheetId, c5).format?.bgColor).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it("publishes the authored base separately from conditional styling and keeps inherited no-op patches sparse", async () => {
  const runtime = load();
  try {
    expect(runtime.snapshot().authoredFormat(sheetId, c5)).toEqual({bgColor: "#00ff00"});
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 9, col: 2})).toEqual({bgColor: "#0000ff"});
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{...c5, format: {bgColor: "#00FF00"}}]})).status).toBe("unchanged");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(4, 2)],
      condition: {type: "formula", formula: "=1=1"}, format: {bold: true}}});
    expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().format(sheetId, c5).format?.bold).toBe(true);
    expect(runtime.snapshot().authoredFormat(sheetId, c5)).toEqual({bgColor: "#00ff00"});
    await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [range(9, 0)]});
    expect(runtime.snapshot().cell(sheetId, {row: 9, col: 0})?.format).toEqual({});
    expect(runtime.snapshot().format(sheetId, {row: 9, col: 0}).format?.bgColor).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});
