import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookPivotInsertion} from "../workbook-pivot-insertion";
import {sampleWorkbookPivotFields} from "../workbook-pivot-recommended-layout";

/** Creates a recommended PivotTable from `rows` (header first) and returns its definition's layout. */
async function recommend(rows: readonly (readonly (string | number)[])[]) {
  const session = createWorkbookSession({rows: rows.length + 10, cols: 12}, () => {});
  await session.pasteText(rows.map(row => row.join("\t")).join("\n"));
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
  if (!model.enabled) throw new Error("Expected a source");
  expect((await insertion.submit({name: model.name, initialFieldPlacement: "recommended", destination: {kind: "newSheet", name: model.newSheetName}})).status).toBe("committed");
  const {rowFieldIds, columnFieldIds, filters, measures, dateGroupings} = session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  insertion.dispose(); session.dispose();
  return {rowFieldIds, columnFieldIds, filters, measures, dateGroupings};
}
const range = (count: number) => Array.from({length: count}, (_, index) => index);
const regions = ["East", "West", "North", "South"], products = ["Pens", "Ink", "Paper"], channels = ["Web", "Store"];
/** 40 rows: ID 1..40, Year 2023/2024, Region (4), Customer (30), Channel (2), Product (3), Amount (25 distinct, not all integers). */
const sales = [["ID", "Year", "Region", "Customer", "Channel", "Product", "Amount"],
  ...range(40).map(i => [i + 1, 2023 + i % 2, regions[i % 4]!, `C${i % 30}`, channels[i % 2]!, products[i % 3]!, 10 + i % 25 * 1.5])];

it("recommends up to two low-cardinality text rows, fewest distinct first, and Sum of the first amount", async () => {
  // ID (field-1) is ID-like and Year (field-2) year-like, so neither is summed; Customer (30 distinct) exceeds
  // min(50, 40 / 2) = 20; Region (4) is the third text field and is left out.
  expect(await recommend(sales)).toEqual({rowFieldIds: ["field-5", "field-6"], columnFieldIds: [], filters: [], dateGroupings: [],
    measures: [{id: "measure-1", sourceFieldId: "field-7", caption: "Sum of Amount", summarizeBy: "sum"}]});
});

it("allows a text row with exactly min(50, rows / 2) distinct values and not one more", async () => {
  const rows = [["Code", "Team", "Units"], ...range(40).map(i => [`K${i % 21}`, `T${i % 20}`, 1 + i % 7 * 2.5])];
  expect((await recommend(rows)).rowFieldIds).toEqual(["field-2"]);
});

it("keeps source order between text fields with the same distinct count", async () => {
  const rows = [["Beta", "Alpha", "Total"], ...range(30).map(i => [`B${i % 3}`, `A${(i + 1) % 3}`, 5 + i % 9 * 0.5])];
  expect((await recommend(rows)).rowFieldIds).toEqual(["field-1", "field-2"]);
});

it("applies the ID rule only from the minimum sample size", async () => {
  // Six rows: every value is a distinct dense integer key, but a sample this small is not evidence of an identifier.
  const keys = (count: number) => [["Name", "Key"], ...range(count).map(i => [`Rep ${i % 2}`, 1001 + i])];
  expect((await recommend(keys(6))).measures).toEqual([{id: "measure-1", sourceFieldId: "field-2", caption: "Sum of Key", summarizeBy: "sum"}]);
  // Nineteen rows: still below the minimum sample. Twenty: the key is ID-like and Count takes over.
  expect((await recommend(keys(19))).measures).toMatchObject([{sourceFieldId: "field-2", summarizeBy: "sum"}]);
  expect((await recommend(keys(20))).measures).toEqual([{id: "measure-1", sourceFieldId: "field-1", caption: "Count of Name", summarizeBy: "count"}]);
});

it("treats an integer key distinct in under 90% of sampled rows as an amount", async () => {
  // 40 rows of dense integers, 35 distinct (87.5%): not ID-like. 36 distinct (90%): ID-like.
  const rows = (distinct: number) => [["Region", "Key"], ...range(40).map(i => [regions[i % 4]!, 100 + i % distinct])];
  expect((await recommend(rows(35))).measures).toMatchObject([{sourceFieldId: "field-2", summarizeBy: "sum"}]);
  expect((await recommend(rows(36))).measures).toMatchObject([{sourceFieldId: "field-1", summarizeBy: "count"}]);
});

it("excludes dense integer keys but sums sparse integer and decimal amounts", async () => {
  // Every value distinct in 30 rows. Key 1..30 is dense; integer amounts spread over 87..3500 are not; decimals never are.
  const amounts = range(30).map(i => [120, 3500, 87, 940, 1210, 655][i % 6]! + i * 11);
  expect(amounts[29]! - Math.min(...amounts) + 1).toBeGreaterThan(60);
  const rows = [["Key", "Amount", "Price", "Region"], ...range(30).map(i => [i + 1, amounts[i]!, 1.25 + i * 0.5, regions[i % 3]!])];
  expect(await recommend(rows)).toMatchObject({rowFieldIds: ["field-4"], measures: [{sourceFieldId: "field-2", caption: "Sum of Amount", summarizeBy: "sum"}]});
  // Without the integer amount, the all-distinct decimal column is summed.
  const decimals = [["Key", "Price"], ...range(30).map(i => [i + 1, 1.25 + i * 0.5])];
  expect((await recommend(decimals)).measures).toEqual([{id: "measure-1", sourceFieldId: "field-2", caption: "Sum of Price", summarizeBy: "sum"}]);
  // Dense means a span of at most twice the distinct count: 30 keys 1..29 plus 60 span exactly 60 (ID-like); plus 61, 61 (summed).
  const spread = (last: number) => [["Key", "Price"], ...range(30).map(i => [i < 29 ? i + 1 : last, 1.5])];
  expect((await recommend(spread(60))).measures).toEqual([{id: "measure-1", sourceFieldId: "field-2", caption: "Sum of Price", summarizeBy: "sum"}]);
  expect((await recommend(spread(61))).measures).toEqual([{id: "measure-1", sourceFieldId: "field-1", caption: "Sum of Key", summarizeBy: "sum"}]);
});

it("marks distinct text as ID-like from the minimum sample size", async () => {
  const session = createWorkbookSession({rows: 40, cols: 6}, () => {});
  await session.pasteText(["Order\tRegion", ...range(25).map(i => `SO-${1000 + i * 37}\t${regions[i % 4]}`)].join("\n"));
  const fields = [{id: "order", name: "Order", kind: "text", sourceColumn: 0}, {id: "region", name: "Region", kind: "text", sourceColumn: 1}];
  const sample = (rows: number) => sampleWorkbookPivotFields(session.snapshot().workbook, "sheet-1", {start: {row: 1, col: 0}, end: {row: rows, col: 1}}, fields).stats;
  expect(sample(25).get("order")).toEqual({distinct: 25, idLike: true, yearLike: false});
  expect(sample(25).get("region")).toEqual({distinct: 4, idLike: false, yearLike: false});
  expect(sample(19).get("order")).toEqual({distinct: 19, idLike: false, yearLike: false});
  session.dispose();
});

it("skips year columns for Values but sums small integer quantities", async () => {
  const rows = [["Year", "Region", "Quantity"], ...range(40).map(i => [2020 + i % 3, regions[i % 4]!, 1 + i % 5])];
  expect(await recommend(rows)).toMatchObject({rowFieldIds: ["field-2"], measures: [{sourceFieldId: "field-3", caption: "Sum of Quantity", summarizeBy: "sum"}]});
  // Twelve distinct years in 40 rows are skipped; thirteen are summed.
  const years = (distinct: number, base = 2000) => [["Year", "Region"], ...range(40).map(i => [base + i % distinct, regions[i % 4]!])];
  expect((await recommend(years(12))).measures).toEqual([{id: "measure-1", sourceFieldId: "field-1", caption: "Count of Year", summarizeBy: "count"}]);
  expect((await recommend(years(13))).measures).toEqual([{id: "measure-1", sourceFieldId: "field-1", caption: "Sum of Year", summarizeBy: "sum"}]);
  // Years must lie within 1900..2100: the bounds are year-like, one past either is not.
  expect((await recommend(years(2, 2099))).measures).toMatchObject([{summarizeBy: "count"}]);
  expect((await recommend(years(2, 2100))).measures).toMatchObject([{summarizeBy: "sum"}]);
  expect((await recommend(years(2, 1900))).measures).toMatchObject([{summarizeBy: "count"}]);
  expect((await recommend(years(2, 1899))).measures).toMatchObject([{summarizeBy: "sum"}]);
  // Few distinct values that are not all integers are an amount.
  const prices = [["Region", "Price"], ...range(40).map(i => [regions[i % 4]!, [1950.5, 2000, 2010][i % 3]!])];
  expect((await recommend(prices)).measures).toMatchObject([{sourceFieldId: "field-2", summarizeBy: "sum"}]);
});

it("falls back to Count of the first field when no number qualifies", async () => {
  const rows = [["ID", "Year", "Region"], ...range(24).map(i => [i + 1, 2020 + i % 3, regions[i % 2]!])];
  expect(await recommend(rows)).toEqual({rowFieldIds: ["field-3"], columnFieldIds: [], filters: [], dateGroupings: [],
    measures: [{id: "measure-1", sourceFieldId: "field-1", caption: "Count of ID", summarizeBy: "count"}]});
});

it("reads only the bounded sample of rows", async () => {
  // Rows past the first 1000 data rows add 100 categories; the sample sees two.
  const rows = [["Category", "Amount"], ...range(1100).map(i => [i < 1000 ? `G${i % 2}` : `X${i}`, i % 10 + 0.5])];
  expect(await recommend(rows)).toMatchObject({rowFieldIds: ["field-1"], measures: [{sourceFieldId: "field-2", summarizeBy: "sum"}]});
});

it("is deterministic for the same source", async () => {
  expect(await recommend(sales)).toEqual(await recommend(sales));
});

it("caps row fields at 50 distinct values once half the rows allow more", async () => {
  // 120 rows: rows / 2 = 60, so the absolute cap of 50 decides.
  const rows = (categories: number) => [["Category", "Amount"], ...range(120).map(i => [`C${i % categories}`, i % 7 + 0.5])];
  expect((await recommend(rows(50))).rowFieldIds).toEqual(["field-1"]);
  expect((await recommend(rows(51))).rowFieldIds).toEqual([]);
});

it("samples exactly the first 1000 data rows", async () => {
  // A third category only on data row 1001: unseen. On row 1000 it is sampled and makes three.
  const rows = (row: number) => [["Kind", "Amount"], ...range(1001).map(i => [i === row - 1 ? "Z" : `K${i % 2}`, 1.5])];
  const sample = async (row: number) => {
    const session = createWorkbookSession({rows: 1010, cols: 4}, () => {});
    await session.pasteText(rows(row).map(cells => cells.join("\t")).join("\n"));
    const {rows: sampled, stats} = sampleWorkbookPivotFields(session.snapshot().workbook, "sheet-1", {start: {row: 1, col: 0}, end: {row: 1001, col: 1}},
      [{id: "kind", name: "Kind", kind: "text", sourceColumn: 0}]);
    session.dispose();
    return {sampled, distinct: stats.get("kind")!.distinct};
  };
  expect(await sample(1001)).toEqual({sampled: 1000, distinct: 2});
  expect(await sample(1000)).toEqual({sampled: 1000, distinct: 3});
});

it("marks text ID-like from 90% distinct", async () => {
  const session = createWorkbookSession({rows: 50, cols: 4}, () => {});
  const sample = async (distinct: number) => {
    await session.pasteText(["Order", ...range(40).map(i => `SO-${i % distinct}`)].join("\n"));
    return sampleWorkbookPivotFields(session.snapshot().workbook, "sheet-1", {start: {row: 1, col: 0}, end: {row: 40, col: 0}},
      [{id: "order", name: "Order", kind: "text", sourceColumn: 0}]).stats.get("order");
  };
  expect(await sample(35)).toEqual({distinct: 35, idLike: false, yearLike: false});
  expect(await sample(36)).toEqual({distinct: 36, idLike: true, yearLike: false});
  session.dispose();
});
