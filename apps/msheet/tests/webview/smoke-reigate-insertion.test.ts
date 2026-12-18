import {expect, test} from "bun:test";
import {mkdir, mkdtemp, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join, resolve} from "node:path";
import {readXlsx} from "@msheet/xlsx";
import {importedInsertionBrowser} from "./imported-insertion-browser";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";

test("Reigate safe insertion preserves every asset through production UI, exact history, native and XLSX continued editing", async () => {
  const server = await startCompiledWorkbookServer(), downloads = await mkdtemp(join(tmpdir(), "msheet-reigate-insertion-"));
  const output = resolve(import.meta.dir, "../../../../.tmp/safe-insertion");
  await mkdir(output, {recursive: true});
  try {
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin);
    const source = resolve(import.meta.dir, "../../../../packages/workbook-xlsx/test-data/imported-insertion/reigate-assets.xlsx");
    expect(new Bun.CryptoHasher("sha256").update(await Bun.file(source).arrayBuffer()).digest("hex")).toBe("b86560a2d97a2999bb1b6be83e50848bc7440b41de21bcf0e280d23bc220dde1");
    await ui.open(source);
    const original = await ui.document(), id = original.sheetOrder[0], cells = original.sheets[id].cells;
    expect(original.sheets[id]).toMatchObject({name: "Asset Register Dataset November", gridRows: 483, gridCols: 26});
    expect(cells).toHaveLength(8562);
    const ids = cells.filter(cell => cell.col === 1 && cell.row > 0).sort((a, b) => a.row - b.row).map(cell => cell.data.content);
    expect(ids).toHaveLength(474); expect(new Set(ids.map(content => content.kind === "literal" ? content.value : null)).size).toBe(474);
    const preserve = async (columnOffset = 0) => {
      const document = await ui.document(), current = new Map(document.sheets[id].cells.map(cell => [`${cell.row},${cell.col}`, cell.data.content]));
      for (const cell of cells) expect(current.get(`${cell.row >= 2 ? cell.row + 1 : cell.row},${cell.col + columnOffset}`)).toEqual(cell.data.content);
      expect(document.sheets[id].cells.filter(cell => cell.col === 1 + columnOffset && cell.row > 0 && cell.row !== 2).sort((a, b) => a.row - b.row).map(cell => cell.data.content)).toEqual(ids);
      return document;
    };
    const summary = async (expected: number, col = 22, formula = '=COUNTIF(H2:H483,"Banstead")') => {
      const document = await ui.document();
      expect(document.sheets[id].cells.find(cell => cell.row === 1 && cell.col === col)?.data.content).toEqual({kind: "formula", formula});
      expect(document.results.cells[id].find(cell => cell.row === 1 && cell.col === col)?.data.value).toEqual({kind: "number", value: expected});
    };
    await ui.edit("W1", "Banstead assets"); await ui.edit("W2", '=COUNTIF(H2:H482,"Banstead")');
    await summary(74, 22, '=COUNTIF(H2:H482,"Banstead")');
    const before = await ui.document();
    await ui.goTo("A3"); await ui.command("insert-rows-above", "Insert rows above");
    const grown = await preserve(); expect(grown.sheets[id]).toMatchObject({gridRows: 484, gridCols: 26});
    expect(grown.sheets[id].cells).toHaveLength(8564);
    expect(grown.sheets[id].cells.find(cell => cell.row === 483 && cell.col === 0)?.data.content).toMatchObject({input: "Returned 474 rows (from 1 to 474) of 556 rows."});
    await summary(74);
    await ui.history(); expect(await ui.document()).toEqual(before);
    await ui.history(true); expect(await ui.document()).toEqual(grown);
    await ui.goTo("A3"); await ui.command("insert-columns-left", "Insert columns left");
    const columns = await preserve(1); expect(columns.sheets[id]).toMatchObject({gridRows: 484, gridCols: 27});
    await summary(74, 23, '=COUNTIF(I2:I483,"Banstead")');
    await ui.history(); expect(await ui.document()).toEqual(grown);
    await ui.history(true); expect(await ui.document()).toEqual(columns);
    // Persist the grown column dimension too, then restore the row-only journey.
    const columnNative = await ui.download(downloads, ".msheet", "file-save-copy", "Save copy");
    await ui.open(columnNative); expect(await ui.document()).toEqual(columns);
    await ui.goTo("A3"); await ui.command("delete-columns", "Delete columns");
    // Deletion retains dimensions, by policy. Summary returns to W2.
    await preserve(); await summary(74);
    for (const [reference, input] of [["A3", "777000001"], ["B3", "MSHEET-PILOT"], ["C3", "Pilot test asset"], ["H3", "Banstead"]]) await ui.edit(reference, input);
    await preserve(); await summary(75);
    await rm(columnNative);
    const authored = await ui.document(), native = await ui.download(downloads, ".msheet", "file-save-copy", "Save copy");
    // Both downloads share their names with files opened earlier (the first native download, the source XLSX).
    await ui.open(native, "Keep both"); expect(await ui.document()).toEqual(authored);
    expect((await ui.document()).sheets[id]).toMatchObject({gridRows: 484, gridCols: 27});
    await ui.edit("H3", "Redhill"); await summary(74);
    const external = await ui.download(downloads, ".xlsx", "file-download-xlsx", "XLSX");
    const parsed = await readXlsx(new Uint8Array(await Bun.file(external).arrayBuffer()));
    expect(parsed.workbook.sheets[0].cells.find(cell => cell.row === 483 && cell.col === 0)?.value).toEqual({kind: "string", value: "Returned 474 rows (from 1 to 474) of 556 rows."});
    expect(parsed.workbook.sheets[0].cells.find(cell => cell.row === 1 && cell.col === 22)?.formula).toMatchObject({expression: 'COUNTIF(H2:H483,"Banstead")'});
    await ui.open(external, "Keep both"); await preserve(); await summary(74);
    expect((await ui.document()).sheets[id]).toMatchObject({gridRows: 484, gridCols: 26});
    await ui.edit("H3", "Banstead"); await summary(75); await preserve();
    const final = await ui.document(); await view.reload(); await ui.saved(); expect(await ui.document()).toEqual(final);
    await ui.goTo("A3"); await Bun.write(resolve(output, "reigate-insertion.png"), await view.screenshot({format: "png"}));
  } finally {server.server.stop(true); await rm(downloads, {recursive: true, force: true});}
}, 120000);
