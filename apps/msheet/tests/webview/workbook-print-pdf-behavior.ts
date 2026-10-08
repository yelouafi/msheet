import {expect} from "bun:test";
import {mkdir} from "node:fs/promises";
import {join, resolve} from "node:path";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";
const appRoot = resolve(import.meta.dir, "../..");

interface PreviewMarker {
  xMm: number;
  yMm: number;
}

interface PreviewGeometry {
  contentLeftMm: number;
  contentTopMm: number;
  markerQuarter: PreviewMarker;
  markerScaleX: PreviewMarker;
  markerScaleY: PreviewMarker;
  pageCount: number;
  paperHeightMm: number;
  paperWidthMm: number;
}

async function runCommand(command: string[]): Promise<string> {
  const process = Bun.spawn({
    cmd: command,
    cwd: appRoot,
    stderr: "pipe",
    stdout: "pipe",
  });
  const stdoutPromise = new Response(process.stdout).text();
  const stderrPromise = new Response(process.stderr).text();
  const exitCode = await process.exited;
  const [stdout, stderr] = await Promise.all([stdoutPromise, stderrPromise]);
  if (exitCode !== 0) {
    throw new Error(`${command.join(" ")} failed (${exitCode}): ${stderr || stdout}`);
  }
  return stdout;
}

function findExecutable(candidates: Array<string | undefined>, label: string): string {
  for (const candidate of candidates) {
    if (candidate && Bun.file(candidate).size > 0) return candidate;
  }
  throw new Error(`${label} is required for the real print/PDF regression test.`);
}

function parsePdfInfo(output: string): { heightPt: number; pages: number; widthPt: number } {
  const pages = Number(output.match(/^Pages:\s+(\d+)/m)?.[1]);
  const pageSize = output.match(/^Page size:\s+([\d.]+) x ([\d.]+) pts/m);
  if (!Number.isFinite(pages) || !pageSize) {
    throw new Error(`Unable to parse pdfinfo output:\n${output}`);
  }
  return {
    heightPt: Number(pageSize[2]),
    pages,
    widthPt: Number(pageSize[1]),
  };
}

function findWordPosition(bboxHtml: string, word: string): PreviewMarker {
  const escaped = word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = bboxHtml.match(new RegExp(
    `<word xMin="([\\d.]+)" yMin="([\\d.]+)"[^>]*>${escaped}</word>`,
  ));
  if (!match) throw new Error(`Unable to find ${word} in PDF bounding boxes.`);
  return {
    xMm: Number(match[1]) * 25.4 / 72,
    yMm: Number(match[2]) * 25.4 / 72,
  };
}

async function findRenderedGridOrigin(ppmPath: string): Promise<PreviewMarker> {
  const bytes = new Uint8Array(await Bun.file(ppmPath).arrayBuffer());
  let offset = 0;
  const readToken = (): string => {
    while (offset < bytes.length) {
      if (bytes[offset] === 35) {
        while (offset < bytes.length && bytes[offset] !== 10) offset += 1;
      } else if ((bytes[offset] ?? 0) <= 32) {
        offset += 1;
      } else {
        break;
      }
    }
    const start = offset;
    while (offset < bytes.length && (bytes[offset] ?? 0) > 32) offset += 1;
    return new TextDecoder().decode(bytes.subarray(start, offset));
  };
  if (readToken() !== "P6") throw new Error("Expected a binary PPM print render.");
  const width = Number(readToken());
  const height = Number(readToken());
  if (readToken() !== "255") throw new Error("Expected an 8-bit PPM print render.");
  while (offset < bytes.length && (bytes[offset] ?? 0) <= 32) offset += 1;

  const rowCounts = new Uint32Array(height);
  const columnCounts = new Uint32Array(width);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const pixel = offset + ((y * width + x) * 3);
      if (
        (bytes[pixel] ?? 255) < 230
        || (bytes[pixel + 1] ?? 255) < 230
        || (bytes[pixel + 2] ?? 255) < 230
      ) {
        rowCounts[y] += 1;
        columnCounts[x] += 1;
      }
    }
  }
  const x = columnCounts.findIndex((count) => count > 20);
  const y = rowCounts.findIndex((count) => count > 80);
  if (x < 0 || y < 0) throw new Error("Unable to locate grid lines in the PDF render.");
  return {
    xMm: x * 25.4 / 72,
    yMm: y * 25.4 / 72,
  };
}

export async function exercisePrintPdfGeometry(view: Bun.WebView, origin: string) {
  const directory = resolve(appRoot, "../../.tmp/pdfs");
  await mkdir(directory, {recursive: true});
  const pdfPath = join(directory, "print-output-parity.pdf"), bboxPath = join(directory, "print-output-parity-bbox.html");
  const pngPrefix = join(directory, "print-output-parity-page"), ppmPrefix = join(directory, "print-output-parity-grid");
  const pdfinfo = findExecutable([Bun.which("pdfinfo") ?? undefined, "/opt/homebrew/bin/pdfinfo"], "pdfinfo");
  const pdftotext = findExecutable([Bun.which("pdftotext") ?? undefined, "/opt/homebrew/bin/pdftotext"], "pdftotext");
  const pdftoppm = findExecutable([Bun.which("pdftoppm") ?? undefined, "/opt/homebrew/bin/pdftoppm"], "pdftoppm");
  await view.navigate("about:blank");
  await view.cdp("Storage.clearDataForOrigin", {origin, storageTypes: "all"});
  const ui = await openWorkbookBrowser(view, origin);
  const runtime = createWorkbookRuntime({rows: 100, cols: 20}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Print PDF fixture"}})).status).toBe("committed");
    const rows = [["Quarter", "Value", "ScaleMarkerX"], ["Q1", "1250", ""], ["ScaleMarkerY", "", ""], ["SecondPage", "", ""], ["Q2", "1500", ""], ["EndMarker", "", ""]];
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      ...rows.flatMap((values, row) => values.flatMap((input, col) => input ? [{row, col, input}] : [])),
      {row: 20, col: 10, input: "SHOULD_NOT_PRINT"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {
      orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "custom", topMm: 14, rightMm: 16, bottomMm: 18, leftMm: 12},
      scaling: {kind: "percentage", percentage: 75}, printGridlines: true, printHeadings: false,
      printArea: [{start: {row: 0, col: 0}, end: {row: 5, col: 2}}], manualRowBreaks: [3]}})).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Print.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Print PDF fixture");
  await ui.value("Quarter");
  const before = await ui.document();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus();
    grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'p', ctrlKey: true, bubbles: true, cancelable: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy')`, "false");
  await ui.wait(`document.querySelectorAll('[data-testid="print-preview-page"]').length`, "2");
  const preview = await view.evaluate(`(() => {
    const pages = Array.from(document.querySelectorAll('[data-testid="print-preview-page"]')), page = pages[0], pageRect = page.getBoundingClientRect();
    const paperWidthMm = Number(page.dataset.paperWidthMm), paperHeightMm = Number(page.dataset.paperHeightMm);
    const marker = text => {const span = Array.from(page.querySelectorAll('[data-testid="print-cell-text"] span')).find(entry => entry.textContent.trim() === text);
      if (!span) throw Error('Missing preview marker: ' + text); const rect = span.getBoundingClientRect();
      return {xMm: (rect.left - pageRect.left) * paperWidthMm / pageRect.width, yMm: (rect.top - pageRect.top) * paperHeightMm / pageRect.height};};
    return {contentLeftMm: Number(page.dataset.contentLeftMm), contentTopMm: Number(page.dataset.contentTopMm), markerQuarter: marker('Quarter'),
      markerScaleX: marker('ScaleMarkerX'), markerScaleY: marker('ScaleMarkerY'), pageCount: pages.length, paperHeightMm, paperWidthMm};})()`) as PreviewGeometry;
  expect(preview).toMatchObject({contentLeftMm: 12, contentTopMm: 14, pageCount: 2, paperHeightMm: 297, paperWidthMm: 210});
  await view.evaluate(`document.fonts.ready.then(() => true)`);
  const pdf = await view.cdp("Page.printToPDF", {displayHeaderFooter: false, preferCSSPageSize: true, printBackground: true, transferMode: "ReturnAsBase64"}) as {data: string};
  await Bun.write(pdfPath, Buffer.from(pdf.data, "base64"));
  const info = parsePdfInfo(await runCommand([pdfinfo, "-box", pdfPath]));
  expect(info.pages).toBe(preview.pageCount);
  expect(info.widthPt * 25.4 / 72).toBeCloseTo(preview.paperWidthMm, 0);
  expect(info.heightPt * 25.4 / 72).toBeCloseTo(preview.paperHeightMm, 0);
  await runCommand([pdftotext, "-bbox-layout", pdfPath, bboxPath]);
  const bboxHtml = await Bun.file(bboxPath).text(), pdfQuarter = findWordPosition(bboxHtml, "Quarter"), pdfScaleX = findWordPosition(bboxHtml, "ScaleMarkerX"), pdfScaleY = findWordPosition(bboxHtml, "ScaleMarkerY");
  expect(pdfQuarter.xMm).toBeGreaterThanOrEqual(preview.contentLeftMm);
  expect(pdfQuarter.xMm).toBeCloseTo(preview.markerQuarter.xMm, 0);
  expect(pdfScaleX.xMm - pdfQuarter.xMm).toBeCloseTo(preview.markerScaleX.xMm - preview.markerQuarter.xMm, 0);
  expect(pdfScaleY.yMm - pdfQuarter.yMm).toBeCloseTo(preview.markerScaleY.yMm - preview.markerQuarter.yMm, 0);
  await runCommand([pdftoppm, "-r", "72", "-f", "1", "-l", "1", "-singlefile", pdfPath, ppmPrefix]);
  const gridOrigin = await findRenderedGridOrigin(`${ppmPrefix}.ppm`);
  expect(gridOrigin.xMm).toBeCloseTo(preview.contentLeftMm, 0); expect(gridOrigin.yMm).toBeCloseTo(preview.contentTopMm, 0);
  const firstPageText = await runCommand([pdftotext, "-f", "1", "-l", "1", pdfPath, "-"]), secondPageText = await runCommand([pdftotext, "-f", "2", "-l", "2", pdfPath, "-"]);
  expect(firstPageText).toContain("Quarter"); expect(firstPageText).not.toContain("SecondPage"); expect(secondPageText).toContain("SecondPage");
  expect(`${firstPageText}\n${secondPageText}`).not.toContain("SHOULD_NOT_PRINT");
  await runCommand([pdftoppm, "-png", "-r", "96", pdfPath, pngPrefix]);
  expect(await Bun.file(`${pngPrefix}-1.png`).exists()).toBe(true); expect(await Bun.file(`${pngPrefix}-2.png`).exists()).toBe(true);
  expect(await ui.document()).toEqual(before);
  await view.click('button[aria-label="Close print preview"]'); await ui.value("Quarter");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
}
