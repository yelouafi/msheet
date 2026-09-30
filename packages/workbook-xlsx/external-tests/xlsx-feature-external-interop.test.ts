import {createInteropCoreWorkbook} from "../src/__tests__/fixtures/runtime-interop-core";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../src/runtime";
import {createInteropDateGroupedPivot} from "../src/__tests__/fixtures/runtime-interop-pivot";
import {createInteropChartWorkbook} from "../src/__tests__/fixtures/runtime-interop-charts";
import {createInteropImageWorkbook} from "../src/__tests__/fixtures/runtime-interop-image";
import {createInteropSettingsWorkbook} from "../src/__tests__/fixtures/runtime-interop-settings";
import {createInteropReferenceWorkbook} from "../src/__tests__/fixtures/runtime-interop-references";
import {createInteropAnnotationWorkbook} from "../src/__tests__/fixtures/runtime-interop-annotations";
import { execFile } from "node:child_process";
import { existsSync, mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { getCellBorderStyle } from "@msheet/core/borders";
import {
  createOoxmlPackage,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import {
  parseXlsxWorkbook,
  serializeXlsxWorkbook,
} from "../src/index";
import { createPivotTableImportFixture } from "./xlsx-pivot-import-fixture";

const run = promisify(execFile);
const repoRoot = fileURLToPath(new URL("../../../", import.meta.url));
const validatorProject = join(
  repoRoot,
  "tools/openxml-validator/openxml-validator.csproj",
);

let scratchDirectory = "";
let workbookPath = "";
let themedWorkbookPath = "";
let validationWorkbookPath = "";
let hyperlinkWorkbookPath = "";
let noteWorkbookPath = "";
let threadedCommentWorkbookPath = "";
let printWorkbookPath = "";
let protectionWorkbookPath = "";
let chartWorkbookPath = "";
let imageWorkbookPath = "";
let pivotWorkbookPath = "";
let pivotRoundTripWorkbookPath = "";
let pivotChartWorkbookPath = "";
let pivotAdvancedWorkbookPath = "";
let pivotGroupingWorkbookPaths: string[] = [];

beforeAll(async () => {
  scratchDirectory = mkdtempSync(join(tmpdir(), "msheet-xlsx-feature-"));
  workbookPath = join(scratchDirectory, "msheet-core.xlsx");
  const serialized = await createInteropCoreWorkbook();
  expect(serialized.warnings.map((warning) => warning.code)).toEqual(["dimensions-approximated"]);
  writeFileSync(workbookPath, serialized.bytes);

  const validationSerialized = await createInteropReferenceWorkbook("validation");
  expect(validationSerialized.warnings).toEqual([]);
  validationWorkbookPath = join(scratchDirectory, "msheet-validation.xlsx");
  writeFileSync(validationWorkbookPath, validationSerialized.bytes);
  const hyperlinkSerialized = await createInteropReferenceWorkbook("hyperlinks");
  expect(hyperlinkSerialized.warnings).toEqual([]);
  hyperlinkWorkbookPath = join(scratchDirectory, "msheet-hyperlinks.xlsx");
  writeFileSync(hyperlinkWorkbookPath, hyperlinkSerialized.bytes);

  const noteSerialized = await createInteropAnnotationWorkbook("notes");
  expect(noteSerialized.warnings).toEqual([]);
  noteWorkbookPath = join(scratchDirectory, "msheet-notes.xlsx");
  writeFileSync(noteWorkbookPath, noteSerialized.bytes);
  const threadedCommentSerialized = await createInteropAnnotationWorkbook("threaded-comments");
  expect(threadedCommentSerialized.warnings).toEqual([]);
  threadedCommentWorkbookPath = join(scratchDirectory, "msheet-threaded-comments.xlsx");
  writeFileSync(threadedCommentWorkbookPath, threadedCommentSerialized.bytes);

  const printSerialized = await createInteropSettingsWorkbook("print");
  expect(printSerialized.warnings).toEqual([]);
  printWorkbookPath = join(scratchDirectory, "msheet-print-settings.xlsx");
  writeFileSync(printWorkbookPath, printSerialized.bytes);
  const protectionSerialized = await createInteropSettingsWorkbook("protection");
  expect(protectionSerialized.warnings).toEqual([]);
  protectionWorkbookPath = join(scratchDirectory, "msheet-protection.xlsx");
  writeFileSync(protectionWorkbookPath, protectionSerialized.bytes);

  const chartSerialized = await createInteropChartWorkbook();
  expect(chartSerialized.warnings).toEqual([
    {code: "charts", message: "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.", sheetName: "Chart Data"},
    {code: "charts", message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.", sheetName: "Chart Data"},
  ]);
  const chartArchive = await readOoxmlArchive(chartSerialized.bytes);
  const chartXml = [...chartArchive.parts]
    .filter(([name]) => /^xl\/charts\/chart\d+\.xml$/.test(name))
    .map(([, bytes]) => new TextDecoder().decode(bytes))
    .join("\n");
  expect(chartXml).toContain("<c:strCache>");
  expect(chartXml).toContain("<c:numCache>");
  expect(chartXml).toContain("<c:ptCount val=\"3\"/>");
  const chartThemeSourcePath = join(
    repoRoot,
    "packages/xlsx/test-data/xlsx-corpus/apache-poi/WithVariousData.xlsx",
  );
  const chartThemeSource = await readOoxmlArchive(readFileSync(chartThemeSourcePath));
  const themeBytes = chartThemeSource.parts.get("xl/theme/theme1.xml");
  expect(themeBytes).toBeDefined();
  const lineChartPart = [...chartArchive.parts].find(([name, bytes]) => (
    /^xl\/charts\/chart\d+\.xml$/.test(name)
    && new TextDecoder().decode(bytes).includes('val="2563EB"')
  ));
  expect(lineChartPart).toBeDefined();
  const lineChartXml = new TextDecoder().decode(lineChartPart![1])
    .replace(
      /<a:solidFill\b[^>]*><a:srgbClr val="2563EB"\/><\/a:solidFill>/,
      '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst>'
        + '<a:gs pos="0"><a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr></a:gs>'
        + '<a:gs pos="100000"><a:sysClr val="windowText" lastClr="2563EB">'
        + '<a:lumMod val="80000"/></a:sysClr></a:gs>'
        + '</a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>',
    )
    .replace(
      /<a:solidFill\b[^>]*><a:srgbClr val="FFFFFF"\/><\/a:solidFill>/,
      '<a:pattFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="pct25">'
        + '<a:fgClr><a:prstClr val="white"><a:lumMod val="90000"/>'
        + '<a:lumOff val="5000"/></a:prstClr></a:fgClr>'
        + '<a:bgClr><a:srgbClr val="F8FAFC"/></a:bgClr>'
        + '</a:pattFill>',
    );
  expect(lineChartXml).toContain("<a:schemeClr");
  expect(lineChartXml).toContain("<a:sysClr");
  expect(lineChartXml).toContain("<a:prstClr");
  expect(lineChartXml).toContain("<a:lumMod");
  expect(lineChartXml).toContain("<a:lumOff");
  expect(lineChartXml).toContain("<a:gradFill");
  expect(lineChartXml).toContain("<a:pattFill");
  const workbookRelationshipsPart = "xl/_rels/workbook.xml.rels";
  const contentTypesPart = "[Content_Types].xml";
  const workbookRelationshipsXml = new TextDecoder().decode(
    chartArchive.parts.get(workbookRelationshipsPart),
  ).replace(
    "</Relationships>",
    '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>',
  );
  const contentTypesXml = new TextDecoder().decode(chartArchive.parts.get(contentTypesPart)).replace(
    "</Types>",
    '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
  );
  const themedChartArchive = createOoxmlPackage([
    ...[...chartArchive.parts].filter(([name]) => (
      name !== lineChartPart![0]
      && name !== workbookRelationshipsPart
      && name !== contentTypesPart
    )),
    [lineChartPart![0], new TextEncoder().encode(lineChartXml)],
    [workbookRelationshipsPart, new TextEncoder().encode(workbookRelationshipsXml)],
    [contentTypesPart, new TextEncoder().encode(contentTypesXml)],
    ["xl/theme/theme1.xml", themeBytes!],
  ]);
  const themedChartBytes = await writeOoxmlArchive(themedChartArchive);
  const themeParsed = await parseXlsxWorkbook(themedChartBytes);
  expect(themeParsed.warnings).toContainEqual(expect.objectContaining({ code: "charts" }));
  chartWorkbookPath = join(scratchDirectory, "msheet-charts.xlsx");
  writeFileSync(chartWorkbookPath, themedChartBytes);

  const themedSourcePath = join(
    repoRoot,
    "packages/xlsx/test-data/xlsx-corpus/apache-poi/WithVariousData.xlsx",
  );
  const themedSource = await parseXlsxWorkbook(readFileSync(themedSourcePath));
  const themedSheet = themedSource.state.sheets[themedSource.state.sheetOrder[0]!]!;
  expect(themedSheet.cells["3,2"]?.format).toMatchObject({
    underline: true,
    textColor: "#0000ff",
  });
  expect(themedSource.state.namedRanges?.ALLANUMBERS).toMatchObject({
    name: "AllANumbers",
    comment: "All the numbers in A",
  });
  themedWorkbookPath = join(scratchDirectory, "msheet-themed.xlsx");
  const themedSerialized = await serializeXlsxWorkbook(themedSource.state);
  writeFileSync(themedWorkbookPath, themedSerialized.bytes);
  pivotWorkbookPath = join(scratchDirectory, "msheet-pivot-import.xlsx");
  const pivotImportBytes = await writeOoxmlArchive(createPivotTableImportFixture());
  writeFileSync(pivotWorkbookPath, pivotImportBytes);
  const pivotImported = await parseXlsxWorkbook(pivotImportBytes);
  pivotRoundTripWorkbookPath = join(scratchDirectory, "msheet-pivot-roundtrip.xlsx");
  writeFileSync(
    pivotRoundTripWorkbookPath,
    (await serializeXlsxWorkbook(pivotImported.state)).bytes,
  );
  const pivotChartState = structuredClone(pivotImported.state);
  pivotChartState.sheetObjects = {
    "pivot-chart": {
      id: "pivot-chart",
      kind: "chart",
      name: "Sales PivotChart",
      sheetId: "sheet-2",
      anchor: {
        cell: { row: 2, col: 9 },
        offsetX: 0,
        offsetY: 0,
        width: 520,
        height: 340,
      },
      zIndex: 1,
      chart: {
        type: "column",
        pivotChart: true,
        source: {
          kind: "pivotTableResult",
          orientation: "columns",
          pivotTableId: "xlsx-pivot-table-2-1",
        },
        title: "Sales by region",
      },
    },
  };
  pivotChartWorkbookPath = join(scratchDirectory, "msheet-pivot-chart.xlsx");
  const pivotChartSerialized = await serializeXlsxWorkbook(pivotChartState);
  expect(pivotChartSerialized.warnings).toEqual([]);
  writeFileSync(pivotChartWorkbookPath, pivotChartSerialized.bytes);

  const advancedPivotState = structuredClone(pivotImported.state);
  const advancedPivot = advancedPivotState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  const advancedMeasureId = advancedPivot.definition.measures[0]!.id;
  advancedPivotState.pivotTables![advancedPivot.id] = {
    ...advancedPivot,
    definition: {
      ...advancedPivot.definition,
      filters: [{
        id: "advanced-label",
        kind: "label",
        fieldId: "xlsx-pivot-source-1:field:1",
        operator: "beginsWith",
        value: "E",
      }, {
        id: "advanced-value",
        kind: "value",
        fieldId: "xlsx-pivot-source-1:field:2",
        measureId: advancedMeasureId,
        operator: "greaterThanOrEqual",
        value: { kind: "number", value: 10 },
      }, {
        id: "advanced-rank",
        kind: "rank",
        fieldId: "xlsx-pivot-source-1:field:1",
        measureId: advancedMeasureId,
        direction: "top",
        count: 2,
      }],
      sort: [{
        fieldId: "xlsx-pivot-source-1:field:2",
        direction: "descending",
        by: { kind: "value", measureId: advancedMeasureId },
      }],
    },
  };
  pivotAdvancedWorkbookPath = join(scratchDirectory, "msheet-pivot-advanced.xlsx");
  writeFileSync(
    pivotAdvancedWorkbookPath,
    (await serializeXlsxWorkbook(advancedPivotState)).bytes,
  );

  const manualGroupingState = structuredClone(pivotImported.state);
  const manualPivot = manualGroupingState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  manualGroupingState.pivotTables![manualPivot.id] = {
    ...manualPivot,
    definition: {
      ...manualPivot.definition,
      columnFieldIds: [],
      manualGroupings: [{
        fieldId: "xlsx-pivot-source-1:field:1",
        fieldName: "Region Groups",
        groups: [{
          id: "all-regions",
          name: "All Regions",
          items: ["East", "West"],
        }],
      }],
    },
  };
  const numericGroupingState = structuredClone(pivotImported.state);
  const numericPivot = numericGroupingState.pivotTables?.["xlsx-pivot-table-2-1"]!;
  numericGroupingState.pivotTables![numericPivot.id] = {
    ...numericPivot,
    definition: {
      ...numericPivot.definition,
      rowFieldIds: ["xlsx-pivot-source-1:field:4"],
      columnFieldIds: [],
      numericGroupings: [{
        fieldId: "xlsx-pivot-source-1:field:4",
        start: { kind: "number", value: 10 },
        end: { kind: "number", value: 40 },
        step: { kind: "number", value: 10 },
      }],
    },
  };
  const dateGrouped = await createInteropDateGroupedPivot(pivotImportBytes);
  expect(dateGrouped.warnings).toEqual([]);
  pivotGroupingWorkbookPaths = await Promise.all([
    ["manual", manualGroupingState],
    ["numeric", numericGroupingState],
  ].map(async ([name, state]) => {
    const path = join(scratchDirectory, `msheet-pivot-${name}-grouping.xlsx`);
    writeFileSync(path, (await serializeXlsxWorkbook(state)).bytes);
    return path;
  }));

  const dateGroupingPath = join(scratchDirectory, "msheet-pivot-date-grouping.xlsx");
  writeFileSync(dateGroupingPath, dateGrouped.bytes);
  pivotGroupingWorkbookPaths.push(dateGroupingPath);

  imageWorkbookPath = join(scratchDirectory, "msheet-images.xlsx");
  const imageSerialized = await createInteropImageWorkbook();
  expect(imageSerialized.warnings).toEqual([]);
  writeFileSync(imageWorkbookPath, imageSerialized.bytes);
});

afterAll(() => {
  if (scratchDirectory && process.env.MSHEET_KEEP_FIRST_PARTY_INTEROP !== "1") {
    rmSync(scratchDirectory, { recursive: true, force: true });
  }
});

describe("XLSX feature external consumers", () => {
  it("passes Microsoft Open XML SDK validation", async () => {
    await run(process.env.DOTNET_BIN ?? "dotnet", [
      "run",
      "--project",
      validatorProject,
      "--",
      workbookPath,
      themedWorkbookPath,
      validationWorkbookPath,
      hyperlinkWorkbookPath,
      noteWorkbookPath,
      threadedCommentWorkbookPath,
      printWorkbookPath,
      protectionWorkbookPath,
      chartWorkbookPath,
      imageWorkbookPath,
      pivotWorkbookPath,
      pivotRoundTripWorkbookPath,
      pivotChartWorkbookPath,
      pivotAdvancedWorkbookPath,
      ...pivotGroupingWorkbookPaths,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });
  }, 60_000);

  it("opens, resaves, and reimports an embedded worksheet image in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-image-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-image-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      imageWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-images.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const image = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.kind === "image",
    );
    expect(image).toMatchObject({
      kind: "image",
      image: {
        contentType: "image/png",
        description: "One-pixel interoperability fixture",
      },
    });
    expect(image?.kind === "image" && image.image.data.startsWith("iVBORw0KGgo"))
      .toBe(true);
  }, 60_000);

  it("opens, resaves, and reimports a PivotTable in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotRoundTripWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-pivot-roundtrip.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    expect(Object.values(parsed.state.pivotTables ?? {})).toEqual([
      expect.objectContaining({ name: "Sales Pivot", sourceId: "xlsx-pivot-source-1" }),
    ]);
    const imported = await parseRuntimeXlsxWorkbook(readFileSync(outputPath), {}, {time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const report = loaded.runtime.snapshot().pivotReports().find(pivot => pivot.name === "Sales Pivot");
      expect(report).toBeDefined();
      expect(report?.range).toBeDefined();
      expect(report?.range).not.toBeNull();
    } finally {loaded.runtime.dispose();}
  }, 60_000);

  it("pins LibreOffice dropping PivotCharts while retaining their PivotTables", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-chart-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-chart-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotChartWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-pivot-chart.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    expect(parsed.state.pivotTables?.["xlsx-pivot-table-2-1"])
      .toMatchObject({ name: "Sales Pivot" });
    expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([]);
  }, 60_000);

  it("pins LibreOffice normalization of advanced PivotTable filters", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-advanced-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-advanced-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotAdvancedWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-pivot-advanced.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const definition = parsed.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition;
    expect(definition?.filters).toEqual([]);
    expect(definition?.sort).toEqual([]);
  }, 60_000);

  it("opens, resaves, and reimports a manually grouped PivotTable in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-pivot-grouping-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-pivot-grouping-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      pivotGroupingWorkbookPaths[0]!,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-pivot-manual-grouping.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    expect(parsed.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition.manualGroupings)
      .toEqual([expect.objectContaining({
        fieldId: "xlsx-pivot-source-1:field:1",
        fieldName: "Region2",
        groups: [expect.objectContaining({ name: "All Regions", items: ["East", "West"] })],
      })]);
  }, 60_000);

  it("opens and resaves all eight base chart families in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-chart-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-chart-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      chartWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-charts.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    expect(Object.values(parsed.state.sheetObjects ?? {}).map((object) => object.chart?.type))
      .toEqual(["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble"]);
    const lineChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "line",
    );
    expect(lineChart?.chart).toMatchObject({
      axes: {
        primaryCategory: { axisType: "date", labelRotation: -30, reverse: true },
        primaryValue: { logarithmic: true, logBase: 10, maximum: 100, minimum: 1 },
      },
      dataLabels: true,
      titleOptions: {
        style: {
          bold: true,
          color: "#1e3a8a",
          fontFamily: "Aptos Display",
          fontSize: 16,
        },
      },
    });
    const comboChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "column",
    );
    expect(comboChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { labelRotation: -30, reverse: true },
        secondaryValue: { maximum: 10, minimum: 0, numberFormat: "0.0" },
      },
    });
    expect(comboChart?.chart?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "column",
    }))).toEqual([
      { axisGroup: "primary", chartType: "column" },
      { axisGroup: "secondary", chartType: "line" },
    ]);
    const horizontalComboChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "bar",
    );
    expect(horizontalComboChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { reverse: true },
        secondaryValue: { maximum: 10, minimum: 0 },
      },
    });
    expect(horizontalComboChart?.chart?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "bar",
    }))).toEqual([
      { axisGroup: "primary", chartType: "bar" },
      { axisGroup: "secondary", chartType: "line" },
    ]);
    const scatterOverlayChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "area",
    );
    expect(scatterOverlayChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { maximum: 4, minimum: 0 },
        secondaryValue: { maximum: 10, minimum: 0 },
      },
    });
    expect(scatterOverlayChart?.chart?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "area",
    }))).toEqual([
      { axisGroup: "primary", chartType: "area" },
      { axisGroup: "secondary", chartType: "scatter" },
    ]);
    const scatterChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "scatter",
    );
    expect(scatterChart?.chart).toMatchObject({
      axes: {
        secondaryCategory: { maximum: 4, minimum: 0 },
        secondaryValue: { maximum: 10, minimum: 0 },
      },
    });
    expect(scatterChart?.chart?.series?.map((series) => series.axisGroup ?? "primary"))
      .toEqual(["primary", "secondary"]);
    const bubbleChart = Object.values(parsed.state.sheetObjects ?? {}).find(
      (object) => object.chart?.type === "bubble",
    );
    expect(bubbleChart?.chart?.series?.[0]).toMatchObject({
      xValuesSource: {
        range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
      },
      bubbleSizeSource: {
        range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      },
    });
  }, 60_000);

  it("opens and resaves external, range, and named-range hyperlinks in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-hyperlink-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-hyperlink-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      hyperlinkWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-hyperlinks.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const links = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(links.cells["0,0"]?.hyperlink).toMatchObject({
      kind: "external",
      target: "https://example.com/msheet",
    });
    expect(links.cells["1,0"]?.hyperlink).toMatchObject({
      kind: "range",
      sheetId: "sheet-2",
      range: { start: { row: 2, col: 1 }, end: { row: 3, col: 2 } },
    });
    expect(links.cells["2,0"]?.hyperlink).toMatchObject({
      kind: "namedRange",
      name: "NamedDestination",
    });
  }, 60_000);

  it("opens and resaves single-author cell notes in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-note-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-note-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      noteWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-notes.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const notes = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(notes.cells["0,0"]?.note).toEqual({
      author: "Ada Lovelace",
      text: "First line\nSecond line — preserved",
    });
    expect(notes.cells["3,2"]?.note).toEqual({
      author: "Grace Hopper",
      text: "Note on an empty cell",
    });
  }, 60_000);

  it("opens and resaves a workbook containing threaded comments in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-threaded-comment-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-threaded-comment-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      threadedCommentWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-threaded-comments.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(sheet.cells["0,0"]?.input).toBe("Reviewed value");
    expect(sheet.cells["0,0"]?.commentThread).toBeUndefined();
  }, 60_000);

  it("opens and resaves practical print settings in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-print-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-print-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      printWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-print-settings.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const settings = parsed.state.sheets[parsed.state.sheetOrder[0]!]!.printSettings!;
    expect(settings).toMatchObject({
      orientation: "landscape",
      paperSize: { kind: "preset", id: "a3" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: true,
      printArea: [
        { start: { row: 0, col: 0 }, end: { row: 10, col: 4 } },
        { start: { row: 12, col: 5 }, end: { row: 20, col: 7 } },
      ],
      manualRowBreaks: [8, 16],
      manualColumnBreaks: [4],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: {
          left: { kind: "text", text: "Internal report" },
          center: { kind: "sheet-name" },
        },
        footer: {
          center: { kind: "page-number" },
          right: { kind: "page-count" },
        },
      },
    });
  }, 60_000);

  it("opens and resaves worksheet and cell protection in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-protection-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-protection-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      protectionWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-protection.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(sheet.protection?.permissions).toMatchObject({
      selectLockedCells: false,
      selectUnlockedCells: true,
      formatCells: true,
      sort: true,
      autoFilter: true,
    });
    expect(sheet.protection?.editableRanges).toEqual([{
      name: "OpenInputs",
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 2, col: 2 } }],
      access: { kind: "open" },
    }]);
    expect(sheet.cells["0,0"]?.format).toMatchObject({ locked: false });
    expect(sheet.cells["1,0"]?.format).toMatchObject({
      locked: true,
      hiddenFormula: true,
    });
  }, 60_000);

  it("opens and resaves standard and x14 validations in LibreOffice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-validation-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-validation-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      validationWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-validation.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const validation = await parseXlsxWorkbook(readFileSync(outputPath));
    const validationSheet = validation.state.sheets[validation.state.sheetOrder[0]!]!;
    expect(validationSheet.dataValidationRules?.map((rule) => rule.condition)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          kind: "number",
          mode: "wholeNumber",
          operator: "greaterThan",
          operand: { kind: "literal", value: 0 },
        }),
        {
          kind: "list",
          source: {
            kind: "range",
            sheetId: "sheet-2",
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
          },
        },
      ]),
    );
  }, 60_000);

  it("opens and resaves in LibreOffice without losing the core slice", async () => {
    const outputDirectory = join(scratchDirectory, "libreoffice-output");
    const profileDirectory = join(scratchDirectory, "libreoffice-profile");
    mkdirSync(outputDirectory);
    mkdirSync(profileDirectory);
    await run(process.env.SOFFICE_BIN ?? "soffice", [
      "--headless",
      `-env:UserInstallation=${pathToFileURL(profileDirectory).href}`,
      "--convert-to",
      "xlsx",
      "--outdir",
      outputDirectory,
      workbookPath,
      themedWorkbookPath,
    ], {
      cwd: repoRoot,
      maxBuffer: 4 * 1024 * 1024,
    });

    const outputPath = join(outputDirectory, "msheet-core.xlsx");
    expect(existsSync(outputPath)).toBe(true);
    const parsed = await parseXlsxWorkbook(readFileSync(outputPath));
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
    expect(parsed.state.sheetOrder.map((id) => parsed.state.sheets[id]?.name))
      .toEqual(["Core Data", "Archive"]);
    expect(sheet.cells["3,0"]).toMatchObject({
      input: "=SUM(A2:A3)",
      value: { kind: "number", value: 20 },
    });
    expect(sheet.frozenRows).toBe(1);
    expect(sheet.frozenColumns).toBe(1);
    expect(sheet.tabColor).toBe("#7c3aed");
    expect(sheet.filters).toMatchObject({
      range: { start: { row: 0, col: 4 }, end: { row: 2, col: 5 } },
    });
    expect(sheet.filters?.criteria[4]).toEqual({ type: "oneOf", values: ["East"] });
    expect(sheet.rowGroups).toMatchObject([{ start: 10, end: 11, collapsed: true }]);
    expect(sheet.columnGroups).toMatchObject([{ start: 6, end: 7, collapsed: false }]);
    expect(sheet.conditionalFormats?.map((rule) => rule.condition)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          type: "cellValue",
          operator: "greaterThan",
          value: 10,
        }),
        expect.objectContaining({
          type: "colorScale",
          minColor: "#f8696b",
          midColor: "#ffeb84",
          maxColor: "#63be7b",
        }),
        { type: "text", operator: "equalTo", value: "Tea" },
      ]),
    );
    // LibreOffice drops the Office 2010 color extension but retains the
    // deliberately emitted standard data-bar fallback.
    expect(sheet.conditionalFormats?.map((rule) => rule.condition)).toContainEqual({
      type: "dataBar",
      color: "#2563eb",
      showValue: false,
    });
    expect(Object.values(parsed.state.tables ?? {})).toContainEqual(expect.objectContaining({
      name: "CoreSales",
      sheetId: "sheet-1",
      range: { start: { row: 0, col: 1 }, end: { row: 3, col: 2 } },
      showTotals: true,
      columns: [
        expect.objectContaining({ name: "Product" }),
        expect.objectContaining({ name: "Amount", total: { function: "sum" } }),
      ],
      filter: {
        criteria: { 1: { type: "oneOf", values: ["Tea"] } },
      },
    }));
    expect(sheet.cells["0,0"]?.format).toMatchObject({
      bold: true,
      italic: true,
      textColor: "#166534",
      bgColor: "#dcfce7",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
    });
    expect(sheet.cells["1,0"]?.format?.displayFormat.replace(/\\\$/g, "$"))
      .toBe("$#,##0.00");
    expect(sheet.cells["4,0"]?.source).toMatchObject({ kind: "temporal", temporalKind: "date" });
    expect(sheet.cells["8,0"]).toMatchObject({
      spill: { kind: "anchor", width: 2, height: 2 },
      value: { kind: "number", value: 10 },
    });
    expect(sheet.cells["8,1"]).toMatchObject({
      spill: { kind: "child", anchor: { row: 8, col: 0 } },
      value: { kind: "number", value: 15 },
    });
    expect(sheet.cells["9,0"]?.value).toEqual({ kind: "number", value: 20 });
    expect(sheet.cells["9,1"]?.value).toEqual({ kind: "number", value: 25 });
    expect(sheet.columnWidths[0]).toBeCloseTo(168, 0);
    expect(sheet.rowHeights[0]).toBeCloseTo(36, 0);
    expect(sheet.hiddenRows?.[6]).toBe(true);
    expect(sheet.hiddenColumns?.[3]).toBe(true);
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "solid",
    });
    expect(parsed.state.sheets["sheet-2"]?.visibility).toBe("hidden");
    expect(parsed.state.namedRanges?.REVENUEVALUES).toMatchObject({
      name: "RevenueValues",
      sheetId: "sheet-1",
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      scope: { kind: "workbook" },
    });
    expect(parsed.state.namedRanges?.["worksheet:sheet-1:LOCALREVENUE"]).toMatchObject({
      name: "LocalRevenue",
      sheetId: "sheet-1",
      scope: { kind: "worksheet", sheetId: "sheet-1" },
    });
    expect(parsed.state.namedRanges?.TAXRATE).toMatchObject({
      name: "TaxRate",
      refersTo: "=0.2",
      baseCell: { row: 0, col: 0 },
    });

    const themedOutputPath = join(outputDirectory, "msheet-themed.xlsx");
    expect(existsSync(themedOutputPath)).toBe(true);
    const themed = await parseXlsxWorkbook(readFileSync(themedOutputPath));
    const themedSheet = themed.state.sheets[themed.state.sheetOrder[0]!]!;
    expect(themedSheet.cells["3,2"]).toMatchObject({
      input: "Link to http://poi.apache.org/",
      format: { underline: true, textColor: "#0000ff" },
    });
    expect(themed.state.namedRanges?.ALLANUMBERS).toMatchObject({
      name: "AllANumbers",
      sheetId: "sheet-1",
      start: { row: 1, col: 0 },
      end: { row: 6, col: 0 },
    });
  }, 60_000);
});
