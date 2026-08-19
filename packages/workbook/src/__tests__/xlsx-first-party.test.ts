import ExcelJS from "exceljs";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import {
  CONTENT_TYPES_PART_NAME,
  createOoxmlPackage,
  createRelationshipSet,
  parseContentTypes,
  readOoxmlArchive,
  readOoxmlPackageGraph,
  registerOverrideContentType,
  relationshipPartNameForSource,
  writeContentTypes,
  writeOoxmlArchive,
  writeRelationships,
} from "@msheet/ooxml";
import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbookFirstParty,
  serializeXlsxWorkbookFirstParty,
  SpreadsheetEngine,
  XlsxWorkbookFormatError,
  type XlsxCoreWorkbookRecord,
} from "../index";
import { decodeXlsxCoreWorkbook } from "../spreadsheetml-reader";
import { encodeXlsxCoreWorkbook } from "../spreadsheetml-writer";
import { decodeBase64 } from "../binary-base64";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function createOpaqueShapeWorkbookBytes(): Promise<Uint8Array> {
  const engine = new SpreadsheetEngine({ persistence: null });
  engine.setCellInput(engine.getState().sheetOrder[0]!, 0, 0, "Before");
  const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
  const pkg = await readOoxmlArchive(serialized.bytes);
  const parts = new Map(pkg.parts);
  const worksheetPartName = "xl/worksheets/sheet1.xml";
  const drawingPartName = "xl/drawings/shapeDrawing7.xml";
  const mediaPartName = "xl/media/shape-fill.png";
  const worksheetXml = new TextDecoder().decode(parts.get(worksheetPartName));
  const nextWorksheetXml = worksheetXml.replace(
    "</worksheet>",
    `<drawing xmlns="${SPREADSHEETML_NAMESPACE}" xmlns:r="${DOCUMENT_RELATIONSHIPS_NAMESPACE}" r:id="rId1"/></worksheet>`,
  );
  if (nextWorksheetXml === worksheetXml) throw new Error("Worksheet fixture injection failed.");
  parts.set(worksheetPartName, new TextEncoder().encode(nextWorksheetXml));
  parts.set(relationshipPartNameForSource(worksheetPartName), writeRelationships(
    createRelationshipSet(worksheetPartName, [{
      id: "rId1",
      type: `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/drawing`,
      target: "../drawings/shapeDrawing7.xml",
    }]),
  ));

  const drawingXml = `<?xml version="1.0" encoding="UTF-8"?>\
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${DOCUMENT_RELATIONSHIPS_NAMESPACE}">\
<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>190500</xdr:rowOff></xdr:from><xdr:ext cx="1905000" cy="952500"/>\
<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Opaque rectangle" descr="Preserved shape"/><xdr:cNvSpPr/></xdr:nvSpPr>\
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:ln><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:ln></xdr:spPr>\
<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Opaque shape</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`;
  parts.set(drawingPartName, new TextEncoder().encode(drawingXml));
  parts.set(relationshipPartNameForSource(drawingPartName), writeRelationships(
    createRelationshipSet(drawingPartName, [{
      id: "rId1",
      type: `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/image`,
      target: "../media/shape-fill.png",
    }]),
  ));
  parts.set(
    mediaPartName,
    decodeBase64(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
    )!,
  );
  let contentTypes = parseContentTypes(parts.get(CONTENT_TYPES_PART_NAME)!);
  contentTypes = registerOverrideContentType(
    contentTypes,
    drawingPartName,
    "application/vnd.openxmlformats-officedocument.drawing+xml",
  );
  contentTypes = registerOverrideContentType(contentTypes, mediaPartName, "image/png");
  parts.set(CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

async function createUnsupportedRadarWorkbookBytes(
  includeSupportedChart = false,
): Promise<Uint8Array> {
  const lineChart = (name: string, zIndex: number, col: number) => ({
    name,
    zIndex,
    anchor: { row: 1, col, offsetX: 0, offsetY: 0, width: 320, height: 200 },
    type: "line" as const,
    source: {
      sheetIndex: 0,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      orientation: "columns" as const,
    },
    series: [{
      nameSource: { sheetIndex: 0, row: 0, col: 1 },
      categorySource: {
        sheetIndex: 0,
        range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
      },
      valuesSource: {
        sheetIndex: 0,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
      },
    }],
    showTitle: false,
    showLegend: false,
    showCategoryAxis: true,
    showValueAxis: true,
    showGridlines: true,
  });
  const source: XlsxCoreWorkbookRecord = {
    dateSystem: "1900",
    calculationMode: "automatic",
    fullCalculationOnLoad: true,
    styles: [{}],
    sheets: [{
      name: "Radar Data",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [
        { row: 0, col: 0, value: { kind: "string", value: "Category" } },
        { row: 0, col: 1, value: { kind: "string", value: "Value" } },
        { row: 1, col: 0, value: { kind: "string", value: "A" } },
        { row: 1, col: 1, value: { kind: "number", value: 10 } },
        { row: 2, col: 0, value: { kind: "string", value: "B" } },
        { row: 2, col: 1, value: { kind: "number", value: 20 } },
      ],
      merges: [],
      charts: [
        ...(includeSupportedChart ? [lineChart("Supported line", 1, 3)] : []),
        lineChart("Unsupported radar", includeSupportedChart ? 2 : 1, includeSupportedChart ? 9 : 3),
      ],
    }],
  };
  const pkg = encodeXlsxCoreWorkbook(source);
  const parts = new Map(pkg.parts);
  const chartPartName = `xl/charts/chart${includeSupportedChart ? 2 : 1}.xml`;
  const lineXml = new TextDecoder().decode(parts.get(chartPartName));
  const radarXml = lineXml
    .replace("<c:lineChart>", "<c:radarChart>")
    .replace('<c:grouping val="standard"/>', '<c:radarStyle val="standard"/>')
    .split('<c:smooth val="0"/>').join("")
    .replace('<c:marker val="1"/>', "")
    .replace("</c:lineChart>", "</c:radarChart>");
  if (radarXml === lineXml || !radarXml.includes("<c:radarChart>")) {
    throw new Error("Radar chart fixture conversion failed.");
  }
  parts.set(chartPartName, new TextEncoder().encode(radarXml));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

async function createUnsupportedImageWorkbookBytes(
  kind: "linked" | "unsupported-media",
): Promise<Uint8Array> {
  const source: XlsxCoreWorkbookRecord = {
    dateSystem: "1900",
    calculationMode: "automatic",
    fullCalculationOnLoad: true,
    styles: [{}],
    sheets: [{
      name: "Unsupported Image",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [],
      merges: [],
      images: [{
        name: "Unsupported image",
        zIndex: 1,
        anchor: { row: 1, col: 2, offsetX: 0, offsetY: 0, width: 120, height: 80 },
        contentType: "image/png",
        data: decodeBase64(
          "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
        )!,
      }],
    }],
  };
  const pkg = encodeXlsxCoreWorkbook(source);
  const parts = new Map(pkg.parts);
  const drawingPartName = "xl/drawings/drawing1.xml";
  const relationshipPartName = relationshipPartNameForSource(drawingPartName);
  const mediaPartName = "xl/media/image1.png";
  if (kind === "linked") {
    const drawingXml = new TextDecoder().decode(parts.get(drawingPartName));
    const linkedDrawingXml = drawingXml.replace('r:embed="rId1"', 'r:link="rId1"');
    const relationshipXml = new TextDecoder().decode(parts.get(relationshipPartName));
    const externalRelationshipXml = relationshipXml.replace(
      'Target="../media/image1.png"',
      'Target="https://example.com/linked-image.png" TargetMode="External"',
    );
    if (linkedDrawingXml === drawingXml || externalRelationshipXml === relationshipXml) {
      throw new Error("Linked image fixture conversion failed.");
    }
    parts.set(drawingPartName, new TextEncoder().encode(linkedDrawingXml));
    parts.set(relationshipPartName, new TextEncoder().encode(externalRelationshipXml));
    parts.delete(mediaPartName);
  } else {
    parts.set(mediaPartName, Uint8Array.from([0x49, 0x49, 0x2a, 0x00, 0x08, 0x00, 0x00, 0x00]));
    let contentTypes = parseContentTypes(parts.get(CONTENT_TYPES_PART_NAME)!);
    contentTypes = registerOverrideContentType(contentTypes, mediaPartName, "image/tiff");
    parts.set(CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes));
  }
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

describe("first-party XLSX core codec", () => {
  it("round-trips neutral workbook records through a valid OPC graph", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1904",
      calculationMode: "manual",
      fullCalculationOnLoad: false,
      customColors: ["#123456", "#abcdef"],
      styles: [{}, {
        numberFormat: "0.00",
        font: { bold: true, family: "Aptos", size: 12, color: "#123456" },
        fillColor: "#abcdef",
        alignment: { horizontal: "center", vertical: "middle", wrapText: true, indent: 1 },
        border: { bottom: { style: "double", color: "#654321" } },
      }],
      definedNames: [
        {
          name: "CoreValues",
          expression: "Core!$A$1:$A$5",
          comment: "Core input values",
        },
        {
          name: "LocalRate",
          expression: "0.2",
          localSheetIndex: 1,
          hidden: true,
        },
      ],
      sheets: [{
        name: "Core",
        visibility: "visible",
        showGridlines: false,
        frozenRows: 1,
        frozenColumns: 1,
        columns: [{ min: 0, max: 1, width: 14.25 }, { min: 2, max: 2, hidden: true }],
        rows: [{ index: 2, height: 21, hidden: true }],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: " repeated " } },
          { row: 1, col: 0, value: { kind: "string", value: " repeated " } },
          { row: 2, col: 0, value: { kind: "number", value: 12.5 }, styleIndex: 1 },
          { row: 2, col: 1, value: { kind: "boolean", value: true } },
          { row: 2, col: 2, value: { kind: "error", value: "#DIV/0!" } },
          { row: 3, col: 0, value: { kind: "date", value: "2026-08-18T00:00:00.000Z" } },
          {
            row: 4,
            col: 0,
            formula: { kind: "ordinary", expression: "A3*2" },
            value: { kind: "number", value: 25 },
          },
        ],
        merges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 2 } }],
      }, {
        name: "Archive",
        visibility: "very-hidden",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships)
      .toHaveLength(4);
    expect(pkg.parts.has("xl/sharedStrings.xml")).toBe(true);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips embedded PNG, JPEG, and GIF worksheet images through drawing media parts", () => {
    const png = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xd9]);
    const gif = new TextEncoder().encode("GIF89a");
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Images",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        images: [{
          name: "Logo",
          zIndex: 1,
          anchor: { row: 1, col: 2, offsetX: 4, offsetY: 5, width: 120, height: 80 },
          contentType: "image/png",
          data: png,
          description: "Company logo",
          title: "Logo title",
        }, {
          name: "Photo",
          zIndex: 2,
          anchor: { row: 4, col: 1, offsetX: 0, offsetY: 0, width: 90, height: 60 },
          contentType: "image/jpeg",
          data: jpeg,
        }, {
          name: "Animation",
          zIndex: 3,
          anchor: { row: 7, col: 0, offsetX: 2, offsetY: 3, width: 40, height: 40 },
          contentType: "image/gif",
          data: gif,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const drawingRelationships = graph.relationshipsBySource
      .get("xl/drawings/drawing1.xml")?.relationships ?? [];

    expect([...pkg.parts.keys()].filter((name) => name.startsWith("xl/media/"))).toEqual([
      "xl/media/image1.png",
      "xl/media/image2.jpeg",
      "xl/media/image3.gif",
    ]);
    expect(drawingRelationships.map((relationship) => relationship.type.split("/").slice(-1)[0]))
      .toEqual(["image", "image", "image"]);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);

    const croppedParts = new Map(pkg.parts);
    const drawingXml = new TextDecoder().decode(croppedParts.get("xl/drawings/drawing1.xml"));
    const croppedDrawingXml = drawingXml.replace(
      /<a:stretch\b[^>]*>/,
      (match) => (
        '<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" l="10000"/>'
        + match
      ),
    );
    expect(croppedDrawingXml).not.toBe(drawingXml);
    croppedParts.set(
      "xl/drawings/drawing1.xml",
      new TextEncoder().encode(croppedDrawingXml),
    );
    const cropped = decodeXlsxCoreWorkbook(createOoxmlPackage(croppedParts));
    expect(cropped.workbook.sheets[0]?.images).toHaveLength(3);
    expect(cropped.warnings).toContainEqual(expect.objectContaining({
      code: "sheet-objects",
      message: expect.stringContaining("cropping"),
    }));
  });

  it("round-trips durable worksheet image objects through the first-party XLSX boundary", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "image-1": {
        id: "image-1",
        kind: "image",
        name: "Imported logo",
        sheetId,
        anchor: {
          cell: { row: 2, col: 3 },
          offsetX: 7,
          offsetY: 9,
          width: 144,
          height: 96,
        },
        zIndex: 4,
        image: {
          contentType: "image/png",
          data: "iVBORw0KGgo=",
          description: "Accessible logo description",
          title: "Logo",
        },
      },
    };

    const serialized = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];
    const sourceImage = state.sheetObjects["image-1"]!;
    if (sourceImage.kind !== "image") throw new Error("Expected an image fixture.");

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored).toMatchObject({
      kind: "image",
      name: "Imported logo",
      anchor: sourceImage.anchor,
      zIndex: 1,
      image: sourceImage.image,
    });
  });

  it("rejects malformed durable worksheet image payloads", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheetId = state.sheetOrder[0]!;
    state.sheetObjects = {
      "image-1": {
        id: "image-1",
        kind: "image",
        name: "Broken image",
        sheetId,
        anchor: {
          cell: { row: 0, col: 0 },
          offsetX: 0,
          offsetY: 0,
          width: 100,
          height: 100,
        },
        zIndex: 1,
        image: {
          contentType: "image/png",
          data: "not base64",
        },
      },
    };

    await expect(serializeXlsxWorkbookFirstParty(state)).rejects.toMatchObject({
      code: "invalid-file",
      message: expect.stringContaining("invalid base64 payload"),
    });
  });

  it("byte-preserves shape-only drawing subgraphs through an explicit round-trip envelope", async () => {
    const sourceBytes = await createOpaqueShapeWorkbookBytes();
    const sourcePackage = await readOoxmlArchive(sourceBytes);
    const parsed = await parseXlsxWorkbookFirstParty(sourceBytes);
    const engine = new SpreadsheetEngine({
      persistence: { load: () => parsed.state, save: () => undefined },
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "After");

    expect(parsed.roundTripEnvelope).toEqual({ kind: "xlsx-first-party-round-trip" });
    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState(), {
      roundTripEnvelope: parsed.roundTripEnvelope,
    });
    const outputPackage = await readOoxmlArchive(serialized.bytes);
    for (const partName of [
      "xl/drawings/shapeDrawing7.xml",
      "xl/drawings/_rels/shapeDrawing7.xml.rels",
      "xl/media/shape-fill.png",
    ]) {
      expect(outputPackage.parts.get(partName)).toEqual(sourcePackage.parts.get(partName));
    }

    const reparsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = new SpreadsheetEngine({
      persistence: { load: () => reparsed.state, save: () => undefined },
    });
    expect(restored.getCellData(restored.getState().sheetOrder[0]!, 0, 0)?.input).toBe("After");
    expect(reparsed.roundTripEnvelope).toEqual({ kind: "xlsx-first-party-round-trip" });
  });

  it("byte-preserves a wholly unsupported chart drawing layer", async () => {
    const sourceBytes = await createUnsupportedRadarWorkbookBytes();
    const sourcePackage = await readOoxmlArchive(sourceBytes);
    const parsed = await parseXlsxWorkbookFirstParty(sourceBytes);
    const engine = new SpreadsheetEngine({
      persistence: { load: () => parsed.state, save: () => undefined },
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Edited category");

    expect(parsed.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      message: expect.stringContaining("unsupported chart family"),
    }));
    expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([]);
    expect(parsed.roundTripEnvelope).toEqual({ kind: "xlsx-first-party-round-trip" });

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState(), {
      roundTripEnvelope: parsed.roundTripEnvelope,
    });
    const outputPackage = await readOoxmlArchive(serialized.bytes);
    for (const partName of [
      "xl/drawings/drawing1.xml",
      "xl/drawings/_rels/drawing1.xml.rels",
      "xl/charts/chart1.xml",
    ]) {
      expect(outputPackage.parts.get(partName)).toEqual(sourcePackage.parts.get(partName));
    }

    const reparsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = new SpreadsheetEngine({
      persistence: { load: () => reparsed.state, save: () => undefined },
    });
    expect(restored.getCellData(restored.getState().sheetOrder[0]!, 0, 0)?.input)
      .toBe("Edited category");
    expect(reparsed.roundTripEnvelope).toBeDefined();
  });

  it("byte-preserves linked and unsupported-media image drawing layers", async () => {
    for (const kind of ["linked", "unsupported-media"] as const) {
      const sourceBytes = await createUnsupportedImageWorkbookBytes(kind);
      const sourcePackage = await readOoxmlArchive(sourceBytes);
      const parsed = await parseXlsxWorkbookFirstParty(sourceBytes);

      expect(parsed.warnings).toContainEqual(expect.objectContaining({
        code: "sheet-objects",
        message: expect.stringContaining(
          kind === "linked" ? "linked worksheet image" : "unsupported content type",
        ),
      }));
      expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([]);
      expect(parsed.roundTripEnvelope).toBeDefined();

      const serialized = await serializeXlsxWorkbookFirstParty(parsed.state, {
        roundTripEnvelope: parsed.roundTripEnvelope,
      });
      const outputPackage = await readOoxmlArchive(serialized.bytes);
      for (const partName of [
        "xl/drawings/drawing1.xml",
        "xl/drawings/_rels/drawing1.xml.rels",
        ...(kind === "unsupported-media" ? ["xl/media/image1.png"] : []),
      ]) {
        expect(outputPackage.parts.get(partName)).toEqual(sourcePackage.parts.get(partName));
      }
      expect((await parseXlsxWorkbookFirstParty(serialized.bytes)).roundTripEnvelope)
        .toBeDefined();
    }
  });

  it("does not envelope drawing layers that mix semantic and unsupported charts", async () => {
    const parsed = await parseXlsxWorkbookFirstParty(
      await createUnsupportedRadarWorkbookBytes(true),
    );

    expect(parsed.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      message: expect.stringContaining("unsupported chart family"),
    }));
    expect(Object.values(parsed.state.sheetObjects ?? {})).toEqual([
      expect.objectContaining({ kind: "chart", name: "Supported line" }),
    ]);
    expect(parsed.roundTripEnvelope).toBeUndefined();
  });

  it("drops opaque drawings when their round-trip envelope is not supplied", async () => {
    const parsed = await parseXlsxWorkbookFirstParty(await createOpaqueShapeWorkbookBytes());
    const serialized = await serializeXlsxWorkbookFirstParty(parsed.state);
    const outputPackage = await readOoxmlArchive(serialized.bytes);

    expect(parsed.roundTripEnvelope).toBeDefined();
    expect(outputPackage.parts.has("xl/drawings/shapeDrawing7.xml")).toBe(false);
    expect(outputPackage.parts.has("xl/media/shape-fill.png")).toBe(false);
    expect(outputPackage.parts.has("xl/worksheets/_rels/sheet1.xml.rels")).toBe(false);
  });

  it("invalidates opaque drawings when a semantic image is added to the same sheet", async () => {
    const parsed = await parseXlsxWorkbookFirstParty(await createOpaqueShapeWorkbookBytes());
    const sheetId = parsed.state.sheetOrder[0]!;
    parsed.state.sheetObjects = {
      "replacement-image": {
        id: "replacement-image",
        kind: "image",
        name: "Replacement image",
        sheetId,
        anchor: {
          cell: { row: 1, col: 1 },
          offsetX: 0,
          offsetY: 0,
          width: 80,
          height: 60,
        },
        zIndex: 1,
        image: {
          contentType: "image/png",
          data: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
        },
      },
    };

    const serialized = await serializeXlsxWorkbookFirstParty(parsed.state, {
      roundTripEnvelope: parsed.roundTripEnvelope,
    });
    const outputPackage = await readOoxmlArchive(serialized.bytes);

    expect(serialized.warnings).toContainEqual(expect.objectContaining({
      code: "sheet-objects",
      message: expect.stringContaining("semantic charts or images"),
    }));
    expect(outputPackage.parts.has("xl/drawings/shapeDrawing7.xml")).toBe(false);
    expect(outputPackage.parts.has("xl/drawings/drawing1.xml")).toBe(true);
    expect(Object.values(
      (await parseXlsxWorkbookFirstParty(serialized.bytes)).state.sheetObjects ?? {},
    )).toEqual([
      expect.objectContaining({ kind: "image", name: "Replacement image" }),
    ]);
  });

  it("rejects forged first-party round-trip envelopes", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    await expect(serializeXlsxWorkbookFirstParty(engine.createPersistedState(), {
      roundTripEnvelope: { kind: "xlsx-first-party-round-trip" },
    })).rejects.toMatchObject({
      code: "invalid-file",
      message: expect.stringContaining("invalid or no longer available"),
    });
  });

  it("round-trips the seven base chart families through drawing and chart parts", () => {
    const chartTypes = [
      "column",
      "bar",
      "line",
      "area",
      "pie",
      "doughnut",
      "scatter",
    ] as const;
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Charts",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Month" } },
          { row: 0, col: 1, value: { kind: "string", value: "Sales" } },
          { row: 1, col: 0, value: { kind: "number", value: 1 } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
          { row: 2, col: 0, value: { kind: "number", value: 2 } },
          { row: 2, col: 1, value: { kind: "number", value: 20 } },
          { row: 3, col: 0, value: { kind: "number", value: 3 } },
          { row: 3, col: 1, value: { kind: "number", value: 15 } },
        ],
        merges: [],
        charts: chartTypes.map((type, index) => ({
          name: `${type} chart`,
          zIndex: index + 1,
          anchor: {
            row: index * 2,
            col: 3,
            offsetX: 4,
            offsetY: 6,
            width: 360,
            height: 240,
          },
          type,
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            ...(type === "scatter"
              ? {
                  xValuesSource: {
                    sheetIndex: 0,
                    range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
                  },
                }
              : {
                  categorySource: {
                    sheetIndex: 0,
                    range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
                  },
                }),
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          }],
          title: `${type} title`,
          showTitle: true,
          showLegend: true,
          legendPosition: "bottom",
          legendOverlay: false,
          showCategoryAxis: type !== "pie" && type !== "doughnut",
          showValueAxis: type !== "pie" && type !== "doughnut",
          showGridlines: type !== "pie" && type !== "doughnut",
          ...(index === 0
            ? {
                dataLabels: {
                  position: "outsideEnd" as const,
                  showCategoryName: true,
                  showLegendKey: false,
                  showPercentage: false,
                  showSeriesName: false,
                  showValue: true,
                },
              }
            : {}),
          blankCellMode: "gap",
          includeHiddenRows: false,
        })),
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const columnChartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));

    expect(pkg.parts.has("xl/drawings/drawing1.xml")).toBe(true);
    expect(pkg.parts.has("xl/charts/chart7.xml")).toBe(true);
    expect(columnChartXml).toContain("<c:cat><c:numRef>");
    expect(columnChartXml).toContain("<c:numCache><c:formatCode>General</c:formatCode>");
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([expect.objectContaining({ type: expect.stringMatching(/\/drawing$/) })]);
    expect(graph.relationshipsBySource.get("xl/drawings/drawing1.xml")?.relationships)
      .toHaveLength(7);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("writes fresh chart caches while keeping formulas as the durable chart source", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1904",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}, { numberFormat: "0.00" }],
      sheets: [{
        name: "Cache Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Cached chart" } },
          { row: 0, col: 1, value: { kind: "string", value: "Revenue" } },
          { row: 1, col: 0, value: { kind: "string", value: "Jan" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 }, styleIndex: 1 },
          {
            row: 2,
            col: 1,
            value: { kind: "number", value: 15 },
            formula: { kind: "ordinary", expression: "B2+5" },
            styleIndex: 1,
          },
          { row: 3, col: 0, value: { kind: "string", value: "Mar" } },
          {
            row: 3,
            col: 1,
            value: { kind: "date", value: "1904-01-02T00:00:00.000Z" },
            styleIndex: 1,
          },
        ],
        merges: [],
        charts: [{
          name: "Cached chart",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "line",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          }],
          titleSource: { sheetIndex: 0, row: 0, col: 0 },
          showTitle: true,
          showLegend: true,
          legendPosition: "right",
          legendOverlay: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          axes: {
            primaryValue: {
              title: { source: { sheetIndex: 0, row: 0, col: 1 } },
            },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const base = encodeXlsxCoreWorkbook(source);
    const chartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"));
    expect(chartXml).toContain('<c:date1904 val="1"/>');
    expect(chartXml).toContain("<c:strCache>");
    expect(chartXml).toContain("<c:numCache><c:formatCode>0.00</c:formatCode><c:ptCount val=\"3\"/>");
    expect(chartXml).toContain('<c:pt idx="0"><c:v>Jan</c:v></c:pt>');
    expect(chartXml).not.toContain('<c:pt idx="1"><c:v></c:v></c:pt>');
    expect(chartXml).toContain('<c:pt idx="2"><c:v>Mar</c:v></c:pt>');
    expect(chartXml).toContain('<c:pt idx="1"><c:v>15</c:v></c:pt>');
    expect(chartXml).toContain('<c:pt idx="2"><c:v>1</c:v></c:pt>');

    const staleXml = chartXml
      .replace('<c:v>Jan</c:v>', '<c:v>stale category</c:v>')
      .replace('<c:v>10</c:v>', '<c:v>999</c:v>');
    const stalePackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(staleXml)],
    ]);
    const decoded = decodeXlsxCoreWorkbook(stalePackage);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);

    const refreshedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(refreshedXml).toContain('<c:v>Jan</c:v>');
    expect(refreshedXml).toContain('<c:v>10</c:v>');
    expect(refreshedXml).not.toContain("stale category");
    expect(refreshedXml).not.toContain("<c:v>999</c:v>");
  });

  it("rejects malformed chart caches atomically", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Cache Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "number", value: 10 } },
          { row: 1, col: 0, value: { kind: "string", value: "Next" } },
          { row: 1, col: 1, value: { kind: "number", value: 20 } },
        ],
        merges: [],
        charts: [{
          name: "Cache validation",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
            },
          }],
          showTitle: false,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceChart = (mutate: (xml: string) => string) => {
      const partName = "xl/charts/chart1.xml";
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replaceChart(
      (xml) => xml.replace('<c:pt idx="1"><c:v>Next</c:v></c:pt>', '<c:pt idx="0"><c:v>Next</c:v></c:pt>'),
    ))).toThrowError(/duplicate point indexes/i);
    expect(() => decodeXlsxCoreWorkbook(replaceChart(
      (xml) => xml.replace('<c:v>10</c:v>', '<c:v>not-a-number</c:v>'),
    ))).toThrowError(/numeric chart cache value is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceChart(
      (xml) => xml.replace('<c:ptCount val="2"/><c:pt idx="0"><c:v>Category', '<c:ptCount val="0"/><c:pt idx="0"><c:v>Category'),
    ))).toThrowError(/outside its point count/i);
  });

  it("round-trips chart styling, markers, labels, and detailed primary axes", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Styled Charts",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Styled line chart",
          zIndex: 1,
          anchor: { row: 1, col: 4, offsetX: 8, offsetY: 10, width: 480, height: 300 },
          type: "line",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
            style: {
              fill: { color: "#dbeafe", transparency: 0.25 },
              line: { color: "#2563eb", width: 2.5, dash: "dashDot", transparency: 0.1 },
              marker: {
                shape: "diamond",
                size: 11,
                fill: { color: "#f59e0b", transparency: 0.2 },
                line: { color: "#78350f", width: 1.5, dash: "solid" },
              },
            },
          }],
          title: "Styled revenue",
          titleOverlay: true,
          titleStyle: {
            bold: true,
            color: "#1e3a8a",
            fontFamily: "Aptos Display",
            fontSize: 16,
            italic: true,
          },
          showTitle: true,
          showLegend: true,
          legendPosition: "top",
          legendOverlay: true,
          legendStyle: { bold: true, color: "#334155", fontFamily: "Aptos", fontSize: 10 },
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          dataLabels: {
            position: "center",
            showCategoryName: true,
            showLegendKey: false,
            showPercentage: false,
            showSeriesName: true,
            showValue: true,
            numberFormat: "0.0",
            separator: " | ",
            style: { bold: true, color: "#111827", fontFamily: "Aptos", fontSize: 9 },
          },
          axes: {
            primaryCategory: {
              axisType: "date",
              crossesAt: "maximum",
              labelRotation: -30,
              majorUnit: 7,
              maximum: 60,
              minimum: 1,
              minorUnit: 1,
              numberFormat: "mmm-yy",
              position: "top",
              reverse: true,
              title: {
                text: "Period",
                style: { bold: true, color: "#475569", fontFamily: "Aptos", fontSize: 11 },
              },
            },
            primaryValue: {
              crossesAt: 1,
              labelRotation: 15,
              logarithmic: true,
              logBase: 10,
              majorGridlines: {
                line: { color: "#94a3b8", width: 0.75, dash: "dot", transparency: 0.3 },
              },
              majorUnit: 10,
              maximum: 100,
              minimum: 1,
              minorGridlines: {
                line: { color: "#cbd5e1", width: 0.5, dash: "dash" },
              },
              minorUnit: 1,
              numberFormat: "$0.00",
              position: "right",
              reverse: true,
              title: {
                text: "Revenue",
                style: { italic: true, color: "#0f172a", fontFamily: "Aptos", fontSize: 11 },
              },
            },
          },
          categoryStyles: [
            { fill: { color: "#ef4444" }, line: { color: "#7f1d1d", width: 1 } },
            { fill: { color: "#22c55e" }, line: { color: "#14532d", width: 1 } },
          ],
          chartAreaStyle: {
            fill: { color: "#ffffff" },
            line: { color: "#64748b", width: 1 },
          },
          plotAreaStyle: {
            fill: { color: "#f8fafc", transparency: 0.1 },
            line: { color: "#cbd5e1", width: 0.5, dash: "dot" },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("resolves theme-linked chart colors and tint/shade transforms to concrete RGB", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Theme Chart",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Revenue" } },
          { row: 1, col: 0, value: { kind: "string", value: "Jan" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
        ],
        merges: [],
        charts: [{
          name: "Theme chart",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
            },
            style: {
              fill: { color: "#111111" },
              line: { color: "#222222" },
            },
          }],
          title: "Revenue",
          titleStyle: { color: "#333333" },
          showTitle: true,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          chartAreaStyle: { fill: { color: "#444444" } },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const relationshipPartName = "xl/_rels/workbook.xml.rels";
    const contentTypesPartName = "[Content_Types].xml";
    const themeXml = `<?xml version="1.0" encoding="UTF-8"?>
      <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Chart Theme">
        <a:themeElements><a:clrScheme name="Chart Theme">
          <a:dk1><a:srgbClr val="101010"/></a:dk1>
          <a:lt1><a:srgbClr val="FEFEFE"/></a:lt1>
          <a:dk2><a:srgbClr val="202020"/></a:dk2>
          <a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>
          <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
          <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
          <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
          <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
          <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
          <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
          <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
          <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
        </a:clrScheme></a:themeElements>
      </a:theme>`;
    const chartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"))
      .replace('<a:srgbClr val="111111"/>', '<a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr>')
      .replace('<a:srgbClr val="222222"/>', '<a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr>')
      .split('<a:srgbClr val="333333"/>').join('<a:schemeClr val="accent2"><a:tint val="40000"/></a:schemeClr>')
      .replace('<a:srgbClr val="444444"/>', '<a:schemeClr val="tx1"/>');
    expect(chartXml.match(/<a:schemeClr\b/g)).toHaveLength(5);
    const relationshipsXml = new TextDecoder().decode(base.parts.get(relationshipPartName)).replace(
      "</Relationships>",
      '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>',
    );
    const contentTypesXml = new TextDecoder().decode(base.parts.get(contentTypesPartName)).replace(
      "</Types>",
      '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
    );
    const themedPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => (
        name !== "xl/charts/chart1.xml"
        && name !== relationshipPartName
        && name !== contentTypesPartName
      )),
      ["xl/charts/chart1.xml", new TextEncoder().encode(chartXml)],
      [relationshipPartName, new TextEncoder().encode(relationshipsXml)],
      [contentTypesPartName, new TextEncoder().encode(contentTypesXml)],
      ["xl/theme/theme1.xml", new TextEncoder().encode(themeXml)],
    ]);

    const decoded = decodeXlsxCoreWorkbook(themedPackage);
    expect(decoded.workbook.sheets[0]?.charts?.[0]).toMatchObject({
      titleStyle: { color: "#f4b183" },
      series: [{
        style: {
          fill: { color: "#698ed0" },
          line: { color: "#223962" },
        },
      }],
      chartAreaStyle: { fill: { color: "#101010" } },
    });
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "Theme Chart",
    }));
    const normalizedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(normalizedXml).not.toContain("schemeClr");
    expect(normalizedXml).toContain('<a:srgbClr val="698ED0"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="223962"/>');
    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage([
      ...[...themedPackage.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      [
        "xl/charts/chart1.xml",
        new TextEncoder().encode(chartXml.replace('a:tint val="20000"', 'a:tint val="100001"')),
      ],
    ]))).toThrowError(/chart color tint is invalid/i);
  });

  it("resolves system and preset chart colors with luminance transforms", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "DrawingML Colors",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Value" } },
          { row: 1, col: 0, value: { kind: "string", value: "A" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
        ],
        merges: [],
        charts: [{
          name: "DrawingML colors",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
            },
            style: {
              fill: { color: "#111111" },
              line: { color: "#222222" },
            },
          }],
          title: "Colors",
          titleStyle: { color: "#333333" },
          showTitle: true,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          chartAreaStyle: { fill: { color: "#444444" } },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const originalChartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"));
    const drawingMlColorXml = originalChartXml
      .replace(
        '<a:srgbClr val="111111"/>',
        '<a:sysClr val="windowText" lastClr="808080"><a:lumMod val="50000"/>'
          + '<a:lumOff val="25000"/></a:sysClr>',
      )
      .replace(
        '<a:srgbClr val="222222"/>',
        '<a:prstClr val="red"><a:lumOff val="25000"/></a:prstClr>',
      )
      .split('<a:srgbClr val="333333"/>').join('<a:prstClr val="tomato"/>')
      .replace(
        '<a:srgbClr val="444444"/>',
        '<a:sysClr val="windowText"><a:lumOff val="25%"/></a:sysClr>',
      );
    expect(drawingMlColorXml).not.toBe(originalChartXml);
    expect(drawingMlColorXml).toContain('<a:sysClr val="windowText" lastClr="808080">');
    expect(drawingMlColorXml).toContain('<a:prstClr val="tomato"/>');
    const withChartXml = (xml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(xml)],
    ]);

    const decoded = decodeXlsxCoreWorkbook(withChartXml(drawingMlColorXml));
    expect(decoded.workbook.sheets[0]?.charts?.[0]).toMatchObject({
      titleStyle: { color: "#ff6347" },
      series: [{
        style: {
          fill: { color: "#808080" },
          line: { color: "#ff8080" },
        },
      }],
      chartAreaStyle: { fill: { color: "#404040" } },
    });
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "DrawingML Colors",
    }));
    const normalizedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(normalizedXml).not.toMatch(/<a:(?:sysClr|prstClr|lumMod|lumOff)\b/);
    expect(normalizedXml).toContain('<a:srgbClr val="404040"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="808080"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="FF8080"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="FF6347"/>');
    expect(() => decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.replace('a:lumMod val="50000"', 'a:lumMod val="not-a-percentage"'),
    ))).toThrowError(/chart color lumMod is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.replace('lastClr="808080"', 'lastClr="not-rgb"'),
    ))).toThrowError(/chart color is invalid/i);
    const overModulated = decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.split('<a:prstClr val="tomato"/>').join(
        '<a:prstClr val="tomato"><a:lumMod val="200000"/></a:prstClr>',
      ),
    ));
    expect(overModulated.workbook.sheets[0]?.charts?.[0]?.titleStyle?.color).toBe("#ffffff");
    const unsupportedPreset = decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.split('<a:prstClr val="tomato"/>').join(
        '<a:prstClr val="toString"/>',
      ),
    ));
    expect(unsupportedPreset.workbook.sheets[0]?.charts?.[0]?.titleStyle?.color).toBeUndefined();
  });

  it("normalizes chart gradients and patterns to representative durable fills", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Advanced Fills",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Value" } },
          { row: 1, col: 0, value: { kind: "string", value: "A" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
        ],
        merges: [],
        charts: [{
          name: "Advanced fills",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
            },
            style: { fill: { color: "#111111" } },
          }],
          showTitle: false,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          chartAreaStyle: { fill: { color: "#444444" } },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const originalChartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"));
    const advancedChartXml = originalChartXml
      .replace(
        /<a:solidFill\b[^>]*><a:srgbClr val="111111"\/><\/a:solidFill>/,
        '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst>'
          + '<a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>'
          + '<a:gs pos="100000"><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:gs>'
          + '</a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>',
      )
      .replace(
        /<a:solidFill\b[^>]*><a:srgbClr val="444444"\/><\/a:solidFill>/,
        '<a:pattFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="pct25">'
          + '<a:fgClr><a:srgbClr val="000000"/></a:fgClr>'
          + '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>'
          + '</a:pattFill>',
    );
    expect(advancedChartXml).not.toBe(originalChartXml);
    expect(advancedChartXml).toMatch(/<a:gradFill\b/);
    expect(advancedChartXml).toMatch(/<a:pattFill\b[^>]*\bprst="pct25"/);
    const withChartXml = (xml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(xml)],
    ]);

    const decoded = decodeXlsxCoreWorkbook(withChartXml(advancedChartXml));
    expect(decoded.workbook.sheets[0]?.charts?.[0]).toMatchObject({
      series: [{ style: { fill: { color: "#800080", transparency: 0.25 } } }],
      chartAreaStyle: { fill: { color: "#bfbfbf" } },
    });
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      message: expect.stringMatching(/gradient or pattern fill.*representative solid RGB/i),
    }));
    const normalizedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(normalizedXml).not.toMatch(/<(?:a:gradFill|a:pattFill)\b/);
    expect(normalizedXml).toContain(
      '<a:srgbClr val="800080"><a:alpha val="75000"/></a:srgbClr>',
    );
    expect(normalizedXml).toContain('<a:srgbClr val="BFBFBF"/>');
    expect(() => decodeXlsxCoreWorkbook(withChartXml(
      advancedChartXml.replace('a:gs pos="100000"', 'a:gs pos="100001"'),
    ))).toThrowError(/gradient-stop position is invalid/i);
  });

  it("round-trips combo series and detailed secondary axes without reordering series", () => {
    const categorySource = {
      sheetIndex: 0,
      range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
    } as const;
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Combo Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Revenue mix",
          zIndex: 1,
          anchor: { row: 1, col: 6, offsetX: 8, offsetY: 10, width: 520, height: 320 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 4 } },
            orientation: "columns",
          },
          series: [
            {
              nameSource: { sheetIndex: 0, row: 0, col: 1 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
              },
            },
            {
              chartType: "area",
              nameSource: { sheetIndex: 0, row: 0, col: 2 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
              },
              style: { fill: { color: "#bfdbfe", transparency: 0.25 } },
            },
            {
              axisGroup: "secondary",
              chartType: "line",
              nameSource: { sheetIndex: 0, row: 0, col: 3 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
              },
              style: {
                line: { color: "#7c3aed", dash: "dash", width: 2 },
                marker: { shape: "circle", size: 8 },
              },
            },
            {
              axisGroup: "secondary",
              nameSource: { sheetIndex: 0, row: 0, col: 4 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
              },
            },
          ],
          title: "Revenue and margin",
          showTitle: true,
          showLegend: true,
          legendPosition: "bottom",
          legendOverlay: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          axes: {
            primaryValue: { maximum: 500, minimum: 0, numberFormat: "$0" },
            secondaryCategory: {
              labelRotation: -45,
              reverse: true,
              title: { text: "Secondary periods" },
            },
            secondaryValue: {
              majorGridlines: {
                line: { color: "#d1d5db", dash: "dot", width: 0.5 },
              },
              majorUnit: 0.25,
              maximum: 1,
              minimum: 0,
              numberFormat: "0%",
              title: { text: "Margin and target" },
            },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const chartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(chartXml.match(/<c:(?:bar|area|line)Chart>/g)).toEqual([
      "<c:barChart>",
      "<c:areaChart>",
      "<c:barChart>",
      "<c:lineChart>",
    ]);
    expect(chartXml.match(/<c:(?:cat|date|val)Ax>/g)).toHaveLength(4);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips dual-axis scatter series with independent numeric axes", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Scatter Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Dual scatter",
          zIndex: 1,
          anchor: { row: 1, col: 5, offsetX: 4, offsetY: 6, width: 480, height: 300 },
          type: "scatter",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
            orientation: "columns",
          },
          series: [
            {
              nameSource: { sheetIndex: 0, row: 0, col: 1 },
              xValuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
              },
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
              },
            },
            {
              axisGroup: "secondary",
              nameSource: { sheetIndex: 0, row: 0, col: 2 },
              xValuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
              },
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
              },
            },
          ],
          showTitle: false,
          showLegend: true,
          legendPosition: "right",
          legendOverlay: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          axes: {
            primaryCategory: { majorUnit: 5, maximum: 10, minimum: 0 },
            primaryValue: { majorUnit: 50, maximum: 100, minimum: 0 },
            secondaryCategory: { majorUnit: 100, maximum: 300, minimum: 100 },
            secondaryValue: { majorUnit: 0.5, maximum: 1, minimum: 0 },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const chartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(chartXml.match(/<c:scatterChart>/g)).toHaveLength(2);
    expect(chartXml.match(/<c:valAx>/g)).toHaveLength(4);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed drawing relationships, anchors, and chart formulas", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Charts",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Chart 1",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          }],
          showTitle: false,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/drawings/drawing1.xml",
      (xml) => xml.replace('r:id="rId1"', 'r:id="rId404"'),
    ))).toThrowError(/invalid relationship/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/drawings/drawing1.xml",
      (xml) => xml.replace("<xdr:col>3</xdr:col>", "<xdr:col>16384</xdr:col>"),
    ))).toThrowError(/outside the worksheet grid/i);
    const unsupportedFormula = decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(/(<c:f>)[^<]+(<\/c:f>)/, "$1SUM(Charts!A1:A3)$2"),
    ));
    expect(unsupportedFormula.workbook.sheets[0]?.charts).toBeUndefined();
    expect(unsupportedFormula.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "Charts",
    }));
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        /(<c:f>)[^<]+(<\/c:f>)/,
        (_match, open, close) => `${open}'Charts'!$XFE$1${close}`,
      ),
    ))).toThrowError(/invalid worksheet range/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        "<c:cat>",
        '<c:spPr><a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="not-rgb"/></a:solidFill></c:spPr><c:cat>',
      ),
    ))).toThrowError(/chart color is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        '<c:orientation val="minMax"/>',
        '<c:orientation val="minMax"/><c:logBase val="1"/>',
      ),
    ))).toThrowError(/chart logarithm base is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        /(<c:barChart>[\s\S]*?<c:axId val=")(\d+)("\/>[\s\S]*?<c:axId val=")(\d+)("\/>)/,
        (_match, first, firstId, middle, _secondId, last) => (
          `${first}${firstId}${middle}4294967295${last}`
        ),
      ),
    ))).toThrowError(/chart group references a missing axis/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        /(<c:catAx>[\s\S]*?<c:axId val=")(\d+)("[\s\S]*?<c:crossAx val=")(\d+)(")/,
        (_match, first, axisId, middle, _crossAxisId, last) => (
          `${first}${axisId}${middle}${axisId}${last}`
        ),
      ),
    ))).toThrowError(/inconsistent crossing references/i);
    const chart = source.sheets[0]!.charts![0]!;
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        charts: [{
          ...chart,
          series: [{ ...chart.series[0]!, chartType: "scatter" }],
        }],
      }],
    })).toThrowError(/scatter overlay must use secondary axes/i);
  });

  it("round-trips the durable custom-color palette through first-party XLSX", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    engine.rememberCustomColor("#123456");
    engine.rememberCustomColor("#ABCDEF");
    engine.rememberCustomColor("#123456");

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const archive = await readOoxmlArchive(serialized.bytes);
    const stylesXml = new TextDecoder().decode(archive.parts.get("xl/styles.xml"));
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);

    expect(serialized.warnings).toEqual([]);
    expect(stylesXml).toContain(
      `<colors><mruColors><color rgb="FF123456"/><color rgb="FFABCDEF"/></mruColors></colors>`,
    );
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.customColors).toEqual(["#123456", "#abcdef"]);
  });

  it("round-trips worksheet filters and first-party table definition parts", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Tables",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        autoFilter: { start: { row: 0, col: 4 }, end: { row: 3, col: 5 } },
        tables: [{
          id: 7,
          name: "SalesData",
          range: { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } },
          hasHeaders: true,
          showTotals: true,
          showFilterButtons: true,
          columns: [
            { id: 1, name: "Item" },
            {
              id: 2,
              name: "Amount",
              calculatedFormula: "[@Qty]*2",
              totalFunction: "sum",
            },
            {
              id: 3,
              name: "Qty",
              totalFunction: "custom",
              totalFormula: "COUNTIF(SalesData[Qty],\">0\")",
            },
          ],
          style: {
            name: "TableStyleMedium2",
            firstColumn: true,
            lastColumn: false,
            bandedRows: true,
            bandedColumns: false,
          },
        }],
        hyperlinks: [{
          range: { start: { row: 0, col: 4 }, end: { row: 0, col: 4 } },
          externalTarget: "https://example.com/table-help",
        }],
        notes: [{ row: 0, col: 5, author: "Ada", text: "Table note" }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(pkg.parts.has("xl/tables/table1.xml")).toBe(true);
    expect(pkg.parts.has("xl/worksheets/_rels/sheet1.xml.rels")).toBe(true);
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([
        expect.objectContaining({
          id: "rId1",
          type: expect.stringMatching(/\/table$/),
        }),
        expect.objectContaining({
          id: "rId2",
          type: expect.stringMatching(/\/hyperlink$/),
          targetMode: "external",
        }),
        expect.objectContaining({
          id: "rId3",
          type: expect.stringMatching(/\/comments$/),
        }),
        expect.objectContaining({
          id: "rId4",
          type: expect.stringMatching(/\/vmlDrawing$/),
        }),
      ]);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips external, range, and named-range hyperlink records", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      definedNames: [{ name: "NamedTarget", expression: "'Other Sheet'!$A$1" }],
      sheets: [{
        name: "Links",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Open docs" } },
          { row: 1, col: 1, value: { kind: "string", value: "Jump to range" } },
        ],
        merges: [],
        hyperlinks: [{
          range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          externalTarget: "https://example.com/docs?from=msheet",
          location: "overview",
          tooltip: "Documentation",
          display: "Docs metadata",
        }, {
          range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
          location: "'Other Sheet'!$C$3:$D$4",
        }, {
          range: { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } },
          location: "NamedTarget",
          tooltip: "Named destination",
        }],
      }, {
        name: "Other Sheet",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const sheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));

    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([expect.objectContaining({
        id: "rId1",
        type: expect.stringMatching(/\/hyperlink$/),
        target: "https://example.com/docs?from=msheet",
        targetMode: "external",
      })]);
    expect(sheetXml).toMatch(/<hyperlink\b[^>]*\bdisplay="Docs metadata"[^>]*\blocation="overview"[^>]*\bref="A1"[^>]*\btooltip="Documentation"[^>]*\br:id="rId1"\/>/);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed or ambiguous worksheet hyperlinks", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Links",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        hyperlinks: [{
          range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          externalTarget: "https://example.com",
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const partName = "xl/worksheets/sheet1.xml";
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };
    const relationshipPartName = "xl/worksheets/_rels/sheet1.xml.rels";
    const relationshipXml = new TextDecoder().decode(base.parts.get(relationshipPartName));
    const internalRelationshipXml = relationshipXml
      .replace('Target="https://example.com"', 'Target="#A2"')
      .replace(' TargetMode="External"', "");
    expect(internalRelationshipXml).not.toBe(relationshipXml);
    const internalRelationship = decodeXlsxCoreWorkbook(createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== relationshipPartName),
      [relationshipPartName, new TextEncoder().encode(internalRelationshipXml)],
    ]));
    expect(internalRelationship.workbook.sheets[0]!.hyperlinks).toEqual([{
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      location: "A2",
    }]);

    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(/(<hyperlink\b[^>]*\bref=")A1("[^>]*>)/, "$1A0$2"),
    ))).toThrowError(/hyperlink range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('r:id="rId1"', 'r:id="rId404"'),
    ))).toThrowError(/invalid relationship id/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        hyperlinks: [
          source.sheets[0]!.hyperlinks![0]!,
          {
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
            location: "A2",
          },
        ],
      }],
    })).toThrowError(/overlapping hyperlink ranges/i);
  });

  it("round-trips plain single-author notes through comments and legacy VML parts", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Notes",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "Cell text" } }],
        merges: [],
        notes: [{
          row: 0,
          col: 0,
          author: "Ada",
          text: "First line\nSecond line",
        }, {
          row: 3,
          col: 2,
          author: "Lin",
          text: "",
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const commentsXml = new TextDecoder().decode(pkg.parts.get("xl/comments1.xml"));

    expect(pkg.parts.has("xl/drawings/vmlDrawing1.vml")).toBe(true);
    expect(worksheetXml).toMatch(/<legacyDrawing\b[^>]*r:id="rId2"\/>/);
    expect(commentsXml).toContain("<author>Ada</author><author>Lin</author>");
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([
        expect.objectContaining({ id: "rId1", type: expect.stringMatching(/\/comments$/) }),
        expect.objectContaining({ id: "rId2", type: expect.stringMatching(/\/vmlDrawing$/) }),
      ]);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips threaded comments, replies, participants, mentions, and resolved state", async () => {
    const adaId = "11111111-1111-4111-8111-111111111111";
    const linId = "22222222-2222-4222-8222-222222222222";
    const rootId = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
    const replyId = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
    const mentionId = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      commentPersons: [{
        id: adaId,
        displayName: "Ada",
        userId: "ada@example.com",
      }, {
        id: linId,
        displayName: "Lin",
        providerId: "Microsoft",
      }],
      sheets: [{
        name: "Review",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 3, col: 2, value: { kind: "string", value: "Review target" } }],
        merges: [],
        threadedComments: [{
          row: 3,
          col: 2,
          id: rootId,
          personId: adaId,
          createdAt: "2026-08-19T10:00:00.000Z",
          text: "Ask Lin",
          done: true,
          mentions: [{
            id: mentionId,
            personId: linId,
            startIndex: 4,
            length: 3,
          }],
        }, {
          row: 3,
          col: 2,
          id: replyId,
          parentId: rootId,
          personId: linId,
          createdAt: "2026-08-19T10:05:00.000Z",
          text: "Reviewed",
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const personsXml = new TextDecoder().decode(pkg.parts.get("xl/persons/person.xml"));
    const commentsXml = new TextDecoder().decode(
      pkg.parts.get("xl/threadedComments/threadedComment1.xml"),
    );

    expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships)
      .toContainEqual(expect.objectContaining({ type: expect.stringMatching(/\/person$/) }));
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([expect.objectContaining({ id: "rId1", type: expect.stringMatching(/\/threadedComment$/) })]);
    expect(personsXml).toContain(`id="{${adaId.toUpperCase()}}"`);
    expect(commentsXml).toContain(`parentId="{${rootId.toUpperCase()}}"`);
    expect(commentsXml).toContain("mentionpersonId=");
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);

    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 3, 2, "Review target");
    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["3,2"]!.commentThread = {
      persons: source.commentPersons!.map((person) => ({ ...person })),
      comments: source.sheets[0]!.threadedComments!.map((comment) => ({
        id: comment.id,
        ...(comment.parentId ? { parentId: comment.parentId } : {}),
        personId: comment.personId,
        createdAt: comment.createdAt,
        text: comment.text,
        ...(comment.done !== undefined ? { done: comment.done } : {}),
        ...(comment.mentions ? { mentions: comment.mentions.map((mention) => ({ ...mention })) } : {}),
      })),
    };
    const serialized = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.sheets["sheet-1"]?.cells["3,2"]?.commentThread)
      .toEqual(state.sheets[sheetId]!.cells["3,2"]!.commentThread);
  });

  it("rejects malformed threaded-comment packages and warns on extensions", () => {
    const adaId = "11111111-1111-4111-8111-111111111111";
    const linId = "22222222-2222-4222-8222-222222222222";
    const rootId = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
    const mentionId = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      commentPersons: [
        { id: adaId, displayName: "Ada" },
        { id: linId, displayName: "Lin" },
      ],
      sheets: [{
        name: "Review",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        threadedComments: [{
          row: 0,
          col: 0,
          id: rootId,
          personId: adaId,
          createdAt: "2026-08-19T10:00:00.000Z",
          text: "Ask Lin",
          mentions: [{ id: mentionId, personId: linId, startIndex: 4, length: 3 }],
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => (
      createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(mutate(
          new TextDecoder().decode(base.parts.get(partName)),
        ))],
      ])
    );

    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(
      [...base.parts].filter(([name]) => name !== "xl/persons/person.xml"),
    ))).toThrowError(/missing part/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/persons/person.xml",
      (xml) => xml.replace(`{${linId.toUpperCase()}}`, `{${adaId.toUpperCase()}}`),
    ))).toThrowError(/duplicate comment participant/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/threadedComments/threadedComment1.xml",
      (xml) => xml.replace('startIndex="4"', 'startIndex="99"'),
    ))).toThrowError(/mention is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/threadedComments/threadedComment1.xml",
      (xml) => xml.replace(`personId="{${adaId.toUpperCase()}}"`, 'personId="{99999999-9999-4999-8999-999999999999}"'),
    ))).toThrowError(/missing participant/i);

    const withExtension = decodeXlsxCoreWorkbook(replacePart(
      "xl/threadedComments/threadedComment1.xml",
      (xml) => xml.replace("</ThreadedComments>", "<extLst/></ThreadedComments>"),
    ));
    expect(withExtension.warnings).toContainEqual(expect.objectContaining({
      code: "notes",
      sheetName: "Review",
    }));
  });

  it("round-trips practical print setup and local print defined names", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Print & Review",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        printSettings: {
          orientation: "landscape",
          paperSize: { kind: "custom", widthMm: 210.5, heightMm: 297.5 },
          margins: {
            kind: "custom",
            topMm: 12.7,
            rightMm: 6.35,
            bottomMm: 19.05,
            leftMm: 25.4,
          },
          scaling: { kind: "fit-page" },
          printGridlines: true,
          printHeadings: true,
          printArea: [
            { start: { row: 0, col: 0 }, end: { row: 8, col: 3 } },
            { start: { row: 10, col: 5 }, end: { row: 12, col: 6 } },
          ],
          manualRowBreaks: [5, 9],
          manualColumnBreaks: [2],
          repeatRows: { start: 0, end: 1 },
          repeatColumns: { start: 0, end: 2 },
          headerFooter: {
            header: {
              left: { kind: "text", text: "Quarter & year" },
              center: { kind: "page-number" },
              right: { kind: "date" },
            },
            footer: {
              left: { kind: "workbook-name" },
              center: { kind: "page-count" },
              right: { kind: "sheet-name" },
            },
          },
        },
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const workbookXml = new TextDecoder().decode(pkg.parts.get("xl/workbook.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(worksheetXml).toMatch(/<sheetPr><pageSetUpPr fitToPage="1"\/><\/sheetPr>/);
    expect(worksheetXml).toMatch(/<printOptions\b[^>]*headings="1"/);
    expect(worksheetXml).toMatch(/<printOptions\b[^>]*gridLines="1"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*orientation="landscape"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*paperWidth="210.5mm"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*paperHeight="297.5mm"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*fitToWidth="1"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*fitToHeight="1"/);
    expect(worksheetXml).toContain('<rowBreaks count="2" manualBreakCount="2">');
    expect(worksheetXml).toContain('<colBreaks count="1" manualBreakCount="1">');
    expect(workbookXml).toContain('name="_xlnm.Print_Area"');
    expect(workbookXml).toContain("'Print &amp; Review'!$A$1:$D$9,'Print &amp; Review'!$F$11:$G$13");
    expect(workbookXml).toContain('name="_xlnm.Print_Titles"');
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips worksheet policies, editable ranges, and cell protection styles", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}, {
        protection: { locked: false, hiddenFormula: true },
      }],
      sheets: [{
        name: "Protected",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{
          row: 1,
          col: 1,
          formula: { kind: "ordinary", expression: "1+1" },
          value: { kind: "number", value: 2 },
          styleIndex: 1,
        }],
        merges: [],
        protection: {
          permissions: {
            selectLockedCells: false,
            selectUnlockedCells: true,
            formatCells: true,
            formatColumns: false,
            formatRows: false,
            insertColumns: false,
            insertRows: true,
            insertHyperlinks: false,
            deleteColumns: false,
            deleteRows: true,
            sort: true,
            autoFilter: true,
            pivotTables: false,
            editObjects: false,
            editScenarios: true,
          },
          verifier: { kind: "legacy", hash: "BEEF" },
          editableRanges: [{
            name: "OpenInputs",
            ranges: [
              { start: { row: 1, col: 1 }, end: { row: 4, col: 2 } },
              { start: { row: 6, col: 0 }, end: { row: 6, col: 0 } },
            ],
            access: { kind: "open" },
          }, {
            name: "ManagerOnly",
            ranges: [{ start: { row: 8, col: 3 }, end: { row: 9, col: 4 } }],
            access: {
              kind: "password",
              verifier: {
                kind: "modern",
                algorithm: "SHA-512",
                hashValue: "AQIDBA==",
                saltValue: "BQYHCA==",
                spinCount: 100_000,
              },
            },
          }],
        },
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const stylesXml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(worksheetXml).toMatch(/<sheetProtection\b[^>]*sheet="1"/);
    expect(worksheetXml).toMatch(/<sheetProtection\b[^>]*password="BEEF"/);
    expect(worksheetXml).toMatch(/selectLockedCells="1"/);
    expect(worksheetXml).toMatch(/formatCells="0"/);
    expect(worksheetXml).toContain('name="OpenInputs" sqref="B2:C5 A7"');
    expect(worksheetXml).toMatch(/<protectedRange\b[^>]*name="ManagerOnly"[^>]*sqref="D9:E10"/);
    expect(stylesXml).toMatch(/<xf\b[^>]*applyProtection="1"[^>]*><protection\b[^>]*hidden="1"[^>]*locked="0"\/><\/xf>/);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed worksheet protection and warns on identity descriptors", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Protected",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        protection: {
          permissions: {
            selectLockedCells: true,
            selectUnlockedCells: true,
            formatCells: false,
            formatColumns: false,
            formatRows: false,
            insertColumns: false,
            insertRows: false,
            insertHyperlinks: false,
            deleteColumns: false,
            deleteRows: false,
            sort: false,
            autoFilter: false,
            pivotTables: false,
            editObjects: false,
            editScenarios: false,
          },
          verifier: { kind: "legacy", hash: "CAFE" },
          editableRanges: [{
            name: "Inputs",
            ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }],
            access: { kind: "open" },
          }],
        },
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get("xl/worksheets/sheet1.xml"));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
        ["xl/worksheets/sheet1.xml", new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(/(<sheetProtection\b[^>]*\/>)/, "$1$1"),
    ))).toThrowError(/duplicate sheetProtection/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('sheet="1"', 'sheet="maybe"'),
    ))).toThrowError(/boolean is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('password="CAFE"', 'algorithmName="SHA-512"'),
    ))).toThrowError(/verifier is incomplete/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('sqref="A1:B3"', 'sqref="B3:A1"'),
    ))).toThrowError(/reference is invalid/i);

    const descriptor = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('name="Inputs"', 'name="Inputs" securityDescriptor="S-1-5-32"'),
    ));
    expect(descriptor.workbook.sheets[0]?.protection?.editableRanges).toHaveLength(1);
    expect(descriptor.warnings).toContainEqual(expect.objectContaining({
      code: "protection",
      sheetName: "Protected",
    }));

    const schemaDefaults = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(/<sheetProtection\b[^>]*\/>/, '<sheetProtection sheet="1"/>'),
    )).workbook.sheets[0]?.protection?.permissions;
    expect(schemaDefaults).toMatchObject({
      selectLockedCells: true,
      selectUnlockedCells: true,
      formatCells: false,
      insertRows: false,
      editObjects: true,
      editScenarios: true,
    });

    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        protection: {
          ...source.sheets[0]!.protection!,
          permissions: {
            ...source.sheets[0]!.protection!.permissions,
            formatCells: "yes" as unknown as boolean,
          },
        },
      }],
    })).toThrowError(/invalid formatCells permission/i);
  });

  it("resolves inherited cell protection and explicit applyProtection=false", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Styles",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "input" } }],
        merges: [],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const styles = new TextDecoder().decode(base.parts.get("xl/styles.xml"))
      .replace(
        /(<cellStyleXfs count="1"><xf\b)([^>]*)(\/>)/,
        '$1$2><protection locked="0" hidden="0"/></xf>',
      )
      .replace(
        /(<cellXfs count="1"><xf\b)([^>]*)(\/>)/,
        '$1 applyProtection="0"$2><protection locked="1" hidden="1"/></xf>',
      );
    const pkg = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/styles.xml"),
      ["xl/styles.xml", new TextEncoder().encode(styles)],
    ]);

    expect(decodeXlsxCoreWorkbook(pkg).workbook.styles[0]?.protection).toEqual({
      locked: false,
      hiddenFormula: false,
    });
  });

  it("rejects malformed print structures and warns on unsupported print expressions", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Print",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        printSettings: {
          orientation: "portrait",
          paperSize: { kind: "preset", id: "a4" },
          margins: { kind: "preset", id: "normal" },
          scaling: { kind: "percentage", percentage: 85 },
          printGridlines: false,
          printHeadings: false,
          printArea: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
          manualRowBreaks: [4],
        },
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace(/(<pageSetup\b[^>]*\/>)/, "$1$1"),
    ))).toThrowError(/duplicate pageSetup/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('manualBreakCount="1"', 'manualBreakCount="2"'),
    ))).toThrowError(/manual row-break count/i);
    const unsupportedArea = decodeXlsxCoreWorkbook(replacePart(
      "xl/workbook.xml",
      (xml) => xml.replace("'Print'!$A$1:$B$2", "#REF!"),
    ));
    expect(unsupportedArea.workbook.sheets[0]?.printSettings?.printArea).toBeUndefined();
    expect(unsupportedArea.warnings).toContainEqual(expect.objectContaining({
      code: "print-settings",
      sheetName: "Print",
    }));
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/workbook.xml",
      (xml) => xml.replace(
        "</definedNames>",
        '<definedName name="_xlnm.Print_Area" localSheetId="0">\'Print\'!$C$1:$D$2</definedName></definedNames>',
      ),
    ))).toThrowError(/conflicting duplicate print-area/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        printSettings: {
          ...source.sheets[0]!.printSettings!,
          manualRowBreaks: [0],
        },
      }],
    })).toThrowError(/invalid or duplicate manual row break/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        printSettings: {
          ...source.sheets[0]!.printSettings!,
          printArea: [{ start: { row: 4, col: 0 }, end: { row: 2, col: 1 } }],
        },
      }],
    })).toThrowError(/print area is outside/i);
  });

  it("rejects malformed note authors and relationships while flattening rich text", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Notes",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        notes: [{ row: 0, col: 0, author: "Ada", text: "Plain" }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/comments1.xml",
      (xml) => xml.replace('authorId="0"', 'authorId="9"'),
    ))).toThrowError(/missing author/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('r:id="rId2"', 'r:id="rId404"'),
    ))).toThrowError(/invalid legacy drawing relationship/i);

    const rich = decodeXlsxCoreWorkbook(replacePart(
      "xl/comments1.xml",
      (xml) => xml.replace(
        '<t xml:space="preserve">Plain</t>',
        '<r><rPr><b/></rPr><t xml:space="preserve">Plain</t></r>',
      ),
    ));
    expect(rich.workbook.sheets[0]!.notes).toEqual([
      { row: 0, col: 0, author: "Ada", text: "Plain" },
    ]);
    expect(rich.warnings).toContainEqual(expect.objectContaining({
      code: "notes",
      sheetName: "Notes",
    }));

    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        notes: [{ row: 0, col: 0, author: "", text: "Invalid" }],
      }],
    })).toThrowError(/empty author/i);
  });

  it("round-trips conditional-format rules and differential styles", () => {
    const range = { start: { row: 0, col: 0 }, end: { row: 9, col: 1 } };
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      differentialStyles: [{
        numberFormat: "0.00",
        font: {
          bold: true,
          italic: false,
          underline: true,
          color: "#123456",
        },
        fillColor: "#abcdef",
        alignment: { horizontal: "center", vertical: "middle", wrapText: true },
        border: { bottom: { style: "double", color: "#654321" } },
      }],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        conditionalFormats: [
          {
            ranges: [range],
            priority: 1,
            stopIfTrue: true,
            differentialStyleIndex: 0,
            condition: {
              type: "cellValue",
              operator: "between",
              value: 1,
              value2: { kind: "formula", expression: "MAX($C$1:$C$3)" },
            },
          },
          {
            ranges: [range],
            priority: 2,
            stopIfTrue: false,
            condition: { type: "formula", expression: "$A1>AVERAGE($A$1:$A$10)" },
          },
          {
            ranges: [range],
            priority: 3,
            stopIfTrue: false,
            condition: { type: "text", operator: "notContains", value: "late" },
          },
          {
            ranges: [range],
            priority: 4,
            stopIfTrue: false,
            condition: { type: "blank", operator: "nonBlank" },
          },
          {
            ranges: [range],
            priority: 5,
            stopIfTrue: false,
            condition: { type: "error", operator: "error" },
          },
          {
            ranges: [range],
            priority: 6,
            stopIfTrue: false,
            condition: { type: "duplicateValues", operator: "unique" },
          },
          {
            ranges: [range],
            priority: 7,
            stopIfTrue: false,
            condition: { type: "rankedValues", direction: "bottom", mode: "percent", value: 20 },
          },
          {
            ranges: [range],
            priority: 8,
            stopIfTrue: false,
            condition: { type: "averageValues", operator: "atOrBelowAverage" },
          },
          {
            ranges: [range],
            priority: 9,
            stopIfTrue: false,
            condition: { type: "relativeDate", operator: "last7Days" },
          },
          {
            ranges: [range],
            priority: 10,
            stopIfTrue: false,
            condition: {
              type: "colorScale",
              minColor: "#f8696b",
              min: { type: "min" },
              midColor: "#ffeb84",
              mid: { type: "percentile", value: 50 },
              maxColor: "#63be7b",
              max: { type: "formula", expression: "MAX($A$1:$A$10)" },
            },
          },
          {
            ranges: [range],
            priority: 11,
            stopIfTrue: false,
            condition: {
              type: "dataBar",
              color: "#5a8ac6",
              min: { type: "number", value: -10 },
              max: { type: "percentile", value: 90 },
              showValue: false,
            },
          },
        ],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const stylesXml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));

    expect(stylesXml).toContain('<dxfs count="1">');
    expect(worksheetXml.match(/<conditionalFormatting\b/g)).toHaveLength(11);
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips standard and x14 data-validation records", () => {
    const range = { start: { row: 0, col: 0 }, end: { row: 9, col: 0 } };
    const base = {
      ranges: [range],
      dialect: "standard" as const,
      allowBlank: true,
      showDropDown: false,
      showInputMessage: false,
      showErrorMessage: true,
      errorStyle: "stop" as const,
    };
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        dataValidations: [
          {
            ...base,
            type: "list",
            formula1: '"Red,Green,Blue"',
            showInputMessage: true,
            promptTitle: "Choose",
            prompt: "Pick a color",
            errorTitle: "Invalid",
            error: "Choose a listed value",
          },
          {
            ...base,
            type: "whole",
            operator: "between",
            formula1: "1",
            formula2: "10",
          },
          {
            ...base,
            type: "decimal",
            operator: "greaterThan",
            formula1: "AVERAGE($B$1:$B$10)",
            errorStyle: "warning",
          },
          {
            ...base,
            type: "date",
            operator: "greaterThanOrEqual",
            formula1: "45000",
          },
          {
            ...base,
            type: "time",
            operator: "lessThan",
            formula1: "0.5",
          },
          {
            ...base,
            type: "textLength",
            operator: "notBetween",
            formula1: "2",
            formula2: "20",
          },
          {
            ...base,
            type: "custom",
            formula1: "MOD(A1,2)=0",
          },
          {
            ...base,
            dialect: "x14",
            type: "list",
            formula1: "'Lookup'!$A$1:$A$3",
          },
        ],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));

    expect(worksheetXml).toContain('<dataValidations count="7">');
    expect(worksheetXml).toContain("<x14:dataValidations");
    expect(worksheetXml).toContain("<xm:sqref");
    expect(decoded.workbook).toEqual(source);
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed standard and x14 data-validation records", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        dataValidations: [{
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          dialect: "standard",
          type: "whole",
          operator: "between",
          formula1: "1",
          formula2: "10",
          allowBlank: true,
          showDropDown: false,
          showInputMessage: false,
          showErrorMessage: true,
          errorStyle: "stop",
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const partName = "xl/worksheets/sheet1.xml";
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('<dataValidations count="1">', '<dataValidations count="2">'),
    ))).toThrowError(/count does not match/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('sqref="A1"', 'sqref="A0"'),
    ))).toThrowError(/range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace("<formula2>10</formula2>", ""),
    ))).toThrowError(/missing formula2/i);
    const unusedFormula2 = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('operator="between"', 'operator="greaterThan"'),
    ));
    expect(unusedFormula2.workbook.sheets[0]?.dataValidations?.[0]?.formula2)
      .toBeUndefined();
    expect(unusedFormula2.warnings).toContainEqual(expect.objectContaining({
      code: "data-validation",
      sheetName: "Rules",
    }));

    const x14Base = encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        dataValidations: [{
          ...source.sheets[0]!.dataValidations![0]!,
          dialect: "x14",
        }],
      }],
    });
    const replaceX14Worksheet = (mutate: (xml: string) => string) => {
      const partName = "xl/worksheets/sheet1.xml";
      const original = new TextDecoder().decode(x14Base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...x14Base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };
    expect(() => decodeXlsxCoreWorkbook(replaceX14Worksheet(
      (xml) => xml.replace(
        /(<xm:sqref\b[^>]*>)A1(<\/xm:sqref>)/,
        "$1A0$2",
      ),
    ))).toThrowError(/range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceX14Worksheet(
      (xml) => xml.replace(
        /(<x14:dataValidations\b[^>]*\bcount=")1(")/,
        (_match, before: string, after: string) => `${before}2${after}`,
      ),
    ))).toThrowError(/count does not match/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        dataValidations: [{
          ...source.sheets[0]!.dataValidations![0]!,
          formula2: undefined,
        }],
      }],
    })).toThrowError(/missing formula2/i);
  });

  it("rejects malformed conditional formats and reports unsupported rule extensions", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      differentialStyles: [{ fillColor: "#fee2e2" }],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        conditionalFormats: [{
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          priority: 1,
          stopIfTrue: false,
          differentialStyleIndex: 0,
          condition: { type: "cellValue", operator: "greaterThan", value: 1 },
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace(' priority="1"', ""),
    ))).toThrowError(/missing its priority/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('dxfId="0"', 'dxfId="9"'),
    ))).toThrowError(/missing differential style/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('sqref="A1"', 'sqref="A0"'),
    ))).toThrowError(/range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/styles.xml",
      (xml) => xml.replace('<dxfs count="1">', '<dxfs count="2">'),
    ))).toThrowError(/differential-style count/i);

    const iconSet = decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('type="cellIs"', 'type="iconSet"'),
    ));
    expect(iconSet.workbook.sheets[0]?.conditionalFormats).toBeUndefined();
    expect(iconSet.warnings).toContainEqual(expect.objectContaining({
      code: "conditional-formats",
      sheetName: "Rules",
    }));

    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        conditionalFormats: [{
          ...source.sheets[0]!.conditionalFormats![0]!,
          ranges: [],
        }],
      }],
    })).toThrowError(/has no ranges/i);
  });

  it("rejects malformed table parts and reports active table predicates", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        tables: [{
          id: 1,
          name: "DataTable",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          hasHeaders: true,
          showTotals: false,
          showFilterButtons: true,
          columns: [{ id: 1, name: "Name" }, { id: 2, name: "Value" }],
          style: {
            name: "TableStyleMedium2",
            firstColumn: false,
            lastColumn: false,
            bandedRows: true,
            bandedColumns: false,
          },
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/tables/table1.xml",
      (xml) => xml.replace('<tableColumns count="2">', '<tableColumns count="3">'),
    ))).toThrowError(/mismatched tableColumns count/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('<tableParts count="1">', '<tableParts count="2">'),
    ))).toThrowError(/tableParts count/i);

    const activeFilter = decodeXlsxCoreWorkbook(replacePart(
      "xl/tables/table1.xml",
      (xml) => xml.replace(
        /<autoFilter([^>]*)\/>/,
        '<autoFilter$1><filterColumn colId="1"><filters><filter val="Tea"/></filters></filterColumn></autoFilter>',
      ),
    ));
    expect(activeFilter.warnings).toContainEqual(expect.objectContaining({
      code: "tables-and-filters",
      sheetName: "Sheet1",
    }));
  });

  it("round-trips table semantics through PersistedState and warns only for active filters", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    [
      ["Product", "Qty", "Amount"],
      ["Tea", "2", "6"],
      ["Coffee", "3", "12"],
    ].forEach((values, row) => values.forEach((value, col) => (
      engine.setCellInput(sheetId, row, col, value)
    )));
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setTableTotalRow(table!.id, true)).not.toBeNull();
    expect(engine.setTableColumnTotal(table!.id, 2, "sum")).not.toBeNull();
    expect(engine.applyRangeFilter(sheetId, {
      topLeft: { row: 0, col: 4 },
      bottomRight: { row: 3, col: 5 },
    }, {})).toBe(true);
    const state = engine.createPersistedState();
    const sourceTable = state.tables![table!.id]!;
    sourceTable.columns[2]!.calculatedFormula = "=[@Qty]*2";
    sourceTable.columns[1]!.total = {
      function: "none",
      customFormula: "=COUNTIF(SalesData[Qty],\">0\")",
    };

    const serialized = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restoredTable = Object.values(parsed.state.tables ?? {})[0]!;
    const restoredSheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(restoredSheet.filters).toEqual({
      range: { start: { row: 0, col: 4 }, end: { row: 3, col: 5 } },
      criteria: {},
    });
    expect(restoredTable).toMatchObject({
      name: "SalesData",
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      hasHeaders: true,
      showTotals: true,
      style: { showFilterButtons: true, bandedRows: true },
    });
    expect(restoredTable.columns[2]).toMatchObject({
      calculatedFormula: "=[@Qty]*2",
      total: { function: "sum" },
    });
    expect(restoredTable.columns[1]?.total).toEqual({
      function: "none",
      customFormula: "=COUNTIF(SalesData[Qty],\">0\")",
    });
    expect(parsed.warnings).toEqual([]);

    state.sheets[sheetId]!.filters!.criteria[4] = { type: "equals", value: "Tea" };
    sourceTable.filter = {
      criteria: { 0: { type: "equals", value: "Tea" } },
    };
    const filtered = await serializeXlsxWorkbookFirstParty(state);
    expect(filtered.warnings).toEqual([expect.objectContaining({
      code: "tables-and-filters",
      sheetName: "Sheet1",
    })]);
  });

  it("round-trips supported conditional-format semantics through PersistedState", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheet = state.sheets[state.sheetOrder[0]!]!;
    const ranges = [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }];
    sheet.conditionalFormats = [
      {
        id: "value",
        ranges,
        priority: 0,
        stopIfTrue: true,
        condition: {
          type: "cellValue",
          operator: "greaterThan",
          value: { kind: "formula", formula: "=AVERAGE($A$1:$A$10)" },
        },
        format: {
          bold: true,
          italic: false,
          textColor: "#123456",
          bgColor: "#abcdef",
          align: "center",
          wrapStyle: "wrap",
          displayFormat: "0.00",
        },
      },
      {
        id: "text",
        ranges,
        priority: 1,
        condition: { type: "text", operator: "beginsWith", value: "Late" },
        format: { underline: true },
      },
      {
        id: "unique",
        ranges,
        priority: 2,
        condition: { type: "duplicateValues", operator: "unique" },
        format: { bgColor: "#fee2e2" },
      },
      {
        id: "average",
        ranges,
        priority: 3,
        condition: { type: "averageValues", operator: "atOrAboveAverage" },
        format: { textColor: "#166534" },
      },
      {
        id: "date",
        ranges,
        priority: 4,
        condition: { type: "date", operator: "thisMonth" },
        format: { bold: true },
      },
      {
        id: "scale",
        ranges,
        priority: 5,
        condition: {
          type: "colorScale",
          minColor: "#f8696b",
          min: { type: "number", value: 0 },
          midColor: "#ffeb84",
          mid: { type: "percentile", value: 50 },
          maxColor: "#63be7b",
          max: {
            type: "formula",
            value: { kind: "formula", formula: "=MAX($A$1:$A$10)" },
          },
        },
        format: {},
      },
      {
        id: "bar",
        ranges,
        priority: 6,
        condition: {
          type: "dataBar",
          color: "#5a8ac6",
          max: { type: "percent", value: 90 },
          showValue: false,
        },
        format: {},
      },
    ];

    const serialized = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.conditionalFormats).toHaveLength(7);
    expect(restored.conditionalFormats?.map((rule) => rule.condition)).toEqual(
      sheet.conditionalFormats.map((rule) => rule.condition),
    );
    expect(restored.conditionalFormats?.[0]).toMatchObject({
      priority: 0,
      stopIfTrue: true,
      format: {
        bold: true,
        italic: false,
        textColor: "#123456",
        bgColor: "#abcdef",
        align: "center",
        wrapStyle: "wrap",
        displayFormat: "0.00",
      },
    });
  });

  it("round-trips supported data-validation semantics through PersistedState", async () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 30, cols: 8 });
    const rulesSheetId = engine.getState().sheetOrder[0]!;
    engine.renameSheet(rulesSheetId, "Rules");
    const lookupSheetId = engine.addSheet();
    engine.renameSheet(lookupSheetId, "Lookup Values");
    ["Red", "Green", "Blue"].forEach((value, row) => {
      engine.setCellInput(rulesSheetId, row, 3, value);
      engine.setCellInput(lookupSheetId, row, 0, value);
    });
    expect(engine.defineNamedRange("AllowedColors", {
      sheetId: lookupSheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 0 },
    })).toBe(true);
    const cellRange = (row: number, col = 0) => [{
      start: { row, col },
      end: { row, col },
    }];

    expect(engine.addListDataValidationRule(rulesSheetId, {
      ranges: cellRange(0),
      source: { kind: "literal", values: ["North", "South"] },
      invalidBehavior: "reject",
      allowBlank: false,
      inputMessage: { title: "Region", message: "Choose a region" },
      errorMessage: { title: "Invalid", message: "Use a listed region" },
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(rulesSheetId, {
      ranges: cellRange(1),
      source: {
        kind: "range",
        sheetId: rulesSheetId,
        range: { start: { row: 0, col: 3 }, end: { row: 2, col: 3 } },
      },
      invalidBehavior: "warn",
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(rulesSheetId, {
      ranges: cellRange(2),
      source: {
        kind: "range",
        sheetId: lookupSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
      },
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(rulesSheetId, {
      ranges: cellRange(3),
      source: { kind: "namedRange", name: "AllowedColors" },
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(rulesSheetId, {
      ranges: cellRange(4),
      mode: "wholeNumber",
      operator: "between",
      operand: 1,
      operand2: 10,
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(rulesSheetId, {
      ranges: cellRange(5),
      mode: "decimal",
      operator: "greaterThan",
      operand: "=AVERAGE($D$1:$D$3)",
      invalidBehavior: "warn",
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(rulesSheetId, {
      ranges: cellRange(6),
      mode: "date",
      operator: "greaterThanOrEqual",
      operand: 45000,
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(rulesSheetId, {
      ranges: cellRange(7),
      mode: "time",
      operator: "lessThan",
      operand: 0.5,
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(rulesSheetId, {
      ranges: cellRange(8),
      mode: "textLength",
      operator: "notBetween",
      operand: 2,
      operand2: 20,
    })).not.toBeNull();
    expect(engine.addCustomFormulaDataValidationRule(rulesSheetId, {
      ranges: cellRange(9),
      formula: "=MOD(A10,2)=0",
    })).not.toBeNull();

    const sourceRules = engine.createPersistedState().sheets[rulesSheetId]!
      .dataValidationRules!;
    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restoredRules = parsed.state.sheets[parsed.state.sheetOrder[0]!]!
      .dataValidationRules!;
    const projectRules = (
      rules: typeof sourceRules,
      sheets: typeof parsed.state.sheets,
    ) => rules.map((rule) => ({
      ranges: rule.ranges,
      condition: rule.condition.kind === "list" && rule.condition.source.kind === "range"
        ? {
            ...rule.condition,
            source: {
              ...rule.condition.source,
              sheetId: sheets[rule.condition.source.sheetId]?.name,
            },
          }
        : rule.condition,
      invalidBehavior: rule.invalidBehavior,
      allowBlank: rule.allowBlank,
      inputMessage: rule.inputMessage,
      errorMessage: rule.errorMessage,
    })).sort((left, right) => (
      left.ranges[0]!.start.row - right.ranges[0]!.start.row
      || left.ranges[0]!.start.col - right.ranges[0]!.start.col
    ));

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restoredRules).toHaveLength(sourceRules.length);
    expect(projectRules(restoredRules, parsed.state.sheets))
      .toEqual(projectRules(sourceRules, engine.createPersistedState().sheets));
  });

  it("round-trips durable hyperlink targets without conflating display metadata and cell text", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const linksSheetId = engine.getState().sheetOrder[0]!;
    engine.renameSheet(linksSheetId, "Links");
    const targetSheetId = engine.addSheet();
    engine.renameSheet(targetSheetId, "Target Sheet");
    engine.setCellInput(linksSheetId, 0, 0, "Visible cell text");
    engine.setCellInput(linksSheetId, 1, 0, "Range link");
    engine.setCellInput(linksSheetId, 2, 0, "Named link");
    expect(engine.defineNamedRange("NamedTarget", {
      sheetId: targetSheetId,
      start: { row: 4, col: 1 },
      end: { row: 4, col: 1 },
    })).toBe(true);
    const source = engine.createPersistedState();
    source.sheets[linksSheetId]!.cells["0,0"]!.hyperlink = {
      kind: "external",
      target: "mailto:hello@example.com",
      tooltip: "Send mail",
      display: "Metadata display",
    };
    source.sheets[linksSheetId]!.cells["1,0"]!.hyperlink = {
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 2, col: 2 }, end: { row: 3, col: 3 } },
      tooltip: "Jump",
    };
    source.sheets[linksSheetId]!.cells["2,0"]!.hyperlink = {
      kind: "namedRange",
      name: "NamedTarget",
    };

    const serialized = await serializeXlsxWorkbookFirstParty(source);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.cells["0,0"]).toMatchObject({
      input: "Visible cell text",
      hyperlink: {
        kind: "external",
        target: "mailto:hello@example.com",
        tooltip: "Send mail",
        display: "Metadata display",
      },
    });
    expect(restored.cells["1,0"]?.hyperlink).toEqual({
      kind: "range",
      sheetId: "sheet-2",
      range: { start: { row: 2, col: 2 }, end: { row: 3, col: 3 } },
      tooltip: "Jump",
    });
    expect(restored.cells["2,0"]?.hyperlink).toEqual({
      kind: "namedRange",
      name: "NamedTarget",
    });
  });

  it("round-trips durable note authors and text without changing cell content", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Visible value");
    const source = engine.createPersistedState();
    source.sheets[sheetId]!.cells["0,0"]!.note = {
      author: "Ada Lovelace",
      text: "Review this value.\nKeep the formula unchanged.",
    };
    source.sheets[sheetId]!.cells["4,2"] = {
      input: "",
      value: null,
      note: { author: "Grace Hopper", text: "Note on an otherwise empty cell" },
    };

    const serialized = await serializeXlsxWorkbookFirstParty(source);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.cells["0,0"]).toMatchObject({
      input: "Visible value",
      note: {
        author: "Ada Lovelace",
        text: "Review this value.\nKeep the formula unchanged.",
      },
    });
    expect(restored.cells["4,2"]).toEqual({
      input: "",
      value: null,
      note: { author: "Grace Hopper", text: "Note on an otherwise empty cell" },
    });
  });

  it("round-trips durable worksheet print settings through the first-party path", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setWorksheetPrintSettings(sheetId, {
      orientation: "landscape",
      paperSize: { kind: "preset", id: "legal" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: true,
      printArea: [{ start: { row: 1, col: 1 }, end: { row: 20, col: 7 } }],
      manualRowBreaks: [8, 16],
      manualColumnBreaks: [4],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { center: { kind: "sheet-name" } },
        footer: {
          left: { kind: "text", text: "Internal & reviewed" },
          right: { kind: "page-number" },
        },
      },
    })).toBe(true);

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.printSettings).toEqual(engine.getWorksheetPrintSettings(sheetId));
    expect(parsed.state.namedRanges?.["_XLNM.PRINT_AREA"]).toBeUndefined();
    expect(parsed.state.namedRanges?.["_XLNM.PRINT_TITLES"]).toBeUndefined();
  });

  it("round-trips durable worksheet and cell protection through the first-party path", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Editable input");
    engine.setCellInput(sheetId, 1, 0, "=A1&\" reviewed\"");
    expect(engine.setCellProtection(sheetId, [{ row: 0, col: 0 }], {
      locked: false,
    })).toMatchObject({ ok: true });
    expect(engine.setCellProtection(sheetId, [{ row: 1, col: 0 }], {
      locked: true,
      hiddenFormula: true,
    })).toMatchObject({ ok: true });
    expect(engine.setWorksheetProtection(sheetId, {
      permissions: {
        selectLockedCells: false,
        formatCells: true,
        sort: true,
        autoFilter: true,
      },
      editableRanges: [{
        name: "OpenInput",
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        access: { kind: "open" },
      }],
    })).toBe(true);

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored.protection).toEqual(engine.getWorksheetProtection(sheetId));
    expect(restored.cells["0,0"]?.format).toMatchObject({ locked: false });
    expect(restored.cells["1,0"]?.format).toMatchObject({
      locked: true,
      hiddenFormula: true,
    });
  });

  it("round-trips checkbox validation through its explicit XLSX approximation", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      presentation: { kind: "checkbox" },
      invalidBehavior: "reject",
      allowBlank: true,
    })).not.toBeNull();

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);

    expect(serialized.warnings).toEqual([expect.objectContaining({
      code: "data-validation",
      sheetName: "Sheet1",
    })]);
    expect(parsed.warnings).toEqual([]);
    expect(parsed.state.sheets[parsed.state.sheetOrder[0]!]?.dataValidationRules)
      .toMatchObject([{
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
        condition: { kind: "boolean" },
        presentation: { kind: "checkbox" },
        invalidBehavior: "reject",
        allowBlank: true,
      }]);
  });

  it("warns while retaining the base rule for extension-only data-bar options", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.createPersistedState();
    const sheet = state.sheets[state.sheetOrder[0]!]!;
    sheet.conditionalFormats = [{
      id: "advanced-bar",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }],
      priority: 0,
      condition: {
        type: "dataBar",
        color: "#5a8ac6",
        negativeColor: "#dc2626",
        axisColor: "#111827",
        showValue: false,
      },
      format: {},
    }];

    const serialized = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);

    expect(serialized.warnings).toEqual([expect.objectContaining({
      code: "conditional-formats",
      sheetName: "Sheet1",
    })]);
    expect(parsed.state.sheets["sheet-1"]?.conditionalFormats?.[0]?.condition)
      .toEqual({
        type: "dataBar",
        color: "#5a8ac6",
        showValue: false,
      });
  });

  it("validates defined-name scope, uniqueness, names, and expressions", async () => {
    const emptyWorkbook: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };
    const base = encodeXlsxCoreWorkbook(emptyWorkbook);
    const workbookXml = new TextDecoder().decode(base.parts.get("xl/workbook.xml"));
    const withWorkbookXml = (definedNamesXml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/workbook.xml"),
      [
        "xl/workbook.xml",
        new TextEncoder().encode(workbookXml.replace(
          "<calcPr",
          `<definedNames>${definedNamesXml}</definedNames><calcPr`,
        )),
      ],
    ]);

    expect(() => decodeXlsxCoreWorkbook(withWorkbookXml(
      `<definedName name="Local" localSheetId="1">Sheet1!$A$1</definedName>`,
    ))).toThrowError(/missing local worksheet/i);
    expect(() => decodeXlsxCoreWorkbook(withWorkbookXml(
      `<definedName name="Rate"></definedName>`,
    ))).toThrowError(/no expression/i);
    const relative = await parseXlsxWorkbookFirstParty(await writeOoxmlArchive(withWorkbookXml(
      `<definedName name="Relative" localSheetId="0">Sheet1!A1</definedName>`,
    )));
    expect(relative.state.namedRanges?.["worksheet:sheet-1:RELATIVE"]).toMatchObject({
      refersTo: "=Sheet1!A1",
      baseCell: { row: 0, col: 0 },
    });
    await expect(parseXlsxWorkbookFirstParty(await writeOoxmlArchive(withWorkbookXml(
      `<definedName name="Backwards">Sheet1!$B$2:$A$1</definedName>`,
    )))).rejects.toMatchObject({ code: "invalid-file" });
    const linkedMetadata = await parseXlsxWorkbookFirstParty(await writeOoxmlArchive(
      encodeXlsxCoreWorkbook({
        ...emptyWorkbook,
        definedNames: [
          { name: "HiddenRate", expression: "0.2", hidden: true },
          { name: "_xlnm.Print_Area", expression: "Sheet1!$A$1" },
        ],
      }),
    ));
    expect(linkedMetadata.state.namedRanges?.HIDDENRATE).toMatchObject({
      name: "HiddenRate",
      refersTo: "=0.2",
    });
    expect(linkedMetadata.state.namedRanges?.["_XLNM.PRINT_AREA"]).toBeUndefined();
    expect(linkedMetadata.warnings).toContainEqual(expect.objectContaining({ code: "named-ranges" }));
    await expect(parseXlsxWorkbookFirstParty(await writeOoxmlArchive(
      encodeXlsxCoreWorkbook({
        ...emptyWorkbook,
        definedNames: [{ name: "Huge", expression: "Sheet1!$A$1:$XFD$1048576" }],
      }),
    ))).rejects.toMatchObject({ code: "file-too-large" });
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      definedNames: [
        { name: "Rate", expression: "0.2" },
        { name: "rate", expression: "0.3" },
      ],
    })).toThrowError(/duplicate defined names/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      definedNames: [{ name: "A1", expression: "=0.2" }],
    })).toThrowError(/defined name is invalid/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      definedNames: [{ name: "Rate", expression: "=0.2" }],
    })).toThrowError(/invalid expression/i);
  });

  it("round-trips durable range charts through the first-party XLSX path", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [0, 2, "Cost"],
      [1, 0, "Jan"],
      [1, 1, "10"],
      [1, 2, "4"],
      [2, 0, "Feb"],
      [2, 1, "15"],
      [2, 2, "6"],
    ] as const) engine.setCellInput(sheetId, row, col, input);
    const object = engine.createChartSheetObject(sheetId, {
      name: "Revenue chart",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 8,
        offsetY: 12,
        width: 420,
        height: 260,
      },
      chart: {
        type: "line",
        title: "Revenue and cost",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        legend: { position: "bottom", overlay: false },
        dataLabels: true,
        dataLabelOptions: { showValue: true, position: "center" },
        dataOptions: {
          blankCellMode: "connect",
          includeFilteredRows: false,
          includeHiddenColumns: false,
          includeHiddenRows: false,
        },
      },
    });
    expect(object).not.toBeNull();

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0];

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored).toMatchObject({
      kind: "chart",
      name: "Revenue chart",
      sheetId: "sheet-1",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 8,
        offsetY: 12,
        width: 420,
        height: 260,
      },
      chart: {
        type: "line",
        title: "Revenue and cost",
        source: {
          kind: "range",
          sheetId: "sheet-1",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        categorySource: {
          sheetId: "sheet-1",
          range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
        },
        series: [{
          nameSource: { sheetId: "sheet-1", cell: { row: 0, col: 1 } },
          valuesSource: {
            sheetId: "sheet-1",
            range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          },
        }, {
          nameSource: { sheetId: "sheet-1", cell: { row: 0, col: 2 } },
          valuesSource: {
            sheetId: "sheet-1",
            range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          },
        }],
        legend: { position: "bottom", overlay: false },
        dataLabels: true,
        dataLabelOptions: {
          position: "center",
          showCategoryName: false,
          showLegendKey: false,
          showPercentage: false,
          showSeriesName: false,
          showValue: true,
        },
        dataOptions: {
          blankCellMode: "connect",
          includeHiddenColumns: false,
          includeHiddenRows: false,
        },
      },
    });
  });

  it("round-trips durable combo and secondary-axis chart semantics", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, col, input] of [
      [0, 0, "Month"],
      [0, 1, "Revenue"],
      [0, 2, "Margin"],
      [1, 0, "1"],
      [1, 1, "10"],
      [1, 2, "0.25"],
      [2, 0, "2"],
      [2, 1, "15"],
      [2, 2, "0.4"],
    ] as const) engine.setCellInput(sheetId, row, col, input);
    expect(engine.createChartSheetObject(sheetId, {
      name: "Revenue combo",
      anchor: {
        cell: { row: 1, col: 4 },
        offsetX: 8,
        offsetY: 12,
        width: 440,
        height: 280,
      },
      chart: {
        type: "column",
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          orientation: "columns",
        },
        series: [
          { sourceIndex: 0 },
          {
            axisGroup: "secondary",
            chartType: "line",
            sourceIndex: 1,
            style: {
              line: { color: "#7c3aed", dash: "dash", width: 2 },
              marker: { shape: "circle", size: 8 },
            },
          },
        ],
        axes: {
          primaryValue: { maximum: 20, minimum: 0 },
          secondaryCategory: { labelRotation: -30, reverse: true },
          secondaryValue: {
            majorUnit: 0.25,
            maximum: 1,
            minimum: 0,
            numberFormat: "0%",
            title: { text: "Margin" },
          },
        },
      },
    })).not.toBeNull();

    const serialized = await serializeXlsxWorkbookFirstParty(engine.createPersistedState());
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = Object.values(parsed.state.sheetObjects ?? {})[0]?.chart;

    expect(serialized.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    expect(restored).toMatchObject({
      type: "column",
      axes: {
        primaryValue: { maximum: 20, minimum: 0 },
        secondaryCategory: { labelRotation: -30, reverse: true },
        secondaryValue: {
          majorUnit: 0.25,
          maximum: 1,
          minimum: 0,
          numberFormat: "0%",
          title: { text: "Margin" },
        },
      },
    });
    expect(restored?.series?.map((series) => ({
      axisGroup: series.axisGroup ?? "primary",
      chartType: series.chartType ?? "column",
      style: series.style,
    }))).toEqual([
      { axisGroup: "primary", chartType: "column", style: undefined },
      {
        axisGroup: "secondary",
        chartType: "line",
        style: {
          line: { color: "#7c3aed", dash: "dash", width: 2 },
          marker: { shape: "circle", size: 8 },
        },
      },
    ]);
  });

  it("round-trips the supported PersistedState slice deterministically", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.renameSheet(sheetId, "Core Data");
    engine.setSheetGridlinesVisibility(sheetId, false);
    engine.setFreezePanes(sheetId, 1, 1);
    engine.setCellInput(sheetId, 0, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "12.5");
    engine.setCellInput(sheetId, 2, 0, "7.5");
    engine.setCellInput(sheetId, 3, 0, "=A2+A3");
    engine.setCellInput(sheetId, 4, 0, "TRUE");
    engine.setCellInput(sheetId, 5, 0, "=1/0");
    engine.setCellInput(sheetId, 6, 0, "Revenue");
    engine.setCellInput(sheetId, 8, 0, "2026-08-18");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Aptos",
      fontSize: 14,
      textColor: "#166534",
      bgColor: "#dcfce7",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 1,
    });
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], {
      displayFormat: "$#,##0.00",
    });
    engine.setColumnWidth(sheetId, 0, 168);
    engine.setRowHeight(sheetId, 0, 36);
    engine.hideRows(sheetId, 9);
    engine.hideColumns(sheetId, 3);
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 1, 0),
      style: { color: "#ff0000", width: 3, lineStyle: "solid" },
    }]);
    engine.mergeRange(sheetId, {
      topLeft: { row: 7, col: 0 },
      bottomRight: { row: 7, col: 2 },
    });
    expect(engine.defineNamedRange("RevenueValues", {
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      comment: "Workbook revenue",
    })).toBe(true);
    expect(engine.defineNamedRange("RevenueValues", {
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      scope: { kind: "worksheet", sheetId },
      comment: "Local revenue",
    })).toBe(true);
    expect(engine.defineNamedFormula("TaxRate", {
      refersTo: "=0.2",
      baseSheetId: sheetId,
      comment: "Sales tax",
    })).toBe(true);
    expect(engine.defineNamedFormula("RevenueAreas", {
      refersTo: "=$A$2:$A$3,$E$1:$E$2",
      baseSheetId: sheetId,
    })).toBe(true);
    const hiddenSheetId = engine.addSheet();
    engine.renameSheet(hiddenSheetId, "Archive");
    engine.setSheetVisibility(hiddenSheetId, "hidden");
    const state = engine.createPersistedState();

    const first = await serializeXlsxWorkbookFirstParty(state);
    const second = await serializeXlsxWorkbookFirstParty(state);
    const parsed = await parseXlsxWorkbookFirstParty(first.bytes);
    const restoredId = parsed.state.sheetOrder[0]!;
    const restored = parsed.state.sheets[restoredId]!;

    expect(first.warnings.map((warning) => warning.code)).toEqual(["dimensions-approximated"]);
    expect(first.bytes).toEqual(second.bytes);
    expect(parsed.warnings.map((warning) => warning.code)).toEqual(["dimensions-approximated"]);
    expect(parsed.state.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(restored).toMatchObject({
      name: "Core Data",
      visibility: "visible",
      showGridlines: false,
      frozenRows: 1,
      frozenColumns: 1,
    });
    expect(parsed.state.sheets["sheet-2"]).toMatchObject({
      name: "Archive",
      visibility: "hidden",
    });
    expect(parsed.state.namedRanges?.REVENUEVALUES).toMatchObject({
      name: "RevenueValues",
      sheetId: "sheet-1",
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
      scope: { kind: "workbook" },
      comment: "Workbook revenue",
    });
    expect(parsed.state.namedRanges?.["worksheet:sheet-1:REVENUEVALUES"]).toMatchObject({
      name: "RevenueValues",
      sheetId: "sheet-1",
      scope: { kind: "worksheet", sheetId: "sheet-1" },
      comment: "Local revenue",
    });
    expect(parsed.state.namedRanges?.TAXRATE).toMatchObject({
      name: "TaxRate",
      sheetId: "sheet-1",
      refersTo: "=0.2",
      baseCell: { row: 0, col: 0 },
      comment: "Sales tax",
    });
    expect(parsed.state.namedRanges?.REVENUEAREAS).toMatchObject({
      name: "RevenueAreas",
      refersTo: "=$A$2:$A$3,$E$1:$E$2",
      baseCell: { row: 0, col: 0 },
    });
    expect(restored.cells["0,0"]).toMatchObject({ input: "Revenue", value: "Revenue" });
    expect(restored.cells["0,0"]?.format).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Aptos",
      fontSize: 14,
      textColor: "#166534",
      bgColor: "#dcfce7",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 1,
    });
    expect(restored.cells["1,0"]).toMatchObject({
      input: "12.5",
      value: { kind: "number", value: 12.5 },
    });
    expect(restored.cells["3,0"]).toMatchObject({
      input: "=A2+A3",
      value: { kind: "number", value: 20 },
      source: { kind: "formula" },
    });
    expect(restored.cells["4,0"]).toMatchObject({ input: "TRUE", value: true });
    expect(restored.cells["5,0"]?.value?.toString()).toBe("#DIV/0!");
    expect(restored.cells["8,0"]).toMatchObject({
      source: { kind: "temporal", temporalKind: "date" },
      format: { displayFormat: "m/d/yyyy" },
    });
    expect(restored.columnWidths[0]).toBeCloseTo(168, 0);
    expect(restored.rowHeights[0]).toBeCloseTo(36, 0);
    expect(restored.hiddenRows?.[9]).toBe(true);
    expect(restored.hiddenColumns?.[3]).toBe(true);
    expect(getCellBorderStyle(restored.borderEdges, 0, 0, "bottom")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "solid",
    });
    expect(restored.merges["7,0"]).toEqual({
      start: { row: 7, col: 0 },
      end: { row: 7, col: 2 },
    });

    const oracle = new ExcelJS.Workbook();
    await oracle.xlsx.load(first.bytes as never);
    expect(oracle.worksheets.map((sheet) => sheet.name)).toEqual(["Core Data", "Archive"]);
    expect(oracle.getWorksheet("Archive")?.state).toBe("hidden");
    expect(oracle.getWorksheet("Core Data")?.getCell("A4").value).toMatchObject({
      formula: "A2+A3",
      result: 20,
    });
    const oracleCore = oracle.getWorksheet("Core Data")!;
    expect(oracleCore.getCell("A1").font).toMatchObject({ bold: true, italic: true });
    expect(oracleCore.getCell("A2").numFmt).toBe("$#,##0.00");
    expect(oracleCore.getColumn(1).width).toBeCloseTo((168 - 5) / 7, 6);
    expect(oracleCore.getRow(1).height).toBe(27);
    expect(oracleCore.getColumn(4).hidden).toBe(true);
    expect(oracleCore.getRow(10).hidden).toBe(true);
  });

  it("imports ExcelJS output with cached formulas and explicit compatibility warnings", async () => {
    const workbook = new ExcelJS.Workbook();
    const data = workbook.addWorksheet("Imported", {
      views: [{ state: "frozen", xSplit: 1, ySplit: 1, showGridLines: false }],
    });
    data.getCell("A1").value = "Name";
    data.getCell("A1").font = { bold: true };
    data.getCell("A2").value = 25;
    data.getCell("B2").value = { formula: "A2*2", result: 50 };
    data.mergeCells("A3:B3");
    const archive = workbook.addWorksheet("Archive");
    archive.state = "hidden";

    const bytes = Uint8Array.from(
      await workbook.xlsx.writeBuffer() as unknown as Uint8Array,
    );
    const parsed = await parseXlsxWorkbookFirstParty(bytes);
    const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(sheet).toMatchObject({
      name: "Imported",
      showGridlines: false,
      frozenRows: 1,
      frozenColumns: 1,
    });
    expect(sheet.cells["1,1"]).toMatchObject({
      input: "=A2*2",
      value: { kind: "number", value: 50 },
    });
    expect(sheet.cells["0,0"]?.format).toMatchObject({ bold: true });
    expect(sheet.merges["2,0"]).toEqual({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(parsed.state.sheets["sheet-2"]?.visibility).toBe("hidden");
    expect(parsed.warnings.map((warning) => warning.code)).toContain("print-settings");
    expect(parsed.warnings.map((warning) => warning.code)).not.toContain("unsupported-cell-style");
  });

  it("canonicalizes shared formulas and maps legacy arrays into spill state", async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Formula Families");
    sheet.getCell("A1").value = 10;
    sheet.getCell("B1").value = 20;
    sheet.fillFormula("A2:B3", "A1+$A$1", [[20, 30], [30, 40]]);
    (sheet.fillFormula as unknown as (
      range: string,
      formula: string,
      results: number[][],
      shareType: string,
    ) => void)("D2:E3", "_xlfn.SEQUENCE(2,2)", [[1, 2], [3, 4]], "array");

    const bytes = Uint8Array.from(
      await workbook.xlsx.writeBuffer() as unknown as Uint8Array,
    );
    const parsed = await parseXlsxWorkbookFirstParty(bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(restored.cells["1,0"]?.input).toBe("=A1+$A$1");
    expect(restored.cells["1,1"]?.input).toBe("=B1+$A$1");
    expect(restored.cells["2,0"]?.input).toBe("=A2+$A$1");
    expect(restored.cells["2,1"]?.input).toBe("=B2+$A$1");
    expect(restored.cells["1,3"]).toMatchObject({
      input: "=SEQUENCE(2,2)",
      value: { kind: "number", value: 1 },
      spill: { kind: "anchor", width: 2, height: 2 },
    });
    expect(restored.cells["1,4"]).toMatchObject({
      input: "",
      value: { kind: "number", value: 2 },
      spill: { kind: "child", anchor: { row: 1, col: 3 } },
    });
    expect(restored.cells["2,3"]?.spill).toEqual({
      kind: "child",
      anchor: { row: 1, col: 3 },
    });
    expect(restored.cells["2,4"]?.value).toEqual({ kind: "number", value: 4 });
    expect(parsed.warnings).toContainEqual(expect.objectContaining({
      code: "formula-result",
      sheetName: "Formula Families",
    }));
  });

  it("round-trips dynamic arrays with Office metadata and cached spill values", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "=SEQUENCE(2,2,10,5)");
    const source = engine.createPersistedState();
    expect(source.sheets[sheetId]?.cells["0,0"]?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });

    const serialized = await serializeXlsxWorkbookFirstParty(source);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const parsed = await parseXlsxWorkbookFirstParty(serialized.bytes);
    const restored = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;

    expect(serialized.warnings).toEqual([]);
    expect(pkg.parts.has("xl/metadata.xml")).toBe(true);
    expect(decoded.workbook.sheets[0]?.cells[0]?.formula).toEqual({
      kind: "dynamic-array",
      expression: "SEQUENCE(2,2,10,5)",
      reference: "A1:B2",
    });
    expect(restored.cells["0,0"]).toMatchObject({
      input: "=SEQUENCE(2,2,10,5)",
      value: { kind: "number", value: 10 },
      spill: { kind: "anchor", width: 2, height: 2 },
    });
    expect(restored.cells["0,1"]).toMatchObject({
      input: "",
      value: { kind: "number", value: 15 },
      spill: { kind: "child", anchor: { row: 0, col: 0 } },
    });
    expect(restored.cells["1,0"]?.value).toEqual({ kind: "number", value: 20 });
    expect(restored.cells["1,1"]?.value).toEqual({ kind: "number", value: 25 });
    expect(parsed.warnings).toEqual([]);

    const oracle = new ExcelJS.Workbook();
    await oracle.xlsx.load(serialized.bytes as never);
    expect(oracle.worksheets[0]?.getCell("A1").value).toMatchObject({
      formula: "_xlfn.SEQUENCE(2,2,10,5)",
      result: 10,
    });
  });

  it("flattens data tables and rejects malformed formula families", async () => {
    const emptyWorkbook: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };
    const base = encodeXlsxCoreWorkbook(emptyWorkbook);
    const withWorksheet = (xml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", new TextEncoder().encode(xml)],
    ]);
    const worksheet = (cellXml: string) => (
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + cellXml
      + `</row></sheetData></worksheet>`
    );

    const dataTable = await parseXlsxWorkbookFirstParty(await writeOoxmlArchive(withWorksheet(
      worksheet(`<c r="A1"><f t="dataTable" ref="A1:B2"/><v>7</v></c>`),
    )));
    expect(dataTable.state.sheets["sheet-1"]?.cells["0,0"]).toMatchObject({
      input: "7",
      value: { kind: "number", value: 7 },
      source: { kind: "number" },
    });
    expect(dataTable.warnings).toContainEqual(expect.objectContaining({
      code: "formula-result",
    }));

    await expect(parseXlsxWorkbookFirstParty(await writeOoxmlArchive(withWorksheet(
      worksheet(`<c r="A1"><f t="shared" si="4"/><v>1</v></c>`),
    )))).rejects.toMatchObject({ code: "invalid-file" });

    await expect(parseXlsxWorkbookFirstParty(await writeOoxmlArchive(withWorksheet(
      worksheet(`<c r="A1"><f t="array" ref="A1:XFD1048576">1</f><v>1</v></c>`),
    )))).rejects.toMatchObject({ code: "file-too-large" });

    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      sheets: [{
        ...emptyWorkbook.sheets[0]!,
        cells: [{
          row: 0,
          col: 0,
          formula: { kind: "shared", expression: null, sharedIndex: 4 },
        }],
      }],
    })).toThrowError(/missing anchor/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...emptyWorkbook,
      sheets: [{
        ...emptyWorkbook.sheets[0]!,
        cells: [{
          row: 0,
          col: 0,
          formula: { kind: "data-table", expression: null, reference: "A1:B2" },
        }],
      }],
    })).toThrowError(/import-only/i);
  });

  it("flattens inline rich text and rejects invalid shared-string references", async () => {
    const base = encodeXlsxCoreWorkbook({
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "base" } }],
        merges: [],
      }],
    });
    const richWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + `<c r="A1" t="inlineStr"><is><r><t>Rich </t></r><r><t>text</t></r></is></c>`
      + `</row></sheetData></worksheet>`,
    );
    const richPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", richWorksheet],
    ]);
    const rich = await parseXlsxWorkbookFirstParty(await writeOoxmlArchive(richPackage));
    expect(rich.state.sheets["sheet-1"]?.cells["0,0"]?.value).toBe("Rich text");
    expect(rich.warnings.map((warning) => warning.code)).toContain("rich-text");

    const invalidWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="${SPREADSHEETML_NAMESPACE}"><sheetData><row r="1">`
      + `<c r="A1" t="s"><v>999</v></c></row></sheetData></worksheet>`,
    );
    const invalidPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", invalidWorksheet],
    ]);
    await expect(parseXlsxWorkbookFirstParty(await writeOoxmlArchive(invalidPackage)))
      .rejects.toBeInstanceOf(XlsxWorkbookFormatError);
  });
});
