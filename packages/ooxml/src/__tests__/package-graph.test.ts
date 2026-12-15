import { describe, expect, it } from "vitest";
import {
  CONTENT_TYPES_PART_NAME,
  RELATIONSHIPS_CONTENT_TYPE,
  createContentTypeRegistry,
  createOoxmlPackage,
  createRelationshipSet,
  readOoxmlPackageGraph,
  writeContentTypes,
  writeRelationships,
  type OoxmlPackage,
} from "../index";

const WORKBOOK_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const WORKSHEET_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const OFFICE_DOCUMENT_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const WORKSHEET_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";

function minimalPackage(options: {
  workbookTarget?: string;
  includeSheetContentType?: boolean;
  includeSheet?: boolean;
} = {}): OoxmlPackage {
  const contentTypes = createContentTypeRegistry({
    defaults: [["rels", RELATIONSHIPS_CONTENT_TYPE]],
    overrides: [
      ["xl/workbook.xml", WORKBOOK_CONTENT_TYPE],
      ...(options.includeSheetContentType === false
        ? []
        : [["xl/worksheets/sheet1.xml", WORKSHEET_CONTENT_TYPE] as const]),
    ],
  });
  const rootRelationships = createRelationshipSet(null, [{
    id: "rId1",
    type: OFFICE_DOCUMENT_RELATIONSHIP,
    target: "xl/workbook.xml",
  }]);
  const workbookRelationships = createRelationshipSet("xl/workbook.xml", [{
    id: "rId1",
    type: WORKSHEET_RELATIONSHIP,
    target: options.workbookTarget ?? "worksheets/sheet1.xml",
  }]);

  return createOoxmlPackage([
    [CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes)],
    ["_rels/.rels", writeRelationships(rootRelationships)],
    ["xl/workbook.xml", new TextEncoder().encode("<workbook/>")],
    ["xl/_rels/workbook.xml.rels", writeRelationships(workbookRelationships)],
    ...(options.includeSheet === false
      ? []
      : [[
          "xl/worksheets/sheet1.xml",
          new TextEncoder().encode("<worksheet/>"),
        ] as const]),
  ]);
}

describe("OPC package graph", () => {
  it("reads and validates content types and relationship sets", () => {
    const pkg = minimalPackage();
    const graph = readOoxmlPackageGraph(pkg);

    expect(graph.contentTypeByPart).toEqual(new Map([
      ["_rels/.rels", RELATIONSHIPS_CONTENT_TYPE],
      ["xl/_rels/workbook.xml.rels", RELATIONSHIPS_CONTENT_TYPE],
      ["xl/workbook.xml", WORKBOOK_CONTENT_TYPE],
      ["xl/worksheets/sheet1.xml", WORKSHEET_CONTENT_TYPE],
    ]));
    expect(graph.relationshipsBySource.get(null)?.relationships[0]?.resolvedTarget)
      .toEqual({ partName: "xl/workbook.xml", fragment: null });
    expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships[0]?.resolvedTarget)
      .toEqual({ partName: "xl/worksheets/sheet1.xml", fragment: null });
  });

  it("does not mutate or reinterpret ordinary and unknown part bytes", () => {
    const pkg = minimalPackage();
    const workbookBytes = pkg.parts.get("xl/workbook.xml");
    expect(workbookBytes).toBeDefined();
    const before = Uint8Array.from(workbookBytes ?? []);
    readOoxmlPackageGraph(pkg);
    expect(pkg.parts.get("xl/workbook.xml")).toEqual(before);
  });

  it("rejects missing content types, dangling targets, and missing overrides", () => {
    expect(() => readOoxmlPackageGraph(createOoxmlPackage()))
      .toThrowError(expect.objectContaining({ code: "missing-content-types" }));
    expect(() => readOoxmlPackageGraph(minimalPackage({
      workbookTarget: "worksheets/missing.xml",
    }))).toThrowError(expect.objectContaining({ code: "dangling-relationship" }));
    expect(() => readOoxmlPackageGraph(minimalPackage({
      includeSheetContentType: false,
    }))).toThrowError(expect.objectContaining({ code: "missing-content-type" }));
  });

  it("rejects orphan relationship parts and overrides", () => {
    const base = minimalPackage();
    const orphanRelationships = createRelationshipSet("xl/missing.xml");
    const withOrphan = createOoxmlPackage([
      ...base.parts,
      ["xl/_rels/missing.xml.rels", writeRelationships(orphanRelationships)],
    ]);
    expect(() => readOoxmlPackageGraph(withOrphan)).toThrowError(
      expect.objectContaining({ code: "orphan-relationship-part" }),
    );

    const registryWithOrphan = createContentTypeRegistry({
      defaults: [["rels", RELATIONSHIPS_CONTENT_TYPE]],
      overrides: [["xl/missing.xml", "application/xml"]],
    });
    const invalidOverride = createOoxmlPackage([
      [CONTENT_TYPES_PART_NAME, writeContentTypes(registryWithOrphan)],
    ]);
    expect(() => readOoxmlPackageGraph(invalidOverride)).toThrowError(
      expect.objectContaining({ code: "invalid-content-types" }),
    );
  });

  it("rejects relationships targeting package metadata", () => {
    expect(() => readOoxmlPackageGraph(minimalPackage({
      workbookTarget: "/[Content_Types].xml",
    }))).toThrowError(expect.objectContaining({ code: "invalid-relationship" }));
    expect(() => readOoxmlPackageGraph(minimalPackage({
      workbookTarget: "/_rels/.rels",
    }))).toThrowError(expect.objectContaining({ code: "invalid-relationship" }));
  });
});


it("skips and reports relationships missing Id, Type, or Target", () => {
  const parts = new Map(minimalPackage().parts);
  parts.set("xl/_rels/workbook.xml.rels", new TextEncoder().encode(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="${WORKSHEET_RELATIONSHIP}" Target="worksheets/sheet1.xml"/>
    <Relationship Type="urn:missing-id" TargetMode="External" Target="file.xlsx"/>
    <Relationship Id="missingTarget" Type="urn:missing-target"/>
    <Relationship Id="missingType" Target="file.xlsx"/>
  </Relationships>`));
  const graph = readOoxmlPackageGraph(createOoxmlPackage(parts));
  expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships).toHaveLength(1);
  expect(graph.ignoredRelationships).toEqual([
    {sourcePartName: "xl/workbook.xml", missingAttributes: ["Id"]},
    {sourcePartName: "xl/workbook.xml", missingAttributes: ["Target"]},
    {sourcePartName: "xl/workbook.xml", missingAttributes: ["Type"]},
  ]);
});
