import { describe, expect, it } from "vitest";
import {
  RELATIONSHIPS_NAMESPACE_URI,
  addRelationship,
  createRelationshipSet,
  nextRelationshipId,
  parseRelationships,
  relationshipPartNameForSource,
  resolveRelationshipTarget,
  sourcePartNameForRelationshipPart,
  writeRelationships,
} from "../index";

const WORKSHEET_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const HYPERLINK_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

describe("OPC relationships", () => {
  it("derives relationship part and source names", () => {
    expect(relationshipPartNameForSource(null)).toBe("_rels/.rels");
    expect(relationshipPartNameForSource("workbook.xml")).toBe("_rels/workbook.xml.rels");
    expect(relationshipPartNameForSource("xl/workbook.xml"))
      .toBe("xl/_rels/workbook.xml.rels");
    expect(sourcePartNameForRelationshipPart("_rels/.rels")).toBeNull();
    expect(sourcePartNameForRelationshipPart("_rels/workbook.xml.rels"))
      .toBe("workbook.xml");
    expect(sourcePartNameForRelationshipPart("xl/_rels/workbook.xml.rels"))
      .toBe("xl/workbook.xml");
  });

  it.each([
    "xl/work book.xml",
    "xl/workbook.",
    "xl/%77orkbook.xml",
    "xl/.../workbook.xml",
    "xl/workbook[1].xml",
    "xl/café.xml",
    "xl/bad%name.xml",
  ])("rejects non-canonical OPC part name %s", (partName) => {
    expect(() => relationshipPartNameForSource(partName)).toThrowError(
      expect.objectContaining({ code: "invalid-part-name", partName }),
    );
  });

  it("accepts canonical percent-encoding for reserved and UTF-8 characters", () => {
    expect(relationshipPartNameForSource("xl/workbook%20copy.xml"))
      .toBe("xl/_rels/workbook%20copy.xml.rels");
    expect(relationshipPartNameForSource("xl/caf%C3%A9.xml"))
      .toBe("xl/_rels/caf%C3%A9.xml.rels");
  });

  it("resolves root, relative, absolute, parent, and fragment targets safely", () => {
    expect(resolveRelationshipTarget(null, "xl/workbook.xml")).toEqual({
      partName: "xl/workbook.xml",
      fragment: null,
    });
    expect(resolveRelationshipTarget("xl/workbook.xml", "worksheets/sheet1.xml"))
      .toEqual({ partName: "xl/worksheets/sheet1.xml", fragment: null });
    expect(resolveRelationshipTarget("xl/worksheets/sheet1.xml", "../tables/table1.xml"))
      .toEqual({ partName: "xl/tables/table1.xml", fragment: null });
    expect(resolveRelationshipTarget("xl/workbook.xml", "/docProps/core.xml"))
      .toEqual({ partName: "docProps/core.xml", fragment: null });
    expect(resolveRelationshipTarget("xl/drawings/drawing1.xml", "#Sheet2!A1"))
      .toEqual({ partName: "xl/drawings/drawing1.xml", fragment: "Sheet2!A1" });
  });

  it("parses internal, fragment, and external relationship targets", () => {
    const set = parseRelationships(`<?xml version="1.0"?>
      <Relationships xmlns="${RELATIONSHIPS_NAMESPACE_URI}">
        <Relationship Id="rId1" Type="${WORKSHEET_RELATIONSHIP}" Target="worksheets/sheet1.xml"/>
        <Relationship Id="anchor" Type="${HYPERLINK_RELATIONSHIP}" Target="#Sheet2!A1"/>
        <Relationship Id="rId3" Type="${HYPERLINK_RELATIONSHIP}" Target="https://example.com/a" TargetMode="External"/>
      </Relationships>`, "xl/workbook.xml");

    expect(set.relationships).toEqual([
      expect.objectContaining({
        id: "rId1",
        targetMode: "internal",
        resolvedTarget: { partName: "xl/worksheets/sheet1.xml", fragment: null },
      }),
      expect.objectContaining({
        id: "anchor",
        resolvedTarget: { partName: "xl/workbook.xml", fragment: "Sheet2!A1" },
      }),
      expect.objectContaining({ id: "rId3", targetMode: "external", resolvedTarget: null }),
    ]);
  });

  it("allocates the first free rId and writes relationships deterministically", () => {
    let set = createRelationshipSet("xl/workbook.xml", [
      { id: "rId3", type: WORKSHEET_RELATIONSHIP, target: "worksheets/sheet3.xml" },
      { id: "rId1", type: WORKSHEET_RELATIONSHIP, target: "worksheets/sheet1.xml" },
    ]);
    expect(nextRelationshipId(set.relationships)).toBe("rId2");
    set = addRelationship(set, {
      type: WORKSHEET_RELATIONSHIP,
      target: "worksheets/sheet2.xml",
    });

    const reordered = createRelationshipSet(
      "xl/workbook.xml",
      [...set.relationships].reverse().map((relationship) => ({
        id: relationship.id,
        type: relationship.type,
        target: relationship.target,
        targetMode: relationship.targetMode,
      })),
    );
    const bytes = writeRelationships(set);
    expect(writeRelationships(reordered)).toEqual(bytes);
    expect(parseRelationships(bytes, "xl/workbook.xml").relationships.map(({ id }) => id))
      .toEqual(["rId1", "rId2", "rId3"]);
  });

  it.each([
    ["root escape", "../../evil.xml", "unsafe-relationship-target"],
    ["encoded traversal", "%2e%2e/evil.xml", "unsafe-relationship-target"],
    ["encoded separator", "safe%2Fevil.xml", "unsafe-relationship-target"],
    ["absolute URI", "https://example.com/evil.xml", "unsafe-relationship-target"],
    ["query component", "sheet.xml?download=1", "unsafe-relationship-target"],
    ["backslashes", "worksheets\\sheet1.xml", "unsafe-relationship-target"],
  ])("rejects unsafe internal target: %s", (_label, target, code) => {
    expect(() => resolveRelationshipTarget("xl/workbook.xml", target, "rId1"))
      .toThrowError(expect.objectContaining({ code }));
  });

  it("rejects malformed relationship markup and duplicate IDs", () => {
    expect(() => parseRelationships(
      `<Relationships xmlns="${RELATIONSHIPS_NAMESPACE_URI}">`
        + `<Relationship Id="rId1" Type="${WORKSHEET_RELATIONSHIP}" Target="sheet1.xml"/>`
        + `<Relationship Id="rId1" Type="${WORKSHEET_RELATIONSHIP}" Target="sheet2.xml"/>`
        + `</Relationships>`,
      "xl/workbook.xml",
    )).toThrowError(expect.objectContaining({ code: "duplicate-relationship-id" }));

    expect(() => parseRelationships(
      `<Relationships xmlns="${RELATIONSHIPS_NAMESPACE_URI}">`
        + `<Relationship Id="1bad" Type="${WORKSHEET_RELATIONSHIP}" Target="sheet1.xml"/>`
        + `</Relationships>`,
      "xl/workbook.xml",
    )).toThrowError(expect.objectContaining({ code: "invalid-relationship" }));

    expect(() => parseRelationships(
      `<Relationships xmlns="urn:wrong"/>`,
      null,
    )).toThrowError(expect.objectContaining({ code: "invalid-relationship" }));

    expect(() => parseRelationships(
      `<?xml version="1.0"?><!-- no relationships root -->`,
      null,
    )).toThrowError(expect.objectContaining({ code: "invalid-relationship" }));
  });
});


it("round-trips opaque fragments and user external targets", () => {
  const set = createRelationshipSet("xl/workbook.xml", [
    {id: "anchor", type: HYPERLINK_RELATIONSHIP, target: "#'My Sheet %'!A1\""},
    {id: "external", type: HYPERLINK_RELATIONSHIP, target: "C:\\My Files\\100%.xlsx", targetMode: "external"},
  ]);
  const parsed = parseRelationships(writeRelationships(set), "xl/workbook.xml");
  expect(parsed.relationships).toHaveLength(2);
  expect(parsed.relationships).toEqual(set.relationships);
  expect(parsed.relationships[0]?.resolvedTarget).toEqual({partName: "xl/workbook.xml", fragment: "'My Sheet %'!A1\""});
  expect(parsed.relationships[1]?.target).toBe("C:\\My Files\\100%.xlsx");
});

it.each(["#bad#fragment", "#bad\u0001fragment", "folder/my file.xml", "folder/bad%.xml"])("keeps unsafe internal target %s rejected in both directions", target => {
  expect(() => createRelationshipSet("xl/workbook.xml", [{type: HYPERLINK_RELATIONSHIP, target}])).toThrow();
  expect(() => resolveRelationshipTarget("xl/workbook.xml", target)).toThrow();
});
