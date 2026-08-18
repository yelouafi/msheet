import { describe, expect, it } from "vitest";
import {
  CONTENT_TYPES_NAMESPACE_URI,
  createContentTypeRegistry,
  parseContentTypes,
  registerDefaultContentType,
  registerOverrideContentType,
  resolvePartContentType,
  writeContentTypes,
} from "../index";

const RELS_CONTENT_TYPE = "application/vnd.openxmlformats-package.relationships+xml";
const WORKBOOK_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

describe("OPC content types", () => {
  it("parses defaults and overrides and resolves overrides first", () => {
    const registry = parseContentTypes(`<?xml version="1.0"?>
      <Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}">
        <Default Extension="rels" ContentType="${RELS_CONTENT_TYPE}"/>
        <Default Extension="XML" ContentType="application/xml"/>
        <Override PartName="/xl/workbook.xml" ContentType="${WORKBOOK_CONTENT_TYPE}"/>
      </Types>`);

    expect([...registry.defaults]).toEqual([
      ["rels", RELS_CONTENT_TYPE],
      ["xml", "application/xml"],
    ]);
    expect([...registry.overrides]).toEqual([
      ["xl/workbook.xml", WORKBOOK_CONTENT_TYPE],
    ]);
    expect(resolvePartContentType(registry, "_rels/.rels")).toBe(RELS_CONTENT_TYPE);
    expect(resolvePartContentType(registry, "xl/styles.XML")).toBe("application/xml");
    expect(resolvePartContentType(registry, "xl/workbook.xml")).toBe(WORKBOOK_CONTENT_TYPE);
    expect(resolvePartContentType(registry, "xl/no-extension")).toBeUndefined();
  });

  it("writes deterministic registration order and round-trips", () => {
    const first = createContentTypeRegistry({
      defaults: [
        ["xml", "application/xml"],
        ["rels", RELS_CONTENT_TYPE],
      ],
      overrides: [
        ["xl/worksheets/sheet1.xml", "application/vnd.test.worksheet+xml"],
        ["xl/workbook.xml", WORKBOOK_CONTENT_TYPE],
      ],
    });
    const second = createContentTypeRegistry({
      defaults: [...first.defaults].reverse(),
      overrides: [...first.overrides].reverse(),
    });

    const firstBytes = writeContentTypes(first);
    expect(writeContentTypes(second)).toEqual(firstBytes);
    expect(parseContentTypes(firstBytes)).toEqual(first);
    expect(new TextDecoder().decode(firstBytes)).toContain(
      `<Default ContentType="${RELS_CONTENT_TYPE}" Extension="rels"/>`,
    );
  });

  it("registers immutably and rejects conflicting registrations", () => {
    const empty = createContentTypeRegistry();
    const withDefault = registerDefaultContentType(empty, "XML", "application/xml");
    const withOverride = registerOverrideContentType(
      withDefault,
      "/xl/workbook.xml",
      WORKBOOK_CONTENT_TYPE,
    );

    expect(empty.defaults.size).toBe(0);
    expect(withDefault.defaults.get("xml")).toBe("application/xml");
    expect(withOverride.overrides.get("xl/workbook.xml")).toBe(WORKBOOK_CONTENT_TYPE);
    expect(registerDefaultContentType(withDefault, "xml", "application/xml"))
      .toBe(withDefault);
    expect(() => registerDefaultContentType(withDefault, "xml", "text/xml"))
      .toThrowError(expect.objectContaining({ code: "duplicate-content-type" }));
  });

  it.each([
    [
      "wrong namespace",
      `<Types xmlns="urn:wrong"/>`,
      "invalid-content-types",
    ],
    [
      "missing root",
      `<?xml version="1.0"?><!-- no registry -->`,
      "invalid-content-types",
    ],
    [
      "unknown elements",
      `<Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}"><Future/></Types>`,
      "invalid-content-types",
    ],
    [
      "duplicate extensions",
      `<Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}">`
        + `<Default Extension="xml" ContentType="application/xml"/>`
        + `<Default Extension="XML" ContentType="text/xml"/>`
        + `</Types>`,
      "duplicate-content-type",
    ],
    [
      "duplicate override names by case",
      `<Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}">`
        + `<Override PartName="/xl/workbook.xml" ContentType="application/xml"/>`
        + `<Override PartName="/xl/Workbook.xml" ContentType="text/xml"/>`
        + `</Types>`,
      "duplicate-content-type",
    ],
    [
      "relative override names",
      `<Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}">`
        + `<Override PartName="xl/workbook.xml" ContentType="application/xml"/>`
        + `</Types>`,
      "invalid-content-types",
    ],
    [
      "unsafe override names",
      `<Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}">`
        + `<Override PartName="/../workbook.xml" ContentType="application/xml"/>`
        + `</Types>`,
      "invalid-part-name",
    ],
    [
      "invalid media types",
      `<Types xmlns="${CONTENT_TYPES_NAMESPACE_URI}">`
        + `<Default Extension="xml" ContentType="not-a-media-type"/>`
        + `</Types>`,
      "invalid-content-types",
    ],
  ])("rejects %s", (_label, xml, code) => {
    expect(() => parseContentTypes(xml)).toThrowError(expect.objectContaining({ code }));
  });
});
