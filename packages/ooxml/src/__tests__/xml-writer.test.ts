import { describe, expect, it } from "vitest";
import {
  OoxmlXmlError,
  escapeXmlAttribute,
  escapeXmlText,
  serializeXml,
  tokenizeXml,
  writeXml,
  type XmlElementNode,
  type XmlStartElementToken,
} from "../index";

const workbookNode: XmlElementNode = {
  type: "element",
  name: { prefix: "x", localName: "workbook", namespaceUri: "urn:sheet" },
  namespaces: [
    { prefix: "z", namespaceUri: "urn:extension" },
    { prefix: "r", namespaceUri: "urn:relationships" },
  ],
  attributes: [
    { name: { localName: "name" }, value: "A&B\n\"quoted\"" },
    {
      name: { prefix: "r", localName: "id", namespaceUri: "urn:relationships" },
      value: "rId1",
    },
    { name: { localName: "active" }, value: "1" },
  ],
  children: [
    { type: "text", value: "SUM(A1:A2) < 3 & done>" },
    {
      type: "element",
      name: { prefix: "z", localName: "future", namespaceUri: "urn:extension" },
    },
  ],
};

describe("OOXML XML writer", () => {
  it("writes deterministic namespaces, attributes, and escaped content", () => {
    const xml = serializeXml(workbookNode);

    expect(xml).toBe(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<x:workbook xmlns:r="urn:relationships" xmlns:x="urn:sheet" xmlns:z="urn:extension"`
      + ` active="1" name="A&amp;B&#xA;&quot;quoted&quot;" r:id="rId1">`
      + `SUM(A1:A2) &lt; 3 &amp; done&gt;<z:future/></x:workbook>`,
    );
    expect(new TextDecoder().decode(writeXml(workbookNode))).toBe(xml);

    const starts = [...tokenizeXml(xml)].filter(
      (token): token is XmlStartElementToken => token.type === "start-element",
    );
    expect(starts[0]?.attributes).toEqual([
      expect.objectContaining({ name: expect.objectContaining({ localName: "active" }), value: "1" }),
      expect.objectContaining({ name: expect.objectContaining({ localName: "name" }), value: "A&B\n\"quoted\"" }),
      expect.objectContaining({ name: expect.objectContaining({ qualifiedName: "r:id" }), value: "rId1" }),
    ]);
  });

  it("is stable when namespace and attribute input order changes", () => {
    const reordered: XmlElementNode = {
      ...workbookNode,
      namespaces: [...(workbookNode.namespaces ?? [])].reverse(),
      attributes: [...(workbookNode.attributes ?? [])].reverse(),
    };
    expect(writeXml(reordered)).toEqual(writeXml(workbookNode));
  });

  it("applies and undeclares default namespaces without affecting plain attributes", () => {
    const xml = serializeXml({
      type: "element",
      name: { localName: "worksheet", namespaceUri: "urn:sheet" },
      attributes: [{ name: { localName: "id" }, value: "plain" }],
      children: [{
        type: "element",
        name: { localName: "metadata" },
      }],
    }, { declaration: false });

    expect(xml).toBe(
      `<worksheet xmlns="urn:sheet" id="plain"><metadata xmlns=""/></worksheet>`,
    );
    const [root] = [...tokenizeXml(xml)].filter(
      (token): token is XmlStartElementToken => token.type === "start-element",
    );
    expect(root?.attributes[0]?.name.namespaceUri).toBeNull();
  });

  it("provides safe standalone escaping helpers", () => {
    expect(escapeXmlText(`<a>&\"`)).toBe("&lt;a&gt;&amp;\"");
    expect(escapeXmlAttribute(`a\tb\nc\rd&\"`))
      .toBe("a&#x9;b&#xA;c&#xD;d&amp;&quot;");
  });

  it.each([
    [
      "duplicate expanded attributes",
      {
        type: "element",
        name: { localName: "root" },
        attributes: [
          { name: { prefix: "a", localName: "id", namespaceUri: "urn:x" }, value: "1" },
          { name: { prefix: "b", localName: "id", namespaceUri: "urn:x" }, value: "2" },
        ],
      },
      "duplicate-attribute",
    ],
    [
      "unprefixed namespaced attributes",
      {
        type: "element",
        name: { localName: "root" },
        attributes: [{ name: { localName: "id", namespaceUri: "urn:x" }, value: "1" }],
      },
      "undeclared-prefix",
    ],
    [
      "reserved namespace bindings",
      {
        type: "element",
        name: { localName: "root" },
        namespaces: [{ prefix: "xml", namespaceUri: "urn:wrong" }],
      },
      "invalid-xml",
    ],
    [
      "invalid comments",
      {
        type: "element",
        name: { localName: "root" },
        children: [{ type: "comment", value: "not--valid" }],
      },
      "invalid-xml",
    ],
    [
      "invalid processing instructions",
      {
        type: "element",
        name: { localName: "root" },
        children: [{ type: "processing-instruction", target: "xml", data: "no" }],
      },
      "invalid-xml",
    ],
    [
      "forbidden characters",
      {
        type: "element",
        name: { localName: "root" },
        children: [{ type: "text", value: "bad\u0000" }],
      },
      "invalid-xml",
    ],
  ] as const)("rejects %s", (_label, node, code) => {
    expect(() => serializeXml(node as XmlElementNode)).toThrowError(
      expect.objectContaining({ code }),
    );
  });

  it("enforces byte, depth, attribute, and token limits while writing", () => {
    const nested: XmlElementNode = {
      type: "element",
      name: { localName: "root" },
      children: [{ type: "element", name: { localName: "child" } }],
    };
    expect(() => serializeXml(nested, { limits: { maxDepth: 1 } })).toThrowError(
      expect.objectContaining({ code: "xml-too-deep" }),
    );
    expect(() => serializeXml({
      type: "element",
      name: { localName: "root", namespaceUri: "urn:x" },
      attributes: [{ name: { localName: "id" }, value: "1" }],
    }, { limits: { maxAttributesPerElement: 1 } })).toThrowError(
      expect.objectContaining({ code: "too-many-attributes" }),
    );
    expect(() => serializeXml({
      type: "element",
      name: { localName: "root" },
    }, { declaration: false, limits: { maxTokens: 1 } })).toThrowError(
      expect.objectContaining({ code: "too-many-tokens" }),
    );
    expect(() => serializeXml({
      type: "element",
      name: { localName: "root" },
    }, { limits: { maxXmlBytes: 16 } })).toThrowError(
      expect.objectContaining({ code: "xml-too-large" }),
    );
  });

  it("uses typed XML errors", () => {
    expect(() => escapeXmlText("\u0000")).toThrow(OoxmlXmlError);
  });
});
