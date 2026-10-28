import { describe, expect, it } from "vitest";
import {
  OoxmlXmlError,
  XML_NAMESPACE_URI,
  tokenizeXml,
  type XmlStartElementToken,
} from "../index";

function encodeUtf16Le(value: string, bom = true): Uint8Array {
  const output = new Uint8Array(value.length * 2 + (bom ? 2 : 0));
  let offset = 0;
  if (bom) {
    output[0] = 0xff;
    output[1] = 0xfe;
    offset = 2;
  }
  for (let index = 0; index < value.length; index += 1) {
    const codeUnit = value.charCodeAt(index);
    output[offset] = codeUnit & 0xff;
    output[offset + 1] = codeUnit >>> 8;
    offset += 2;
  }
  return output;
}

function startElements(xml: string | Uint8Array): XmlStartElementToken[] {
  return [...tokenizeXml(xml)].filter(
    (token): token is XmlStartElementToken => token.type === "start-element",
  );
}

describe("OOXML XML tokenizer", () => {
  it("resolves default, prefixed, attribute, and built-in XML namespaces", () => {
    const elements = startElements(`<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="urn:sheet" xmlns:r="urn:relationships" xml:space="preserve">
        <r:link id="plain" r:id="rId1"/>
      </worksheet>`);

    expect(elements).toHaveLength(2);
    expect(elements[0]).toMatchObject({
      name: {
        qualifiedName: "worksheet",
        prefix: null,
        localName: "worksheet",
        namespaceUri: "urn:sheet",
      },
      namespaceDeclarations: [
        { prefix: null, namespaceUri: "urn:sheet" },
        { prefix: "r", namespaceUri: "urn:relationships" },
      ],
    });
    expect(elements[0]?.attributes[0]).toMatchObject({
      name: { prefix: "xml", namespaceUri: XML_NAMESPACE_URI },
      value: "preserve",
    });
    expect(elements[1]).toMatchObject({
      empty: true,
      name: { prefix: "r", localName: "link", namespaceUri: "urn:relationships" },
      attributes: [
        { name: { qualifiedName: "id", namespaceUri: null }, value: "plain" },
        { name: { qualifiedName: "r:id", namespaceUri: "urn:relationships" }, value: "rId1" },
      ],
    });
  });

  it("pulls declarations, text, CDATA, comments, and processing instructions", () => {
    const tokens = [...tokenizeXml(
      `<?xml version="1.0" standalone="yes"?><?before ready?>`
      + `<root value="line&#xA;\t&amp;">one&amp;two<![CDATA[<raw>]]>`
      + `<!--safe--><?inside go?></root>`,
    )];

    expect(tokens.map((token) => token.type)).toEqual([
      "declaration",
      "processing-instruction",
      "start-element",
      "text",
      "cdata",
      "comment",
      "processing-instruction",
      "end-element",
    ]);
    expect(tokens[0]).toMatchObject({ standalone: true });
    expect(tokens[1]).toMatchObject({ target: "before", data: "ready" });
    expect(tokens[2]).toMatchObject({ attributes: [{ value: "line\n &" }] });
    expect(tokens[3]).toMatchObject({ value: "one&two" });
    expect(tokens[4]).toMatchObject({ value: "<raw>" });
  });

  it("decodes fatal UTF-8 and UTF-16 input and verifies declarations", () => {
    const utf16 = encodeUtf16Le(
      `<?xml version="1.0" encoding="UTF-16"?><root value="✓"/>`,
    );
    expect([...tokenizeXml(utf16)][0]).toMatchObject({
      type: "declaration",
      encoding: "UTF-16",
    });

    const sniffedUtf16 = encodeUtf16Le("<root/>", false);
    expect(startElements(sniffedUtf16)[0]?.name.localName).toBe("root");

    expect(() => tokenizeXml(Uint8Array.from([0xc3, 0x28]))).toThrowError(
      expect.objectContaining({ code: "invalid-encoding" }),
    );
    expect(() => [...tokenizeXml(
      new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-16"?><root/>`),
    )]).toThrowError(expect.objectContaining({ code: "invalid-encoding" }));
    expect(() => [...tokenizeXml(
      `<?xml version="1.0" encoding="ISO-8859-1"?><root/>`,
    )]).toThrowError(expect.objectContaining({ code: "invalid-encoding" }));
  });

  it("rejects DTDs and never expands custom or external entities", () => {
    expect(() => [...tokenizeXml(
      `<!DOCTYPE root [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><root>&xxe;</root>`,
    )]).toThrowError(expect.objectContaining({ code: "forbidden-markup" }));

    expect(() => [...tokenizeXml("<root>&custom;</root>")]).toThrowError(
      expect.objectContaining({ code: "unsupported-entity" }),
    );
  });

  it.each([
    ["mismatched tags", "<root><child></root>", "invalid-xml"],
    ["multiple roots", "<first/><second/>", "invalid-xml"],
    ["undeclared prefixes", "<p:root/>", "undeclared-prefix"],
    [
      "duplicate expanded attributes",
      `<root xmlns:a="urn:x" xmlns:b="urn:x" a:id="1" b:id="2"/>`,
      "duplicate-attribute",
    ],
    ["invalid character references", "<root>&#x0;</root>", "invalid-xml"],
    ["invalid comments", "<root><!--a--b--></root>", "invalid-xml"],
    ["text outside the root", "outside<root/>", "invalid-xml"],
  ])("rejects %s", (_label, xml, code) => {
    expect(() => [...tokenizeXml(xml)]).toThrowError(
      expect.objectContaining({ code }),
    );
  });

  it("reports stable error locations", () => {
    try {
      [...tokenizeXml("<root>\n  <p:item/>\n</root>")];
      throw new Error("Expected XML parsing to fail.");
    } catch (error) {
      expect(error).toBeInstanceOf(OoxmlXmlError);
      expect(error).toMatchObject({
        code: "undeclared-prefix",
        line: 2,
        column: 3,
      });
    }
  });

  it("enforces byte, depth, attribute, and token limits", () => {
    expect(() => tokenizeXml("<root/>", { maxXmlBytes: 6 })).toThrowError(
      expect.objectContaining({ code: "xml-too-large" }),
    );
    expect(() => [...tokenizeXml("<root><child/></root>", { maxDepth: 1 })])
      .toThrowError(expect.objectContaining({ code: "xml-too-deep" }));
    expect(() => [...tokenizeXml("<root a=\"1\" b=\"2\"/>", {
      maxAttributesPerElement: 1,
    })]).toThrowError(expect.objectContaining({ code: "too-many-attributes" }));
    expect(() => [...tokenizeXml("<root/>", { maxTokens: 1 })]).toThrowError(
      expect.objectContaining({ code: "too-many-tokens" }),
    );
  });
});


it("replaces forbidden value characters and numeric references only when enabled and reports their count", () => {
  let replacements = 0;
  const tokens = [...tokenizeXml('<root value="a\u0002&#2;">b\u0002&#x2;<![CDATA[c\u0002]]></root>', undefined, {
    replaceForbiddenCharacters: true,
    onForbiddenCharacterReplacement: () => {replacements += 1;},
  })];
  expect(tokens).toHaveLength(4);
  expect(tokens[0]).toMatchObject({attributes: [{value: "a\uFFFD\uFFFD"}]});
  expect(tokens[1]).toEqual({type: "text", value: "b\uFFFD\uFFFD"});
  expect(tokens[2]).toEqual({type: "cdata", value: "c\uFFFD"});
  expect(replacements).toBe(5);
});

it.each(['<\u0002root/>', '<root a\u0002="x"/>', '<root><!--a\u0002--></root>', '<root><?p a\u0002?></root>', '<root/>\u0002'])("keeps forbidden markup fatal with tolerance enabled: %s", xml => {
  expect(() => [...tokenizeXml(xml, undefined, {replaceForbiddenCharacters: true})]).toThrowError(expect.objectContaining({code: "invalid-xml"}));
});

it("rejects raw forbidden text by default", () => {
  expect(() => [...tokenizeXml('<root>a\u0002</root>')]).toThrowError("The XML part contains a forbidden character.");
});
