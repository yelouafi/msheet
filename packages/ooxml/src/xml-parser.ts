import {
  OoxmlXmlError,
  XML_NAMESPACE_URI,
  XMLNS_NAMESPACE_URI,
  resolveOoxmlXmlLimits,
  type OoxmlXmlErrorCode,
  type OoxmlXmlLimits,
  type ResolvedOoxmlXmlLimits,
  type XmlAttribute,
  type XmlDeclarationToken,
  type XmlEndElementToken,
  type XmlNamespaceDeclaration,
  type XmlResolvedName,
  type XmlStartElementToken,
  type XmlToken,
  type XmlTokenizeOptions,
} from "./xml-types";
import { createUtf8Encoder, decodeText } from "./text-encoding";

type DetectedEncoding = "UTF-8" | "UTF-16LE" | "UTF-16BE";
type DeclaredEncoding = DetectedEncoding | "UTF-16";

interface DecodedXml {
  source: string;
  encoding: DetectedEncoding | null;
}

interface ParsedQName {
  qualifiedName: string;
  prefix: string | null;
  localName: string;
}

interface RawAttribute {
  name: ParsedQName;
  value: string;
  offset: number;
}

interface ElementFrame {
  qualifiedName: string;
  name: XmlResolvedName;
  namespaces: ReadonlyMap<string, string>;
}

const WHITESPACE = /[\t\n ]/;

function isWhitespace(character: string | undefined): boolean {
  return character !== undefined && WHITESPACE.test(character);
}

export function isValidXmlCodePoint(codePoint: number): boolean {
  return codePoint === 0x09
    || codePoint === 0x0a
    || codePoint === 0x0d
    || (codePoint >= 0x20 && codePoint <= 0xd7ff)
    || (codePoint >= 0xe000 && codePoint <= 0xfffd)
    || (codePoint >= 0x10000 && codePoint <= 0x10ffff);
}

function isNameStartCodePoint(codePoint: number): boolean {
  return codePoint === 0x3a
    || codePoint === 0x5f
    || (codePoint >= 0x41 && codePoint <= 0x5a)
    || (codePoint >= 0x61 && codePoint <= 0x7a)
    || (codePoint >= 0xc0 && codePoint <= 0xd6)
    || (codePoint >= 0xd8 && codePoint <= 0xf6)
    || (codePoint >= 0xf8 && codePoint <= 0x2ff)
    || (codePoint >= 0x370 && codePoint <= 0x37d)
    || (codePoint >= 0x37f && codePoint <= 0x1fff)
    || (codePoint >= 0x200c && codePoint <= 0x200d)
    || (codePoint >= 0x2070 && codePoint <= 0x218f)
    || (codePoint >= 0x2c00 && codePoint <= 0x2fef)
    || (codePoint >= 0x3001 && codePoint <= 0xd7ff)
    || (codePoint >= 0xf900 && codePoint <= 0xfdcf)
    || (codePoint >= 0xfdf0 && codePoint <= 0xfffd)
    || (codePoint >= 0x10000 && codePoint <= 0xeffff);
}

function isNameCodePoint(codePoint: number): boolean {
  return isNameStartCodePoint(codePoint)
    || codePoint === 0x2d
    || codePoint === 0x2e
    || (codePoint >= 0x30 && codePoint <= 0x39)
    || codePoint === 0xb7
    || (codePoint >= 0x300 && codePoint <= 0x36f)
    || (codePoint >= 0x203f && codePoint <= 0x2040);
}

export function isValidXmlNcName(value: string | undefined): value is string {
  if (!value || value.includes(":")) return false;
  let offset = 0;
  const first = value.codePointAt(offset);
  if (first === undefined || first === 0x3a || !isNameStartCodePoint(first)) return false;
  offset += first > 0xffff ? 2 : 1;
  while (offset < value.length) {
    const codePoint = value.codePointAt(offset);
    if (codePoint === undefined || codePoint === 0x3a || !isNameCodePoint(codePoint)) {
      return false;
    }
    offset += codePoint > 0xffff ? 2 : 1;
  }
  return true;
}

function byteLengthOfString(value: string): number {
  if (value.length === 0) return 0;
  return createUtf8Encoder().encode(value).byteLength;
}

function decodeXml(
  input: string | ArrayBuffer | Uint8Array,
  limits: ResolvedOoxmlXmlLimits,
): DecodedXml {
  if (typeof input === "string") {
    if (input.length > limits.maxXmlBytes || byteLengthOfString(input) > limits.maxXmlBytes) {
      throw new OoxmlXmlError("xml-too-large", "The XML part exceeds the byte limit.");
    }
    return {
      source: input.startsWith("\ufeff") ? input.slice(1) : input,
      encoding: null,
    };
  }

  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (bytes.byteLength > limits.maxXmlBytes) {
    throw new OoxmlXmlError("xml-too-large", "The XML part exceeds the byte limit.");
  }

  let encoding: DetectedEncoding = "UTF-8";
  let offset = 0;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    offset = 3;
  } else if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    encoding = "UTF-16LE";
    offset = 2;
  } else if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    encoding = "UTF-16BE";
    offset = 2;
  } else if (
    bytes[0] === 0x3c && bytes[1] === 0x00
    && bytes[2] !== 0x00 && bytes[3] === 0x00
  ) {
    encoding = "UTF-16LE";
  } else if (
    bytes[0] === 0x00 && bytes[1] === 0x3c
    && bytes[2] === 0x00 && bytes[3] !== 0x00
  ) {
    encoding = "UTF-16BE";
  }

  try {
    const label = encoding === "UTF-8"
      ? "utf-8"
      : encoding === "UTF-16LE" ? "utf-16le" : "utf-16be";
    return {
      source: decodeText(bytes.subarray(offset), label, { fatal: true }),
      encoding,
    };
  } catch (cause) {
    throw new OoxmlXmlError(
      "invalid-encoding",
      "The XML part contains invalid encoded text.",
      undefined,
      undefined,
      undefined,
      { cause },
    );
  }
}

function normalizeDeclaredEncoding(value: string): DeclaredEncoding | null {
  switch (value.toUpperCase()) {
    case "UTF-8": return "UTF-8";
    case "UTF-16": return "UTF-16";
    case "UTF-16LE": return "UTF-16LE";
    case "UTF-16BE": return "UTF-16BE";
    default: return null;
  }
}

class XmlTokenizer {
  private readonly source: string;
  private readonly limits: ResolvedOoxmlXmlLimits;
  private readonly detectedEncoding: DetectedEncoding | null;
  private readonly stack: ElementFrame[] = [];
  private position = 0;
  private tokenCount = 0;
  private rootSeen = false;

  constructor(decoded: DecodedXml, limits: ResolvedOoxmlXmlLimits, private readonly options: XmlTokenizeOptions) {
    this.source = decoded.source.replace(/\r\n?/g, "\n");
    this.detectedEncoding = decoded.encoding;
    this.limits = limits;
    if (!options.replaceForbiddenCharacters) this.validateCharacters(this.source, 0);
  }

  *tokens(): Generator<XmlToken> {
    if (this.isXmlDeclaration()) {
      yield this.countToken(this.parseDeclaration());
    }

    while (this.position < this.source.length) {
      if (this.source[this.position] !== "<") {
        const text = this.parseText();
        if (text !== null) yield this.countToken({ type: "text", value: text });
        continue;
      }
      if (this.source.startsWith("<!--", this.position)) {
        yield this.countToken({ type: "comment", value: this.parseComment() });
        continue;
      }
      if (this.source.startsWith("<![CDATA[", this.position)) {
        yield this.countToken({ type: "cdata", value: this.parseCdata() });
        continue;
      }
      if (this.source.startsWith("<!DOCTYPE", this.position)) {
        this.fail("forbidden-markup", "DTD declarations are not allowed in OOXML parts.");
      }
      if (this.source.startsWith("<!", this.position)) {
        this.fail("forbidden-markup", "XML markup declarations are not allowed.");
      }
      if (this.source.startsWith("</", this.position)) {
        yield this.countToken(this.parseEndElement());
        continue;
      }
      if (this.source.startsWith("<?", this.position)) {
        yield this.countToken(this.parseProcessingInstruction());
        continue;
      }

      const { start, end } = this.parseStartElement();
      yield this.countToken(start);
      if (end) yield this.countToken(end);
    }

    if (this.stack.length > 0) {
      this.fail(
        "invalid-xml",
        `The element ${JSON.stringify(this.stack[this.stack.length - 1]?.qualifiedName)} is not closed.`,
      );
    }
    if (!this.rootSeen) {
      this.fail("invalid-xml", "The XML document does not contain a root element.");
    }
  }

  private validateCharacters(value: string, start: number, replace = false): string {
    let output = "";
    let cursor = 0;
    for (let offset = 0; offset < value.length;) {
      const codePoint = value.codePointAt(offset)!;
      if (!isValidXmlCodePoint(codePoint)) {
        if (!replace || !this.options.replaceForbiddenCharacters) {
          this.fail("invalid-xml", "The XML part contains a forbidden character.", start + offset);
        }
        output += value.slice(cursor, offset) + "\uFFFD";
        cursor = offset + 1;
        this.options.onForbiddenCharacterReplacement?.();
      }
      offset += codePoint > 0xffff ? 2 : 1;
    }
    return cursor === 0 ? value : output + value.slice(cursor);
  }

  private countToken<T extends XmlToken>(token: T): T {
    this.tokenCount += 1;
    if (this.tokenCount > this.limits.maxTokens) {
      this.fail("too-many-tokens", "The XML part exceeds the token-count limit.");
    }
    return token;
  }

  private isXmlDeclaration(): boolean {
    return this.source.startsWith("<?xml", 0) && isWhitespace(this.source[5]);
  }

  private parseDeclaration(): XmlDeclarationToken {
    const start = this.position;
    this.position = 5;
    if (!this.skipWhitespace()) {
      this.fail("invalid-xml", "The XML declaration is malformed.", start);
    }

    const attributes: Array<{ name: string; value: string }> = [];
    while (!this.source.startsWith("?>", this.position)) {
      const name = this.readName();
      if (name.includes(":")) {
        this.fail("invalid-xml", "XML declaration names cannot contain a prefix.");
      }
      this.skipWhitespace();
      this.expect("=");
      this.skipWhitespace();
      const value = this.readQuotedValue(false).value;
      attributes.push({ name, value });
      if (!this.skipWhitespace() && !this.source.startsWith("?>", this.position)) {
        this.fail("invalid-xml", "XML declaration attributes must be separated by whitespace.");
      }
    }
    this.position += 2;

    if (attributes[0]?.name !== "version" || attributes[0].value !== "1.0") {
      this.fail("invalid-xml", "Only XML version 1.0 is supported.", start);
    }

    let index = 1;
    let encoding: DeclaredEncoding | undefined;
    let standalone: boolean | undefined;
    if (attributes[index]?.name === "encoding") {
      encoding = normalizeDeclaredEncoding(attributes[index].value) ?? undefined;
      if (!encoding) {
        this.fail("invalid-encoding", "Only UTF-8 and UTF-16 XML encodings are supported.", start);
      }
      index += 1;
    }
    if (attributes[index]?.name === "standalone") {
      if (attributes[index].value !== "yes" && attributes[index].value !== "no") {
        this.fail("invalid-xml", "The XML standalone value must be yes or no.", start);
      }
      standalone = attributes[index].value === "yes";
      index += 1;
    }
    if (index !== attributes.length) {
      this.fail("invalid-xml", "The XML declaration contains unsupported or misordered fields.", start);
    }
    this.assertEncodingMatches(encoding, start);

    return {
      type: "declaration",
      version: "1.0",
      ...(encoding ? { encoding } : {}),
      ...(standalone === undefined ? {} : { standalone }),
    };
  }

  private assertEncodingMatches(
    declared: DeclaredEncoding | undefined,
    offset: number,
  ): void {
    if (!declared || !this.detectedEncoding) return;
    const matches = this.detectedEncoding === "UTF-8"
      ? declared === "UTF-8"
      : declared === "UTF-16" || declared === this.detectedEncoding;
    if (!matches) {
      this.fail(
        "invalid-encoding",
        `The declared XML encoding ${declared} does not match ${this.detectedEncoding}.`,
        offset,
      );
    }
  }

  private parseText(): string | null {
    const start = this.position;
    const nextMarkup = this.source.indexOf("<", start);
    this.position = nextMarkup === -1 ? this.source.length : nextMarkup;
    const raw = this.source.slice(start, this.position);
    if (raw.indexOf("]]>") !== -1) {
      this.fail("invalid-xml", "The sequence ]]> is only valid at the end of CDATA.", start);
    }
    if (this.stack.length === 0) {
      this.validateCharacters(raw, start);
      if (raw.trim().length > 0) {
        this.fail("invalid-xml", "Text is not allowed outside the root element.", start);
      }
      return null;
    }
    return this.decodeReferences(raw, start, false);
  }

  private parseComment(): string {
    const start = this.position;
    const end = this.source.indexOf("-->", start + 4);
    if (end === -1) this.fail("invalid-xml", "The XML comment is not closed.", start);
    const value = this.validateCharacters(this.source.slice(start + 4, end), start + 4);
    if (value.includes("--") || value.endsWith("-")) {
      this.fail("invalid-xml", "XML comments cannot contain -- or end with a hyphen.", start);
    }
    this.position = end + 3;
    return value;
  }

  private parseCdata(): string {
    const start = this.position;
    if (this.stack.length === 0) {
      this.fail("invalid-xml", "CDATA is not allowed outside the root element.", start);
    }
    const end = this.source.indexOf("]]>", start + 9);
    if (end === -1) this.fail("invalid-xml", "The CDATA section is not closed.", start);
    const value = this.validateCharacters(this.source.slice(start + 9, end), start + 9, true);
    this.position = end + 3;
    return value;
  }

  private parseProcessingInstruction(): XmlToken {
    const start = this.position;
    this.position += 2;
    const target = this.readName();
    if (target.toLowerCase() === "xml") {
      this.fail("invalid-xml", "The xml processing-instruction target is reserved.", start);
    }
    const end = this.source.indexOf("?>", this.position);
    if (end === -1) {
      this.fail("invalid-xml", "The processing instruction is not closed.", start);
    }
    if (this.position < end && !isWhitespace(this.source[this.position])) {
      this.fail("invalid-xml", "Processing-instruction data must follow whitespace.", start);
    }
    this.skipWhitespace();
    const data = this.validateCharacters(this.source.slice(this.position, end), this.position);
    this.position = end + 2;
    return { type: "processing-instruction", target, data };
  }

  private parseStartElement(): {
    start: XmlStartElementToken;
    end?: XmlEndElementToken;
  } {
    const startOffset = this.position;
    this.position += 1;
    const qualifiedName = this.readName();
    const parsedName = this.parseQName(qualifiedName, startOffset);
    const rawAttributes: RawAttribute[] = [];
    let empty = false;

    while (true) {
      const separated = this.skipWhitespace();
      if (this.source.startsWith("/>", this.position)) {
        empty = true;
        this.position += 2;
        break;
      }
      if (this.source[this.position] === ">") {
        this.position += 1;
        break;
      }
      if (!separated) {
        this.fail("invalid-xml", "Element attributes must be separated by whitespace.");
      }
      if (rawAttributes.length >= this.limits.maxAttributesPerElement) {
        this.fail("too-many-attributes", "An XML element exceeds the attribute-count limit.");
      }
      const attributeOffset = this.position;
      const attributeName = this.parseQName(this.readName(), attributeOffset);
      this.skipWhitespace();
      this.expect("=");
      this.skipWhitespace();
      const rawValue = this.readQuotedValue(true);
      rawAttributes.push({
        name: attributeName,
        value: this.decodeReferences(rawValue.value, rawValue.offset, true),
        offset: attributeOffset,
      });
    }

    const depth = this.stack.length + 1;
    if (depth > this.limits.maxDepth) {
      this.fail("xml-too-deep", "The XML part exceeds the nesting-depth limit.", startOffset);
    }
    if (this.stack.length === 0) {
      if (this.rootSeen) {
        this.fail("invalid-xml", "An XML document can contain only one root element.", startOffset);
      }
      this.rootSeen = true;
    }

    const parentNamespaces: ReadonlyMap<string, string> = this.stack[this.stack.length - 1]?.namespaces
      ?? new Map<string, string>([["xml", XML_NAMESPACE_URI]]);
    const namespaces = new Map(parentNamespaces);
    const namespaceDeclarations = this.applyNamespaceDeclarations(rawAttributes, namespaces);
    const name = this.resolveName(parsedName, namespaces, false, startOffset);
    const attributes = this.resolveAttributes(rawAttributes, namespaces);
    const frame: ElementFrame = { qualifiedName, name, namespaces };
    const start: XmlStartElementToken = {
      type: "start-element",
      name,
      attributes,
      namespaceDeclarations,
      empty,
    };

    if (empty) {
      return {
        start,
        end: { type: "end-element", name, fromEmptyElement: true },
      };
    }
    this.stack.push(frame);
    return { start };
  }

  private applyNamespaceDeclarations(
    attributes: readonly RawAttribute[],
    namespaces: Map<string, string>,
  ): XmlNamespaceDeclaration[] {
    const declarations: XmlNamespaceDeclaration[] = [];
    const declaredPrefixes = new Set<string>();
    for (const attribute of attributes) {
      const isDefault = attribute.name.qualifiedName === "xmlns";
      const isPrefixed = attribute.name.prefix === "xmlns";
      if (!isDefault && !isPrefixed) continue;

      const prefix = isDefault ? "" : attribute.name.localName;
      if (declaredPrefixes.has(prefix)) {
        this.fail("duplicate-attribute", "A namespace prefix is declared more than once.", attribute.offset);
      }
      declaredPrefixes.add(prefix);
      this.assertNamespaceBinding(prefix, attribute.value, attribute.offset);
      namespaces.set(prefix, attribute.value);
      declarations.push({
        prefix: prefix === "" ? null : prefix,
        namespaceUri: attribute.value,
      });
    }
    return declarations;
  }

  private assertNamespaceBinding(prefix: string, uri: string, offset: number): void {
    if (prefix === "xmlns" || uri === XMLNS_NAMESPACE_URI) {
      this.fail("invalid-xml", "The xmlns namespace is reserved.", offset);
    }
    if (prefix !== "" && uri === "") {
      this.fail("invalid-xml", "A prefixed namespace cannot be undeclared.", offset);
    }
    if ((prefix === "xml") !== (uri === XML_NAMESPACE_URI)) {
      this.fail("invalid-xml", "The xml prefix has a fixed namespace URI.", offset);
    }
  }

  private resolveAttributes(
    rawAttributes: readonly RawAttribute[],
    namespaces: ReadonlyMap<string, string>,
  ): XmlAttribute[] {
    const attributes: XmlAttribute[] = [];
    const expandedNames = new Set<string>();
    for (const attribute of rawAttributes) {
      if (
        attribute.name.qualifiedName === "xmlns"
        || attribute.name.prefix === "xmlns"
      ) {
        continue;
      }
      const name = this.resolveName(attribute.name, namespaces, true, attribute.offset);
      const expandedName = `${name.namespaceUri ?? ""}\0${name.localName}`;
      if (expandedNames.has(expandedName)) {
        this.fail(
          "duplicate-attribute",
          `The attribute ${JSON.stringify(name.qualifiedName)} is duplicated by expanded name.`,
          attribute.offset,
        );
      }
      expandedNames.add(expandedName);
      attributes.push({ name, value: attribute.value });
    }
    return attributes;
  }

  private resolveName(
    name: ParsedQName,
    namespaces: ReadonlyMap<string, string>,
    attribute: boolean,
    offset: number,
  ): XmlResolvedName {
    let namespaceUri: string | null = null;
    if (name.prefix !== null) {
      const resolved = namespaces.get(name.prefix);
      if (!resolved) {
        this.fail(
          "undeclared-prefix",
          `The XML prefix ${JSON.stringify(name.prefix)} is not declared.`,
          offset,
        );
      }
      namespaceUri = resolved;
    } else if (!attribute) {
      namespaceUri = namespaces.get("") || null;
    }
    return { ...name, namespaceUri };
  }

  private parseEndElement(): XmlEndElementToken {
    const start = this.position;
    this.position += 2;
    const qualifiedName = this.readName();
    this.parseQName(qualifiedName, start);
    this.skipWhitespace();
    this.expect(">");
    const frame = this.stack.pop();
    if (!frame || frame.qualifiedName !== qualifiedName) {
      this.fail(
        "invalid-xml",
        `The closing element ${JSON.stringify(qualifiedName)} does not match ${JSON.stringify(frame?.qualifiedName)}.`,
        start,
      );
    }
    return { type: "end-element", name: frame.name, fromEmptyElement: false };
  }

  private parseQName(qualifiedName: string, offset: number): ParsedQName {
    const pieces = qualifiedName.split(":");
    if (
      pieces.length > 2
      || pieces.some((piece) => !isValidXmlNcName(piece))
    ) {
      this.fail("invalid-xml", `The XML QName ${JSON.stringify(qualifiedName)} is invalid.`, offset);
    }
    return {
      qualifiedName,
      prefix: pieces.length === 2 ? pieces[0] : null,
      localName: pieces.length === 2 ? pieces[1] : pieces[0],
    } as ParsedQName;
  }

  private readName(): string {
    const start = this.position;
    const first = this.source.codePointAt(this.position);
    if (first === undefined || !isNameStartCodePoint(first)) {
      this.fail("invalid-xml", "An XML name was expected.");
    }
    this.position += first > 0xffff ? 2 : 1;
    while (this.position < this.source.length) {
      const codePoint = this.source.codePointAt(this.position);
      if (codePoint === undefined || !isNameCodePoint(codePoint)) break;
      this.position += codePoint > 0xffff ? 2 : 1;
    }
    return this.source.slice(start, this.position);
  }

  private readQuotedValue(attribute: boolean): { value: string; offset: number } {
    const quote = this.source[this.position];
    if (quote !== "\"" && quote !== "'") {
      this.fail("invalid-xml", "A quoted XML value was expected.");
    }
    this.position += 1;
    const start = this.position;
    const end = this.source.indexOf(quote, start);
    if (end === -1) this.fail("invalid-xml", "A quoted XML value is not closed.", start);
    const value = attribute
      ? this.source.slice(start, end)
      : this.validateCharacters(this.source.slice(start, end), start);
    if (value.includes("<") || (!attribute && value.includes("&"))) {
      this.fail("invalid-xml", "The quoted XML value contains forbidden markup.", start);
    }
    this.position = end + 1;
    return { value, offset: start };
  }

  private decodeReferences(raw: string, offset: number, attribute: boolean): string {
    let output = "";
    let cursor = 0;
    while (cursor < raw.length) {
      const ampersand = raw.indexOf("&", cursor);
      const literalEnd = ampersand === -1 ? raw.length : ampersand;
      const literal = this.validateCharacters(raw.slice(cursor, literalEnd), offset + cursor, true);
      output += attribute ? literal.replace(/[\t\n]/g, " ") : literal;
      if (ampersand === -1) break;

      const semicolon = raw.indexOf(";", ampersand + 1);
      if (semicolon === -1) {
        this.fail("invalid-xml", "An XML entity reference is not closed.", offset + ampersand);
      }
      const reference = raw.slice(ampersand + 1, semicolon);
      let replacement: string | undefined;
      switch (reference) {
        case "amp": replacement = "&"; break;
        case "lt": replacement = "<"; break;
        case "gt": replacement = ">"; break;
        case "quot": replacement = "\""; break;
        case "apos": replacement = "'"; break;
        default: {
          const hexadecimal = reference.startsWith("#x");
          const decimal = reference.startsWith("#") && !hexadecimal;
          const digits = reference.slice(hexadecimal ? 2 : decimal ? 1 : 0);
          const validDigits = hexadecimal ? /^[0-9A-Fa-f]+$/ : /^[0-9]+$/;
          if ((hexadecimal || decimal) && validDigits.test(digits)) {
            const codePoint = Number.parseInt(digits, hexadecimal ? 16 : 10);
            if (isValidXmlCodePoint(codePoint)) {
              replacement = String.fromCodePoint(codePoint);
            } else if (this.options.replaceForbiddenCharacters) {
              replacement = "\uFFFD";
              this.options.onForbiddenCharacterReplacement?.();
            }
          } else if (!hexadecimal && !decimal) {
            this.fail(
              "unsupported-entity",
              `The XML entity &${reference}; is not predefined. DTD entities are disabled.`,
              offset + ampersand,
            );
          }
        }
      }
      if (replacement === undefined) {
        this.fail("invalid-xml", `The XML character reference &${reference}; is invalid.`, offset + ampersand);
      }
      output += replacement;
      cursor = semicolon + 1;
    }
    return output;
  }

  private skipWhitespace(): boolean {
    const start = this.position;
    while (isWhitespace(this.source[this.position])) this.position += 1;
    return this.position > start;
  }

  private expect(value: string): void {
    if (!this.source.startsWith(value, this.position)) {
      this.fail("invalid-xml", `Expected ${JSON.stringify(value)}.`);
    }
    this.position += value.length;
  }

  private fail(
    code: OoxmlXmlErrorCode,
    message: string,
    offset = this.position,
  ): never {
    const before = this.source.slice(0, offset);
    const line = before.split("\n").length;
    const lineStart = before.lastIndexOf("\n");
    const column = offset - lineStart;
    throw new OoxmlXmlError(code, message, offset, line, column);
  }
}

export function tokenizeXml(
  input: string | ArrayBuffer | Uint8Array,
  limits?: OoxmlXmlLimits,
  options: XmlTokenizeOptions = {},
): Iterable<XmlToken> {
  const resolvedLimits = resolveOoxmlXmlLimits(limits);
  const decoded = decodeXml(input, resolvedLimits);
  return new XmlTokenizer(decoded, resolvedLimits, options).tokens();
}
