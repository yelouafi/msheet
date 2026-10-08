import {
  OoxmlXmlError,
  XML_NAMESPACE_URI,
  XMLNS_NAMESPACE_URI,
  resolveOoxmlXmlLimits,
  type ResolvedOoxmlXmlLimits,
  type XmlElementNode,
  type XmlNameInput,
  type XmlWriteAttribute,
  type XmlWriteNamespace,
  type XmlWriteNode,
  type XmlWriteOptions,
} from "./xml-types";
import { isValidXmlCodePoint, isValidXmlNcName } from "./xml-parser";
import { createUtf8Encoder } from "./text-encoding";

interface NormalizedName {
  qualifiedName: string;
  prefix: string | null;
  localName: string;
  namespaceUri: string | null;
}

interface NormalizedAttribute {
  name: NormalizedName;
  value: string;
}

function compareStrings(left: string, right: string): number {
  return left < right ? -1 : left > right ? 1 : 0;
}

function assertValidXmlCharacters(value: string): void {
  for (let offset = 0; offset < value.length;) {
    const codePoint = value.codePointAt(offset);
    if (codePoint === undefined || !isValidXmlCodePoint(codePoint)) {
      throw new OoxmlXmlError(
        "invalid-xml",
        "The XML value contains a forbidden character.",
        offset,
      );
    }
    offset += codePoint > 0xffff ? 2 : 1;
  }
}

export function escapeXmlText(value: string): string {
  assertValidXmlCharacters(value);
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function escapeXmlAttribute(value: string): string {
  assertValidXmlCharacters(value);
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\"/g, "&quot;")
    .replace(/\t/g, "&#x9;")
    .replace(/\n/g, "&#xA;")
    .replace(/\r/g, "&#xD;");
}

class DeterministicXmlWriter {
  private readonly chunks: string[] = [];
  private readonly encoder = createUtf8Encoder();
  private readonly limits: ResolvedOoxmlXmlLimits;
  private outputBytes = 0;
  private tokenCount = 0;

  constructor(options: XmlWriteOptions) {
    this.limits = resolveOoxmlXmlLimits(options.limits);
    if (options.declaration === false && options.standalone !== undefined) {
      throw new OoxmlXmlError(
        "invalid-xml",
        "The standalone flag requires an XML declaration.",
      );
    }
    if (options.declaration !== false) {
      this.countToken();
      this.append(
        `<?xml version="1.0" encoding="UTF-8"${
          options.standalone === undefined
            ? ""
            : ` standalone="${options.standalone ? "yes" : "no"}"`
        }?>`,
      );
    }
  }

  write(root: XmlElementNode): string {
    this.writeNode(
      root,
      new Map<string, string>([["xml", XML_NAMESPACE_URI]]),
      1,
    );
    return this.chunks.join("");
  }

  private writeNode(
    node: XmlWriteNode,
    parentNamespaces: ReadonlyMap<string, string>,
    depth: number,
  ): void {
    switch (node.type) {
      case "element":
        this.writeElement(node, parentNamespaces, depth);
        return;
      case "text":
        this.countToken();
        this.append(escapeXmlText(node.value));
        return;
      case "comment":
        this.countToken();
        assertValidXmlCharacters(node.value);
        if (node.value.includes("--") || node.value.endsWith("-")) {
          throw new OoxmlXmlError(
            "invalid-xml",
            "XML comments cannot contain -- or end with a hyphen.",
          );
        }
        this.append(`<!--${node.value}-->`);
        return;
      case "processing-instruction": {
        this.countToken();
        if (!isValidXmlNcName(node.target) || node.target.toLowerCase() === "xml") {
          throw new OoxmlXmlError(
            "invalid-xml",
            "The processing-instruction target is invalid or reserved.",
          );
        }
        const data = node.data ?? "";
        assertValidXmlCharacters(data);
        if (data.includes("?>")) {
          throw new OoxmlXmlError(
            "invalid-xml",
            "Processing-instruction data cannot contain ?>.",
          );
        }
        this.append(`<?${node.target}${data.length > 0 ? ` ${data}` : ""}?>`);
        return;
      }
    }
  }

  private writeElement(
    element: XmlElementNode,
    parentNamespaces: ReadonlyMap<string, string>,
    depth: number,
  ): void {
    if (depth > this.limits.maxDepth) {
      throw new OoxmlXmlError("xml-too-deep", "The XML output exceeds the nesting-depth limit.");
    }
    this.countToken();
    this.countToken();

    const namespaces = new Map(parentNamespaces);
    const declarations = new Map<string, string>();
    for (const declaration of element.namespaces ?? []) {
      this.addExplicitNamespace(declaration, namespaces, declarations);
    }

    const name = this.normalizeName(element.name, false);
    this.ensureNameBinding(name, namespaces, declarations);
    const attributes = (element.attributes ?? []).map((attribute) => (
      this.normalizeAttribute(attribute, namespaces, declarations)
    ));
    this.assertUniqueAttributes(attributes);

    if (attributes.length + declarations.size > this.limits.maxAttributesPerElement) {
      throw new OoxmlXmlError(
        "too-many-attributes",
        "An XML element exceeds the attribute-count limit.",
      );
    }

    const orderedDeclarations = [...declarations]
      .sort(([left], [right]) => compareStrings(left, right));
    const orderedAttributes = attributes.sort((left, right) => {
      const namespaceOrder = compareStrings(
        left.name.namespaceUri ?? "",
        right.name.namespaceUri ?? "",
      );
      if (namespaceOrder !== 0) return namespaceOrder;
      const localOrder = compareStrings(left.name.localName, right.name.localName);
      if (localOrder !== 0) return localOrder;
      return compareStrings(left.name.qualifiedName, right.name.qualifiedName);
    });

    this.append(`<${name.qualifiedName}`);
    for (const [prefix, namespaceUri] of orderedDeclarations) {
      this.append(
        ` xmlns${prefix === "" ? "" : `:${prefix}`}="${escapeXmlAttribute(namespaceUri)}"`,
      );
    }
    for (const attribute of orderedAttributes) {
      this.append(
        ` ${attribute.name.qualifiedName}="${escapeXmlAttribute(attribute.value)}"`,
      );
    }

    const children = element.children ?? [];
    if (children.length === 0) {
      this.append("/>");
      return;
    }
    this.append(">");
    for (const child of children) {
      this.writeNode(child, namespaces, depth + 1);
    }
    this.append(`</${name.qualifiedName}>`);
  }

  private addExplicitNamespace(
    declaration: XmlWriteNamespace,
    namespaces: Map<string, string>,
    declarations: Map<string, string>,
  ): void {
    const prefix = declaration.prefix ?? "";
    if (prefix !== "" && !isValidXmlNcName(prefix)) {
      throw new OoxmlXmlError("invalid-xml", "The namespace prefix is not a valid NCName.");
    }
    if (declarations.has(prefix)) {
      throw new OoxmlXmlError("duplicate-attribute", "A namespace prefix is declared more than once.");
    }
    this.assertNamespaceBinding(prefix, declaration.namespaceUri);
    declarations.set(prefix, declaration.namespaceUri);
    namespaces.set(prefix, declaration.namespaceUri);
  }

  private ensureNameBinding(
    name: NormalizedName,
    namespaces: Map<string, string>,
    declarations: Map<string, string>,
  ): void {
    const prefix = name.prefix ?? "";
    const namespaceUri = name.namespaceUri ?? "";
    const current = namespaces.get(prefix) ?? "";
    if (current === namespaceUri) return;
    if (declarations.has(prefix)) {
      throw new OoxmlXmlError(
        "invalid-xml",
        `The namespace declaration for ${JSON.stringify(prefix)} conflicts with an expanded name.`,
      );
    }
    this.assertNamespaceBinding(prefix, namespaceUri);
    declarations.set(prefix, namespaceUri);
    namespaces.set(prefix, namespaceUri);
  }

  private assertNamespaceBinding(prefix: string, namespaceUri: string): void {
    assertValidXmlCharacters(namespaceUri);
    if (prefix === "xmlns" || namespaceUri === XMLNS_NAMESPACE_URI) {
      throw new OoxmlXmlError("invalid-xml", "The xmlns namespace is reserved.");
    }
    if (prefix !== "" && namespaceUri === "") {
      throw new OoxmlXmlError("invalid-xml", "A prefixed namespace cannot be empty.");
    }
    if ((prefix === "xml") !== (namespaceUri === XML_NAMESPACE_URI)) {
      throw new OoxmlXmlError("invalid-xml", "The xml prefix has a fixed namespace URI.");
    }
  }

  private normalizeAttribute(
    attribute: XmlWriteAttribute,
    namespaces: Map<string, string>,
    declarations: Map<string, string>,
  ): NormalizedAttribute {
    const name = this.normalizeName(attribute.name, true);
    if (name.prefix !== null) {
      this.ensureNameBinding(name, namespaces, declarations);
    }
    assertValidXmlCharacters(attribute.value);
    return { name, value: attribute.value };
  }

  private normalizeName(input: XmlNameInput, attribute: boolean): NormalizedName {
    const prefix = input.prefix || null;
    const namespaceUri = input.namespaceUri || null;
    if (!isValidXmlNcName(input.localName) || (prefix !== null && !isValidXmlNcName(prefix))) {
      throw new OoxmlXmlError("invalid-xml", "An XML name is not a valid QName.");
    }
    if (prefix === "xmlns" || (attribute && prefix === null && input.localName === "xmlns")) {
      throw new OoxmlXmlError(
        "invalid-xml",
        "Namespace declarations must use the element namespaces field.",
      );
    }
    if (prefix !== null && namespaceUri === null) {
      throw new OoxmlXmlError("undeclared-prefix", "A prefixed XML name requires a namespace URI.");
    }
    if (attribute && prefix === null && namespaceUri !== null) {
      throw new OoxmlXmlError(
        "undeclared-prefix",
        "A namespaced XML attribute requires an explicit prefix.",
      );
    }
    if ((prefix === "xml") !== (namespaceUri === XML_NAMESPACE_URI)) {
      if (prefix === "xml" || namespaceUri === XML_NAMESPACE_URI) {
        throw new OoxmlXmlError("invalid-xml", "The xml prefix has a fixed namespace URI.");
      }
    }
    if (namespaceUri === XMLNS_NAMESPACE_URI) {
      throw new OoxmlXmlError("invalid-xml", "The xmlns namespace is reserved.");
    }
    return {
      qualifiedName: prefix === null ? input.localName : `${prefix}:${input.localName}`,
      prefix,
      localName: input.localName,
      namespaceUri,
    };
  }

  private assertUniqueAttributes(attributes: readonly NormalizedAttribute[]): void {
    const expandedNames = new Set<string>();
    for (const attribute of attributes) {
      const expandedName = `${attribute.name.namespaceUri ?? ""}\0${attribute.name.localName}`;
      if (expandedNames.has(expandedName)) {
        throw new OoxmlXmlError(
          "duplicate-attribute",
          `The attribute ${JSON.stringify(attribute.name.qualifiedName)} is duplicated by expanded name.`,
        );
      }
      expandedNames.add(expandedName);
    }
  }

  private countToken(): void {
    this.tokenCount += 1;
    if (this.tokenCount > this.limits.maxTokens) {
      throw new OoxmlXmlError("too-many-tokens", "The XML output exceeds the token-count limit.");
    }
  }

  private append(value: string): void {
    const nextBytes = this.encoder.encode(value).byteLength;
    if (this.outputBytes + nextBytes > this.limits.maxXmlBytes) {
      throw new OoxmlXmlError("xml-too-large", "The XML output exceeds the byte limit.");
    }
    this.outputBytes += nextBytes;
    this.chunks.push(value);
  }
}

export function serializeXml(
  root: XmlElementNode,
  options: XmlWriteOptions = {},
): string {
  return new DeterministicXmlWriter(options).write(root);
}

export function writeXml(
  root: XmlElementNode,
  options: XmlWriteOptions = {},
): Uint8Array {
  return createUtf8Encoder().encode(serializeXml(root, options));
}
