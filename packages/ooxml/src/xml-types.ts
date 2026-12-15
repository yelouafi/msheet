export const XML_NAMESPACE_URI = "http://www.w3.org/XML/1998/namespace";
export const XMLNS_NAMESPACE_URI = "http://www.w3.org/2000/xmlns/";

export const DEFAULT_OOXML_XML_LIMITS = Object.freeze({
  maxXmlBytes: 16 * 1024 * 1024,
  maxDepth: 256,
  maxAttributesPerElement: 1_024,
  maxTokens: 1_000_000,
});

export interface OoxmlXmlLimits {
  maxXmlBytes?: number;
  maxDepth?: number;
  maxAttributesPerElement?: number;
  maxTokens?: number;
}

export interface XmlTokenizeOptions {
  readonly replaceForbiddenCharacters?: boolean;
  /** Called once for each replaced raw code point or numeric character reference. */
  readonly onForbiddenCharacterReplacement?: () => void;
}

export interface ResolvedOoxmlXmlLimits {
  maxXmlBytes: number;
  maxDepth: number;
  maxAttributesPerElement: number;
  maxTokens: number;
}

export type OoxmlXmlErrorCode =
  | "invalid-encoding"
  | "invalid-xml"
  | "forbidden-markup"
  | "unsupported-entity"
  | "xml-too-large"
  | "xml-too-deep"
  | "too-many-attributes"
  | "too-many-tokens"
  | "undeclared-prefix"
  | "duplicate-attribute";

export class OoxmlXmlError extends Error {
  public readonly cause: unknown;

  constructor(
    public readonly code: OoxmlXmlErrorCode,
    message: string,
    public readonly offset?: number,
    public readonly line?: number,
    public readonly column?: number,
    options?: { cause?: unknown },
  ) {
    super(message);
    this.name = "OoxmlXmlError";
    this.cause = options?.cause;
  }
}

export interface XmlResolvedName {
  readonly qualifiedName: string;
  readonly prefix: string | null;
  readonly localName: string;
  readonly namespaceUri: string | null;
}

export interface XmlNamespaceDeclaration {
  readonly prefix: string | null;
  readonly namespaceUri: string;
}

export interface XmlAttribute {
  readonly name: XmlResolvedName;
  readonly value: string;
}

export interface XmlDeclarationToken {
  readonly type: "declaration";
  readonly version: "1.0";
  readonly encoding?: "UTF-8" | "UTF-16" | "UTF-16LE" | "UTF-16BE";
  readonly standalone?: boolean;
}

export interface XmlStartElementToken {
  readonly type: "start-element";
  readonly name: XmlResolvedName;
  readonly attributes: readonly XmlAttribute[];
  readonly namespaceDeclarations: readonly XmlNamespaceDeclaration[];
  readonly empty: boolean;
}

export interface XmlEndElementToken {
  readonly type: "end-element";
  readonly name: XmlResolvedName;
  readonly fromEmptyElement: boolean;
}

export interface XmlTextToken {
  readonly type: "text";
  readonly value: string;
}

export interface XmlCdataToken {
  readonly type: "cdata";
  readonly value: string;
}

export interface XmlCommentToken {
  readonly type: "comment";
  readonly value: string;
}

export interface XmlProcessingInstructionToken {
  readonly type: "processing-instruction";
  readonly target: string;
  readonly data: string;
}

export type XmlToken =
  | XmlDeclarationToken
  | XmlStartElementToken
  | XmlEndElementToken
  | XmlTextToken
  | XmlCdataToken
  | XmlCommentToken
  | XmlProcessingInstructionToken;

export interface XmlNameInput {
  readonly localName: string;
  readonly prefix?: string | null;
  readonly namespaceUri?: string | null;
}

export interface XmlWriteAttribute {
  readonly name: XmlNameInput;
  readonly value: string;
}

export interface XmlWriteNamespace {
  readonly prefix?: string | null;
  readonly namespaceUri: string;
}

export interface XmlElementNode {
  readonly type: "element";
  readonly name: XmlNameInput;
  readonly attributes?: readonly XmlWriteAttribute[];
  readonly namespaces?: readonly XmlWriteNamespace[];
  readonly children?: readonly XmlWriteNode[];
}

export interface XmlTextNode {
  readonly type: "text";
  readonly value: string;
}

export interface XmlCommentNode {
  readonly type: "comment";
  readonly value: string;
}

export interface XmlProcessingInstructionNode {
  readonly type: "processing-instruction";
  readonly target: string;
  readonly data?: string;
}

export type XmlWriteNode =
  | XmlElementNode
  | XmlTextNode
  | XmlCommentNode
  | XmlProcessingInstructionNode;

export interface XmlWriteOptions {
  readonly declaration?: boolean;
  readonly standalone?: boolean;
  readonly limits?: OoxmlXmlLimits;
}

export function resolveOoxmlXmlLimits(
  limits: OoxmlXmlLimits = {},
): ResolvedOoxmlXmlLimits {
  const resolved = {
    ...DEFAULT_OOXML_XML_LIMITS,
    ...limits,
  };

  for (const [name, value] of Object.entries(resolved)) {
    if (!Number.isSafeInteger(value) || value <= 0) {
      throw new RangeError(`${name} must be a positive safe integer.`);
    }
  }

  return resolved;
}
