import type { OoxmlXmlLimits } from "./xml-types";

export const CONTENT_TYPES_PART_NAME = "[Content_Types].xml";
export const PACKAGE_RELATIONSHIPS_PART_NAME = "_rels/.rels";
export const CONTENT_TYPES_NAMESPACE_URI =
  "http://schemas.openxmlformats.org/package/2006/content-types";
export const RELATIONSHIPS_NAMESPACE_URI =
  "http://schemas.openxmlformats.org/package/2006/relationships";
export const RELATIONSHIPS_CONTENT_TYPE =
  "application/vnd.openxmlformats-package.relationships+xml";

export type OoxmlPackageErrorCode =
  | "invalid-part-name"
  | "missing-content-types"
  | "invalid-content-types"
  | "duplicate-content-type"
  | "missing-content-type"
  | "invalid-relationship"
  | "duplicate-relationship-id"
  | "unsafe-relationship-target"
  | "dangling-relationship"
  | "orphan-relationship-part";

export class OoxmlPackageError extends Error {
  public readonly cause: unknown;

  constructor(
    public readonly code: OoxmlPackageErrorCode,
    message: string,
    public readonly partName?: string,
    public readonly relationshipId?: string,
    options?: { cause?: unknown },
  ) {
    super(message);
    this.name = "OoxmlPackageError";
    this.cause = options?.cause;
  }
}

export interface OoxmlContentTypeRegistry {
  readonly defaults: ReadonlyMap<string, string>;
  readonly overrides: ReadonlyMap<string, string>;
}

export interface CreateContentTypeRegistryOptions {
  readonly defaults?: Iterable<readonly [extension: string, contentType: string]>;
  readonly overrides?: Iterable<readonly [partName: string, contentType: string]>;
}

export type OoxmlRelationshipTargetMode = "internal" | "external";

export interface OoxmlResolvedRelationshipTarget {
  readonly partName: string;
  readonly fragment: string | null;
}

export interface OoxmlRelationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode: OoxmlRelationshipTargetMode;
  readonly resolvedTarget: OoxmlResolvedRelationshipTarget | null;
}

export interface OoxmlRelationshipInput {
  readonly id?: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode?: OoxmlRelationshipTargetMode;
}

export interface OoxmlRelationshipSet {
  readonly sourcePartName: string | null;
  readonly relationships: readonly OoxmlRelationship[];
}

export interface OoxmlIgnoredRelationship {
  readonly sourcePartName: string | null;
  readonly missingAttributes: readonly string[];
}

export interface OoxmlPackageGraph {
  readonly ignoredRelationships: readonly OoxmlIgnoredRelationship[];
  readonly contentTypes: OoxmlContentTypeRegistry;
  readonly contentTypeByPart: ReadonlyMap<string, string>;
  readonly relationshipsBySource: ReadonlyMap<string | null, OoxmlRelationshipSet>;
}

export interface OoxmlPackageGraphOptions {
  readonly xmlLimits?: OoxmlXmlLimits;
}
