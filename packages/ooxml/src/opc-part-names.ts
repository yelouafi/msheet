import { assertSafePartName } from "./zip-directory";
import {
  CONTENT_TYPES_PART_NAME,
  OoxmlPackageError,
  PACKAGE_RELATIONSHIPS_PART_NAME,
} from "./opc-types";

export function assertOpcPartName(partName: string): void {
  try {
    assertSafePartName(partName);
  } catch (cause) {
    throw new OoxmlPackageError(
      "invalid-part-name",
      `The OPC part name is invalid: ${JSON.stringify(partName)}.`,
      partName,
      undefined,
      { cause },
    );
  }
  if (partName.includes("?") || partName.includes("#")) {
    throw new OoxmlPackageError(
      "invalid-part-name",
      `OPC part names cannot contain a query or fragment: ${JSON.stringify(partName)}.`,
      partName,
    );
  }
}

export function isRelationshipPartName(partName: string): boolean {
  if (partName === PACKAGE_RELATIONSHIPS_PART_NAME) return true;
  const rootMarker = "_rels/";
  const nestedMarker = "/_rels/";
  const markerIndex = partName.lastIndexOf(nestedMarker);
  const relationshipFileName = markerIndex >= 0
    ? partName.slice(markerIndex + nestedMarker.length)
    : partName.startsWith(rootMarker) ? partName.slice(rootMarker.length) : "";
  return relationshipFileName.length > ".rels".length
    && !relationshipFileName.includes("/")
    && relationshipFileName.endsWith(".rels");
}

export function relationshipPartNameForSource(
  sourcePartName: string | null,
): string {
  if (sourcePartName === null) return PACKAGE_RELATIONSHIPS_PART_NAME;
  assertOpcPartName(sourcePartName);
  if (
    sourcePartName === CONTENT_TYPES_PART_NAME
    || isRelationshipPartName(sourcePartName)
  ) {
    throw new OoxmlPackageError(
      "invalid-relationship",
      `The part cannot own relationships: ${JSON.stringify(sourcePartName)}.`,
      sourcePartName,
    );
  }
  const slash = sourcePartName.lastIndexOf("/");
  const directory = slash < 0 ? "" : sourcePartName.slice(0, slash + 1);
  const fileName = sourcePartName.slice(slash + 1);
  return `${directory}_rels/${fileName}.rels`;
}

export function sourcePartNameForRelationshipPart(
  relationshipPartName: string,
): string | null {
  assertOpcPartName(relationshipPartName);
  if (relationshipPartName === PACKAGE_RELATIONSHIPS_PART_NAME) return null;
  if (!isRelationshipPartName(relationshipPartName)) {
    throw new OoxmlPackageError(
      "invalid-relationship",
      `The part is not a relationships part: ${JSON.stringify(relationshipPartName)}.`,
      relationshipPartName,
    );
  }
  const rootMarker = "_rels/";
  const nestedMarker = "/_rels/";
  const markerIndex = relationshipPartName.lastIndexOf(nestedMarker);
  const directory = markerIndex >= 0
    ? relationshipPartName.slice(0, markerIndex + 1)
    : "";
  const relationshipFileName = markerIndex >= 0
    ? relationshipPartName.slice(markerIndex + nestedMarker.length)
    : relationshipPartName.slice(rootMarker.length);
  const sourcePartName = `${directory}${relationshipFileName.slice(0, -".rels".length)}`;
  assertOpcPartName(sourcePartName);
  return sourcePartName;
}

export function getPartExtension(partName: string): string | null {
  assertOpcPartName(partName);
  const fileName = partName.slice(partName.lastIndexOf("/") + 1);
  const dot = fileName.lastIndexOf(".");
  return dot < 0 || dot === fileName.length - 1
    ? null
    : fileName.slice(dot + 1).toLowerCase();
}
