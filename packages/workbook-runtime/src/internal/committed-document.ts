import type {WorkbookDocument} from "../workbook-document";
import type {Immutable} from "./owned-data";

const committedDocuments = new WeakSet<object>();

/** Only complete exports of published runtime snapshots receive this proof.
 * Ownership capture, caller freezing and serialized copies establish no proof. */
export function markCommittedWorkbookDocument(document: Immutable<WorkbookDocument>) {
  committedDocuments.add(document);
  return document;
}

export function isCommittedWorkbookDocument(document: unknown): document is Immutable<WorkbookDocument> {
  return typeof document === "object" && document !== null && committedDocuments.has(document);
}
