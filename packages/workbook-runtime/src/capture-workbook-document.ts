import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookDocument} from "./workbook-document";

/** Capture data ownership before an asynchronous host handoff. This does not
 * certify semantic validity; loaders and format adapters still validate it.
 * Already-owned runtime snapshots retain identity without another traversal. */
export function captureWorkbookDocument(document: WorkbookDocument | Immutable<WorkbookDocument>): Immutable<WorkbookDocument> {
  return ownData(document);
}
