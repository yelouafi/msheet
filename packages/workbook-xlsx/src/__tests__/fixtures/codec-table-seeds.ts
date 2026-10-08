import type {XlsxBridgeDocument} from "../../index";
import table from "./codec-table-seed.json";
import filters from "./codec-filters-seed.json";

/** Historical format inputs captured before retiring old-engine fixture setup.
 * Keep raw codec mutations in their tests, including intentionally absent cells. */
export function createCodecTableSeed(): XlsxBridgeDocument {
  return structuredClone(table) as XlsxBridgeDocument;
}
export function createCodecFilterSeed(): XlsxBridgeDocument {
  return structuredClone(filters) as XlsxBridgeDocument;
}
