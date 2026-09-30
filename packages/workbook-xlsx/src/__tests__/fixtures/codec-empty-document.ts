import type {XlsxBridgeDocument} from "../../index";
import original from "./codec-empty-document.json";

/** Original empty format-neutral fixture captured before retiring engine setup.
 * Every caller owns its mutable copy, including malformed format test cases. */
export function createEmptyCodecDocument(): XlsxBridgeDocument {
  return structuredClone(original) as XlsxBridgeDocument;
}
