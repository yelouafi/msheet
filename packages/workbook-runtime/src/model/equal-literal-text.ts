import type {Immutable} from "../internal/owned-data";
import type {CellContent} from "./workbook";

/** Table labels compare literal values; apostrophes are editor syntax and runs are presentation. */
export function equalLiteralText(left: Immutable<CellContent>, right: Immutable<CellContent>): boolean {
  return left.kind === "literal" && right.kind === "literal" && left.source?.kind === "text" && right.source?.kind === "text"
    && typeof left.value === "string" && typeof right.value === "string" && left.value === right.value;
}

/** Formula spelling, literal text value, then editor input: one table-label rule. */
export function readHeaderLabel(content: Immutable<CellContent> | undefined): string | undefined {
  return content?.kind === "formula" ? content.formula
    : content?.source?.kind === "text" && typeof content.value === "string" ? content.value : content?.input;
}
