import type { CellData as CoreCellData, CellHyperlink as CoreCellHyperlink } from "@msheet/core/types";
import type { AreaReference } from "./area-reference";

/** Hyperlink targets are data. Multiple areas describe exact navigation membership;
 * browser navigation and selection remain consumer responsibilities. */
export type CellHyperlink = Exclude<CoreCellHyperlink, {kind: "range"}>
  | (Extract<CoreCellHyperlink, {kind: "range"}> & {readonly areas?: never})
  | (AreaReference & {kind: "range"; readonly range?: never; tooltip?: string; display?: string});
export interface CellData extends Omit<CoreCellData, "hyperlink"> {
  hyperlink?: CellHyperlink;
  /** Derived by calculation; distinct from a manually authored annotation. */
  formulaHyperlinkTarget?: string;
}
