import type { RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  CellData,
} from "@msheet/core/types";
import type { AutofillPlan } from "./autofill";

export type Direction = "up" | "down" | "left" | "right";

export interface SpreadsheetSelectionReadModel {
  activeCell: CellCoord;
  activeCellData: CellData | undefined;
  activeCellLabel: string;
  bounds: RectBounds;
  hasSingleRange: boolean;
  label: string;
  nameBoxLabel: string;
}

export interface SelectionSessionContext {
  addRange(anchor: CellCoord, extent?: CellCoord): void;
  autofillTo(target: CellCoord): void;
  enterFromGrid(shift?: boolean): void;
  extend(extent: CellCoord): void;
  extendColumnHeaderSelection(col: number, rows: number): boolean;
  extendRowHeaderSelection(row: number, cols: number): boolean;
  getActiveCell(): CellCoord;
  getActiveCellData(): CellData | undefined;
  getActiveCellLabel(): string;
  getAutofillPlan(target: CellCoord): AutofillPlan | null;
  getBounds(): RectBounds;
  getLabel(): string;
  getNameBoxLabel(): string;
  hasSingleRange(): boolean;
  isActiveCell(row: number, col: number): boolean;
  isCellSelected(row: number, col: number): boolean;
  navigate(direction: Direction, shift?: boolean): void;
  prepareBodyContextMenuSelection(coord: CellCoord, selected: boolean): boolean;
  prepareColumnHeaderContextMenuSelection(col: number, rows: number): boolean;
  prepareRowHeaderContextMenuSelection(row: number, cols: number): boolean;
  selectAllHeaders(rows: number, cols: number): boolean;
  selectColumnHeader(col: number, rows: number, shift?: boolean, additive?: boolean): boolean;
  selectRowHeader(row: number, cols: number, shift?: boolean, additive?: boolean): boolean;
  selectTableRange(bounds: RectBounds, additive?: boolean): boolean;
  setActiveCell(coord: CellCoord): void;
  setRange(anchor: CellCoord, extent: CellCoord): void;
  tab(shift?: boolean): void;
}

export interface SpreadsheetSelectionSessionApi {
  addRange(anchor: CellCoord, extent?: CellCoord): void;
  autofillTo(target: CellCoord): void;
  enterFromGrid(shift?: boolean): void;
  extend(extent: CellCoord): void;
  extendColumnHeaderSelection(col: number, rows: number): boolean;
  extendRowHeaderSelection(row: number, cols: number): boolean;
  getActiveCell(): CellCoord;
  getActiveCellData(): CellData | undefined;
  getActiveCellLabel(): string;
  getAutofillPlan(target: CellCoord): AutofillPlan | null;
  getBounds(): RectBounds;
  getLabel(): string;
  getModel(): SpreadsheetSelectionReadModel;
  getNameBoxLabel(): string;
  hasSingleRange(): boolean;
  isActiveCell(row: number, col: number): boolean;
  isCellSelected(row: number, col: number): boolean;
  navigate(direction: Direction, shift?: boolean): void;
  prepareBodyContextMenuSelection(coord: CellCoord, selected: boolean): boolean;
  prepareColumnHeaderContextMenuSelection(col: number, rows: number): boolean;
  prepareRowHeaderContextMenuSelection(row: number, cols: number): boolean;
  selectAllHeaders(rows: number, cols: number): boolean;
  selectColumnHeader(col: number, rows: number, shift?: boolean, additive?: boolean): boolean;
  selectRowHeader(row: number, cols: number, shift?: boolean, additive?: boolean): boolean;
  selectTableRange(bounds: RectBounds, additive?: boolean): boolean;
  setActiveCell(coord: CellCoord): void;
  setRange(anchor: CellCoord, extent: CellCoord): void;
  tab(shift?: boolean): void;
}

export class SelectionSessionFacet implements SpreadsheetSelectionSessionApi {
  constructor(private readonly context: SelectionSessionContext) {}

  addRange(anchor: CellCoord, extent?: CellCoord): void {
    this.context.addRange(anchor, extent);
  }

  autofillTo(target: CellCoord): void {
    this.context.autofillTo(target);
  }

  enterFromGrid(shift?: boolean): void {
    this.context.enterFromGrid(shift);
  }

  extend(extent: CellCoord): void {
    this.context.extend(extent);
  }

  extendColumnHeaderSelection(col: number, rows: number): boolean {
    return this.context.extendColumnHeaderSelection(col, rows);
  }

  extendRowHeaderSelection(row: number, cols: number): boolean {
    return this.context.extendRowHeaderSelection(row, cols);
  }

  getActiveCell(): CellCoord {
    return this.context.getActiveCell();
  }

  getActiveCellData(): CellData | undefined {
    return this.context.getActiveCellData();
  }

  getActiveCellLabel(): string {
    return this.context.getActiveCellLabel();
  }

  getAutofillPlan(target: CellCoord): AutofillPlan | null {
    return this.context.getAutofillPlan(target);
  }

  getBounds(): RectBounds {
    return this.context.getBounds();
  }

  getLabel(): string {
    return this.context.getLabel();
  }

  getNameBoxLabel(): string {
    return this.context.getNameBoxLabel();
  }

  getModel(): SpreadsheetSelectionReadModel {
    return {
      activeCell: this.getActiveCell(),
      activeCellData: this.getActiveCellData(),
      activeCellLabel: this.getActiveCellLabel(),
      bounds: this.getBounds(),
      hasSingleRange: this.hasSingleRange(),
      label: this.getLabel(),
      nameBoxLabel: this.getNameBoxLabel(),
    };
  }

  hasSingleRange(): boolean {
    return this.context.hasSingleRange();
  }

  isActiveCell(row: number, col: number): boolean {
    return this.context.isActiveCell(row, col);
  }

  isCellSelected(row: number, col: number): boolean {
    return this.context.isCellSelected(row, col);
  }

  navigate(direction: Direction, shift?: boolean): void {
    this.context.navigate(direction, shift);
  }

  prepareBodyContextMenuSelection(coord: CellCoord, selected: boolean): boolean {
    return this.context.prepareBodyContextMenuSelection(coord, selected);
  }

  prepareColumnHeaderContextMenuSelection(col: number, rows: number): boolean {
    return this.context.prepareColumnHeaderContextMenuSelection(col, rows);
  }

  prepareRowHeaderContextMenuSelection(row: number, cols: number): boolean {
    return this.context.prepareRowHeaderContextMenuSelection(row, cols);
  }

  selectAllHeaders(rows: number, cols: number): boolean {
    return this.context.selectAllHeaders(rows, cols);
  }

  selectColumnHeader(
    col: number,
    rows: number,
    shift?: boolean,
    additive?: boolean,
  ): boolean {
    return this.context.selectColumnHeader(col, rows, shift, additive);
  }

  selectRowHeader(
    row: number,
    cols: number,
    shift?: boolean,
    additive?: boolean,
  ): boolean {
    return this.context.selectRowHeader(row, cols, shift, additive);
  }

  selectTableRange(bounds: RectBounds, additive?: boolean): boolean {
    return this.context.selectTableRange(bounds, additive);
  }

  setActiveCell(coord: CellCoord): void {
    this.context.setActiveCell(coord);
  }

  setRange(anchor: CellCoord, extent: CellCoord): void {
    this.context.setRange(anchor, extent);
  }

  tab(shift?: boolean): void {
    this.context.tab(shift);
  }
}
