import type {CalculationRangeRead} from "../model/calculation-dependencies";
import {ownData, type Immutable} from "./owned-data";

/** One inline observation; only multi-read formulas allocate numeric backing.
 * Sheet strings remain local to this collector and are copied into sealed
 * segment dictionaries. They are never calculation-scoped sheet ordinals. */
export class NumericDependencyRanges {
  #sheet = "";
  #top = 0;
  #left = 0;
  #bottom = 0;
  #right = 0;
  #length = 0;
  #data?: Float64Array;
  #sheets?: string[];
  #index?: Set<string>;
  get length(): number {return this.#length;}

  add(sheet: string, top: number, left: number, bottom: number, right: number): void {
    sheet = sheet.toUpperCase();
    if (!this.#length) {
      this.#sheet = sheet; this.#top = top; this.#left = left; this.#bottom = bottom; this.#right = right;
      this.#length = 1; return;
    }
    if (this.#index) {
      const key = JSON.stringify([sheet, top, left, bottom, right]);
      if (this.#index.has(key)) return;
      this.#index.add(key);
    } else {
      for (let i = 0; i < this.#length; i++) if (this.matches(i, sheet, top, left, bottom, right)) return;
      // Small traces avoid a hash table entirely. Large traces retain bounded
      // lookup cost without manufacturing range records to use as map values.
      if (this.#length === 8) {
        this.#index = new Set();
        this.forEach((s, t, l, b, r) => this.#index!.add(JSON.stringify([s, t, l, b, r])));
        this.#index.add(JSON.stringify([sheet, top, left, bottom, right]));
      }
    }
    if (!this.#data) {this.#data = new Float64Array(16); this.#sheets = [this.#sheet];}
    const start = (this.#length - 1) * 5;
    if (start + 5 > this.#data.length) {
      const next = new Float64Array(this.#data.length * 2); next.set(this.#data); this.#data = next;
    }
    let selector = this.#sheets!.indexOf(sheet);
    if (selector < 0) {selector = this.#sheets!.length; this.#sheets!.push(sheet);}
    this.#data[start] = selector; this.#data[start + 1] = top; this.#data[start + 2] = left;
    this.#data[start + 3] = bottom; this.#data[start + 4] = right; this.#length++;
  }

  matches(index: number, sheet: string, top: number, left: number, bottom: number, right: number): boolean {
    if (index >= this.#length) return false;
    if (!index) return this.#sheet === sheet && this.#top === top && this.#left === left && this.#bottom === bottom && this.#right === right;
    const start = (index - 1) * 5, data = this.#data!;
    return this.#sheets![data[start]] === sheet && data[start + 1] === top && data[start + 2] === left
      && data[start + 3] === bottom && data[start + 4] === right;
  }

  forEach(visit: (sheet: string, top: number, left: number, bottom: number, right: number, index: number) => void): void {
    if (!this.#length) return;
    visit(this.#sheet, this.#top, this.#left, this.#bottom, this.#right, 0);
    for (let index = 1; index < this.#length; index++) {
      const start = (index - 1) * 5, data = this.#data!;
      visit(this.#sheets![data[start]], data[start + 1], data[start + 2], data[start + 3], data[start + 4], index);
    }
  }

  /** Logical compatibility boundary; ordinary calculation seals numeric reads. */
  finish(previous?: readonly Immutable<CalculationRangeRead>[]): readonly Immutable<CalculationRangeRead>[] {
    if (previous?.length === this.#length && previous.every((r, i) => this.matches(i, r.sheet, r.top, r.left, r.bottom, r.right))) return previous;
    const result: Immutable<CalculationRangeRead>[] = [];
    this.forEach((sheet, top, left, bottom, right, index) => {
      const old = previous?.[index];
      result.push(old && this.matches(index, old.sheet, old.top, old.left, old.bottom, old.right)
        ? old : ownData({sheet, top, left, bottom, right}));
    });
    return ownData(result);
  }
}
