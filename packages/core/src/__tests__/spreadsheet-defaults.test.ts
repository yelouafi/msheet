import { describe, expect, it } from "vitest";
import {
  DEFAULT_COLS,
  DEFAULT_COL_WIDTH,
  DEFAULT_ROWS,
  DEFAULT_ROW_HEIGHT,
  MIN_ROW_HEIGHT,
} from "../spreadsheet-defaults";

describe("spreadsheet defaults", () => {
  it("keeps document grid defaults stable", () => {
    expect(DEFAULT_ROWS).toBe(100);
    expect(DEFAULT_COLS).toBe(26);
    expect(DEFAULT_COL_WIDTH).toBe(100);
    expect(DEFAULT_ROW_HEIGHT).toBe(24);
    expect(MIN_ROW_HEIGHT).toBe(4);
  });
});
