import {describe, expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, normalizeWorksheetProtection} from "../protection";

describe("worksheet protection", () => {
  it("normalizes permissions, verifiers, editable ranges, and grid limits", () => {
    expect(normalizeWorksheetProtection({
      permissions: {
        ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
        formatCells: true,
        sort: true,
      },
      verifier: { kind: "legacy", hash: "beef" },
      editableRanges: [{
        name: " Inputs ",
        ranges: [{ start: { row: 4, col: 3 }, end: { row: 1, col: 0 } }],
        access: { kind: "open" },
      }, {
        name: "Manager",
        ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
        access: {
          kind: "password",
          verifier: {
            kind: "modern",
            algorithm: "SHA-512",
            hashValue: "AQIDBA==",
            saltValue: "BQYHCA==",
            spinCount: 100_000,
          },
        },
      }],
    }, { rows: 6, cols: 5 })).toEqual({
      permissions: {
        ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
        formatCells: true,
        sort: true,
      },
      verifier: { kind: "legacy", hash: "BEEF" },
      editableRanges: [{
        name: "Inputs",
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 4, col: 3 } }],
        access: { kind: "open" },
      }, {
        name: "Manager",
        ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
        access: {
          kind: "password",
          verifier: {
            kind: "modern",
            algorithm: "SHA-512",
            hashValue: "AQIDBA==",
            saltValue: "BQYHCA==",
            spinCount: 100_000,
          },
        },
      }],
    });
  });

});
