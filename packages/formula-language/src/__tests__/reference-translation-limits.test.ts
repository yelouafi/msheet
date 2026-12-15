import {expect, it} from "vitest";
import {translateFormulaReferences} from "../reference-transform";

it("invalidates references translated beyond each Excel axis", () => {
  expect(translateFormulaReferences("=A1048575", 1, 0)).toBe("=A1048576");
  expect(translateFormulaReferences("=A1048575", 2, 0)).toBe("=#REF!");
  expect(translateFormulaReferences("=Sheet!A1:A1048576", 1, 0)).toBe("=#REF!");
  expect(translateFormulaReferences("=XFC1", 0, 1)).toBe("=XFD1");
  expect(translateFormulaReferences("=XFD1", 0, 1)).toBe("=#REF!");
  expect(translateFormulaReferences("=$XFD$1048576", 2, 2)).toBe("=$XFD$1048576");
  expect(translateFormulaReferences('=A1+"A1"', -1, 0)).toBe('=#REF!+"A1"');
});

it("never repairs an already-invalid source token during relative translation", () => {
  expect(translateFormulaReferences("=XFE1", 0, -1)).toBe("=#REF!");
  expect(translateFormulaReferences("=A1048577", -1, 0)).toBe("=#REF!");
});
