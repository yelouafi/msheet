import { describe, it } from "vitest";
import { ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 11 engineering bitwise and step", () => {
  describe("BITAND", () => {
    runCases([
      // Valid integer inputs
      ["12 AND 10 = 8 (0b1100 & 0b1010)", { formula: "=BITAND(12, 10)", expected: 8 }],
      ["255 AND 170 = 170 (0xFF & 0xAA)", { formula: "=BITAND(255, 170)", expected: 170 }],
      ["0 AND 0 = 0", { formula: "=BITAND(0, 0)", expected: 0 }],
      ["all ones: 2^48-1 AND 2^48-1 = 2^48-1", { formula: "=BITAND(281474976710655, 281474976710655)", expected: 281474976710655 }],
      // Negative inputs -> #NUM!
      ["negative first arg returns #NUM!", { formula: "=BITAND(-1, 5)", expected: err(ErrorType.NUM) }],
      ["negative second arg returns #NUM!", { formula: "=BITAND(5, -1)", expected: err(ErrorType.NUM) }],
      // Non-integer inputs -> #NUM!
      ["fractional first arg returns #NUM!", { formula: "=BITAND(1.5, 2)", expected: err(ErrorType.NUM) }],
      ["fractional second arg returns #NUM!", { formula: "=BITAND(2, 1.5)", expected: err(ErrorType.NUM) }],
      // Out of range (> 2^48-1) -> #NUM!
      ["first arg > 2^48-1 returns #NUM!", { formula: "=BITAND(281474976710656, 1)", expected: err(ErrorType.NUM) }],
      ["second arg > 2^48-1 returns #NUM!", { formula: "=BITAND(1, 281474976710656)", expected: err(ErrorType.NUM) }],
      // Non-numeric text -> #VALUE!
      ["text first arg returns #VALUE!", { formula: '=BITAND("abc", 5)', expected: err(ErrorType.VALUE) }],
      ["text second arg returns #VALUE!", { formula: '=BITAND(5, "abc")', expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("BITOR", () => {
    runCases([
      // Valid integer inputs
      ["12 OR 10 = 14 (0b1100 | 0b1010)", { formula: "=BITOR(12, 10)", expected: 14 }],
      ["255 OR 170 = 255 (0xFF | 0xAA)", { formula: "=BITOR(255, 170)", expected: 255 }],
      ["0 OR 0 = 0", { formula: "=BITOR(0, 0)", expected: 0 }],
      ["0 OR 5 = 5", { formula: "=BITOR(0, 5)", expected: 5 }],
      // Negative inputs -> #NUM!
      ["negative first arg returns #NUM!", { formula: "=BITOR(-1, 5)", expected: err(ErrorType.NUM) }],
      ["negative second arg returns #NUM!", { formula: "=BITOR(5, -1)", expected: err(ErrorType.NUM) }],
      // Non-integer inputs -> #NUM!
      ["fractional first arg returns #NUM!", { formula: "=BITOR(1.5, 2)", expected: err(ErrorType.NUM) }],
      ["fractional second arg returns #NUM!", { formula: "=BITOR(2, 1.5)", expected: err(ErrorType.NUM) }],
      // Out of range (> 2^48-1) -> #NUM!
      ["first arg > 2^48-1 returns #NUM!", { formula: "=BITOR(281474976710656, 1)", expected: err(ErrorType.NUM) }],
      // Non-numeric text -> #VALUE!
      ["text arg returns #VALUE!", { formula: '=BITOR("abc", 5)', expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("BITXOR", () => {
    runCases([
      // Valid integer inputs
      ["12 XOR 10 = 6 (0b1100 ^ 0b1010)", { formula: "=BITXOR(12, 10)", expected: 6 }],
      ["255 XOR 170 = 85 (0xFF ^ 0xAA)", { formula: "=BITXOR(255, 170)", expected: 85 }],
      ["5 XOR 5 = 0 (same value XOR'd is 0)", { formula: "=BITXOR(5, 5)", expected: 0 }],
      ["0 XOR 7 = 7", { formula: "=BITXOR(0, 7)", expected: 7 }],
      // Negative inputs -> #NUM!
      ["negative first arg returns #NUM!", { formula: "=BITXOR(-1, 5)", expected: err(ErrorType.NUM) }],
      ["negative second arg returns #NUM!", { formula: "=BITXOR(5, -1)", expected: err(ErrorType.NUM) }],
      // Non-integer inputs -> #NUM!
      ["fractional first arg returns #NUM!", { formula: "=BITXOR(1.5, 2)", expected: err(ErrorType.NUM) }],
      ["fractional second arg returns #NUM!", { formula: "=BITXOR(2, 1.5)", expected: err(ErrorType.NUM) }],
      // Out of range (> 2^48-1) -> #NUM!
      ["first arg > 2^48-1 returns #NUM!", { formula: "=BITXOR(281474976710656, 1)", expected: err(ErrorType.NUM) }],
      // Non-numeric text -> #VALUE!
      ["text arg returns #VALUE!", { formula: '=BITXOR("abc", 5)', expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("BITLSHIFT", () => {
    runCases([
      // Positive shift (left)
      ["4 left-shifted by 2 = 16", { formula: "=BITLSHIFT(4, 2)", expected: 16 }],
      ["1 left-shifted by 10 = 1024", { formula: "=BITLSHIFT(1, 10)", expected: 1024 }],
      ["5 left-shifted by 0 = 5 (no shift)", { formula: "=BITLSHIFT(5, 0)", expected: 5 }],
      // Negative shift (direction reversal: becomes right shift)
      ["4 left-shifted by -2 = 1 (reverses to right shift)", { formula: "=BITLSHIFT(4, -2)", expected: 1 }],
      ["16 left-shifted by -2 = 4", { formula: "=BITLSHIFT(16, -2)", expected: 4 }],
      // |shift_amount| = 53 is the valid boundary; > 53 is #NUM!
      ["shift amount 53 is valid but overflows for left shift", { formula: "=BITLSHIFT(1, 53)", expected: err(ErrorType.NUM) }],
      ["shift amount -53 right-shifts to 0", { formula: "=BITLSHIFT(1, -53)", expected: 0 }],
      ["shift amount 54 returns #NUM!", { formula: "=BITLSHIFT(1, 54)", expected: err(ErrorType.NUM) }],
      // Result exceeds 2^48-1 -> #NUM!
      ["overflow returns #NUM!", { formula: "=BITLSHIFT(281474976710655, 1)", expected: err(ErrorType.NUM) }],
      // Non-numeric text -> #VALUE!
      ["text number arg returns #VALUE!", { formula: '=BITLSHIFT("abc", 2)', expected: err(ErrorType.VALUE) }],
      ["text shift arg returns #VALUE!", { formula: '=BITLSHIFT(4, "abc")', expected: err(ErrorType.VALUE) }],
      // Negative number -> #NUM!
      ["negative number arg returns #NUM!", { formula: "=BITLSHIFT(-1, 2)", expected: err(ErrorType.NUM) }],
    ]);
  });

  describe("BITRSHIFT", () => {
    runCases([
      // Positive shift (right)
      ["16 right-shifted by 2 = 4", { formula: "=BITRSHIFT(16, 2)", expected: 4 }],
      ["1024 right-shifted by 10 = 1", { formula: "=BITRSHIFT(1024, 10)", expected: 1 }],
      ["5 right-shifted by 0 = 5 (no shift)", { formula: "=BITRSHIFT(5, 0)", expected: 5 }],
      // Integer truncation of result
      ["5 right-shifted by 1 = 2 (integer truncation)", { formula: "=BITRSHIFT(5, 1)", expected: 2 }],
      // Negative shift (direction reversal: becomes left shift)
      ["4 right-shifted by -2 = 16 (reverses to left shift)", { formula: "=BITRSHIFT(4, -2)", expected: 16 }],
      ["1 right-shifted by -10 = 1024", { formula: "=BITRSHIFT(1, -10)", expected: 1024 }],
      // |shift_amount| = 53 is the valid boundary; > 53 is #NUM!
      ["shift amount 53 returns 0 for right shift", { formula: "=BITRSHIFT(1024, 53)", expected: 0 }],
      ["shift amount -53 is valid but overflows when reversed to left shift", { formula: "=BITRSHIFT(1, -53)", expected: err(ErrorType.NUM) }],
      ["shift amount 54 returns #NUM!", { formula: "=BITRSHIFT(1024, 54)", expected: err(ErrorType.NUM) }],
      // Result exceeds 2^48-1 via negative shift -> #NUM!
      ["overflow via negative shift returns #NUM!", { formula: "=BITRSHIFT(281474976710655, -1)", expected: err(ErrorType.NUM) }],
      // Non-numeric text -> #VALUE!
      ["text number arg returns #VALUE!", { formula: '=BITRSHIFT("abc", 2)', expected: err(ErrorType.VALUE) }],
      ["text shift arg returns #VALUE!", { formula: '=BITRSHIFT(16, "abc")', expected: err(ErrorType.VALUE) }],
      // Negative number -> #NUM!
      ["negative number arg returns #NUM!", { formula: "=BITRSHIFT(-1, 2)", expected: err(ErrorType.NUM) }],
    ]);
  });

  describe("DELTA", () => {
    runCases([
      // Equal values
      ["5 equals 5 returns 1", { formula: "=DELTA(5, 5)", expected: 1 }],
      ["0 equals 0 returns 1", { formula: "=DELTA(0, 0)", expected: 1 }],
      ["-3 equals -3 returns 1", { formula: "=DELTA(-3, -3)", expected: 1 }],
      // Not equal values
      ["5 does not equal 4 returns 0", { formula: "=DELTA(5, 4)", expected: 0 }],
      ["1 does not equal 0 returns 0", { formula: "=DELTA(1, 0)", expected: 0 }],
      // Default second arg (0)
      ["0 with default second arg (0) returns 1", { formula: "=DELTA(0)", expected: 1 }],
      ["5 with default second arg (0) returns 0", { formula: "=DELTA(5)", expected: 0 }],
      // Returns numeric (not boolean)
      ["result is numeric 1, not boolean", { formula: "=DELTA(3, 3)+0", expected: 1 }],
      ["result is numeric 0, not boolean", { formula: "=DELTA(3, 4)+0", expected: 0 }],
      // Non-numeric text -> #VALUE!
      ["text first arg returns #VALUE!", { formula: '=DELTA("abc", 5)', expected: err(ErrorType.VALUE) }],
      ["text second arg returns #VALUE!", { formula: '=DELTA(5, "abc")', expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("GESTEP", () => {
    runCases([
      // Above step
      ["5 >= 4 returns 1", { formula: "=GESTEP(5, 4)", expected: 1 }],
      ["10 >= -1 returns 1", { formula: "=GESTEP(10, -1)", expected: 1 }],
      // Equal to step
      ["5 >= 5 returns 1 (equal is >=)", { formula: "=GESTEP(5, 5)", expected: 1 }],
      ["0 >= 0 returns 1", { formula: "=GESTEP(0, 0)", expected: 1 }],
      // Below step
      ["4 < 5 returns 0", { formula: "=GESTEP(4, 5)", expected: 0 }],
      ["-1 < 0 returns 0", { formula: "=GESTEP(-1, 0)", expected: 0 }],
      // Default step (0)
      ["5 with default step (0) returns 1", { formula: "=GESTEP(5)", expected: 1 }],
      ["0 with default step (0) returns 1 (equal)", { formula: "=GESTEP(0)", expected: 1 }],
      ["-1 with default step (0) returns 0", { formula: "=GESTEP(-1)", expected: 0 }],
      // Returns numeric (not boolean)
      ["result is numeric 1, not boolean", { formula: "=GESTEP(5, 4)+0", expected: 1 }],
      ["result is numeric 0, not boolean", { formula: "=GESTEP(4, 5)+0", expected: 0 }],
      // Non-numeric text -> #VALUE!
      ["text number arg returns #VALUE!", { formula: '=GESTEP("abc", 5)', expected: err(ErrorType.VALUE) }],
      ["text step arg returns #VALUE!", { formula: '=GESTEP(5, "abc")', expected: err(ErrorType.VALUE) }],
    ]);
  });
});
