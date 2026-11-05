import {it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";

// Excel 16.114.1 loc20, A20 blank. IFNA follows the owner's IFERROR ruling;
// the probe did not separately exercise IFNA with its required _xlfn. prefix.
for (const fallback of ["IFERROR(1/0,A20)", "IFNA(NA(),A20)"]) {
  it.each([
    [fallback, null],
    [`${fallback}+1`, 1],
    [`ISTEXT(${fallback})`, false],
    [`ISBLANK(${fallback})`, true],
    [`${fallback}=0`, true],
    [`${fallback}=""`, true],
    [`${fallback}&"x"`, "x"],
  ] as const)("loc20 blank fallback in formula %s", (formula, expected) =>
    runAuditCase({formula, expected}));
}

it("loc20 explicit empty text remains a VALUE error in arithmetic", () => {
  runAuditCase({formula: 'IFERROR(1/0,"")+1', expected: err(ErrorType.VALUE)});
});
