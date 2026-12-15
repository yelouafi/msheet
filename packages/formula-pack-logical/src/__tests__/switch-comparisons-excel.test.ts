import {it} from "vitest";
import {comparisonEqualityCases} from "@msheet/formula/test-utils";
import {runAuditCase} from "./harness";
for (const context of [{locale: "en-US", decimalSeparator: "."}, {locale: "fr-FR", decimalSeparator: ","}]) {
  it.each(comparisonEqualityCases)(`${context.locale} SWITCH shared equality %j / %j`, (left, right, _equal, expected) => {
    runAuditCase({formula: '=SWITCH(A1,B1,"hit","miss")', grid: [[left, right]], context, expected});
    runAuditCase({formula: '=SWITCH(A1:A2,B1:B2,"hit","miss")', grid: [[left, right], [left, right]], context,
      expected: {kind: "matrix", values: [[expected], [expected]]}});
  });
}
it.each(['N("2.5")', 'N("2,5")'])("keeps N text ignored: %s", formula => runAuditCase({formula, expected: 0}));
