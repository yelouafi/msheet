import {it} from "vitest";
import {runAuditCase,err,ErrorType} from "./harness";
for(const context of [{locale:"en-US",decimalSeparator:".",thousandsSeparator:","},
 {locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."}]) {
 const inputs = context.locale === "en-US"
  ? [["2.5",2.5],["2,5",err(ErrorType.VALUE)],["1,234.5",1234.5],["+2.5",2.5],[" 2.5 ",2.5],["2.5E3",2500],["",err(ErrorType.VALUE)],[" ",err(ErrorType.VALUE)]] as const
  : [["2,5",2.5],["2.5",err(ErrorType.VALUE)],["1.234,5",1234.5],["+2,5",2.5],[" 2,5 ",2.5],["2,5E3",2500],["",err(ErrorType.VALUE)],[" ",err(ErrorType.VALUE)]] as const;
 it.each(inputs)(`${context.locale} VALUE and implicit numeric grammar agree on %j`,(input,expected)=>{
  runAuditCase({formula:'VALUE(A1)',grid:[[input]],context,expected});
  runAuditCase({formula:'A1*1',grid:[[input]],context,expected});
 });
 const cases=context.locale==='en-US' ? [['NUMBERVALUE(2.5)',2.5],['NUMBERVALUE("2.5")',2.5],['NUMBERVALUE("2,5")',25]] as const
 : [['NUMBERVALUE(2.5)',2.5],['NUMBERVALUE("2,5")',2.5],['NUMBERVALUE("2.5")',25]] as const;
 it.each(cases)(`${context.locale} NUMBERVALUE workbook defaults %s`,(formula,expected)=>runAuditCase({formula,expected,context}));
}

it.each(['NUMBERVALUE(2.5)', 'NUMBERVALUE("2,5")'])(
  'NUMBERVALUE accepts resolved empty grouping in %s',
  formula => runAuditCase({
    formula,
    context: {locale: 'en-US', decimalSeparator: ',', thousandsSeparator: ''},
    expected: 2.5,
  }),
);

it.each([
  'NUMBERVALUE("2,5","", ".")',
  'NUMBERVALUE("2,5",",", "")',
  'NUMBERVALUE("2,5",",", "..")',
  'NUMBERVALUE("2,5",",", ",")',
])('NUMBERVALUE retains explicit separator validation in %s', formula => runAuditCase({
  formula,
  context: {locale: 'en-US', decimalSeparator: ',', thousandsSeparator: ''},
  expected: err(ErrorType.VALUE),
}));
