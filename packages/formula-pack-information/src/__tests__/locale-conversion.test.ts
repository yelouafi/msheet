import {it} from "vitest";
import {runAuditCase} from "./harness";
it('ISNUMBER sees comma locale arithmetic and N leaves numeric text unchanged',()=>{
 const context={locale:'fr-FR',decimalSeparator:',',thousandsSeparator:'.'};
 runAuditCase({formula:'ISNUMBER("2,5"*1)',context,expected:true});
 runAuditCase({formula:'N("2,5")',context,expected:0});
});
it('ISNUMBER sees en-US arithmetic and N leaves numeric text unchanged',()=>{
 runAuditCase({formula:'ISNUMBER("2.5"*1)',expected:true});
 runAuditCase({formula:'N("2.5")',expected:0});
});
