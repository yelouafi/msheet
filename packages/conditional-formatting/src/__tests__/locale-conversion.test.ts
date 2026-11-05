import {captureEvaluationClock} from "@msheet/core/temporal";
import {expect,it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import type {Worksheet,ConditionalFormatCondition} from "@msheet/core/types";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {getConditionalFormatPatch,normalizeConditionalFormatRule} from "../index";
for(const settings of [{locale:"en-US",decimalSeparator:".",thousandsSeparator:",",text:'2.5'},
 {locale:"fr-FR",decimalSeparator:",",thousandsSeparator:".",text:'2,5'}]) {
 it.each([
  {type:'formula',formula:'=A1*1>2'},
  {type:'formula',formula:`=B1&""="${settings.text}"`},
  {type:'cellValue',operator:'greaterThan',value:{kind:'formula',formula:`="${settings.text}"`}},
  {type:'text',operator:'equalTo',value:{kind:'formula',formula:'=B1'}},
 ] satisfies ConditionalFormatCondition[])(`${settings.locale} CF expression and operands share conversion %j`,condition=>{
  const rule=normalizeConditionalFormatRule({id:'r',ranges:[{start:{row:0,col:0},end:{row:0,col:0}}],condition,format:{bold:true}},0);
  expect(rule).not.toBeNull();if(!rule)throw Error('Expected rule');
  const numericCell=condition.type==='cellValue';
  const sheet:Worksheet={id:'s',name:'Sheet1',cells:{'0,0':{input:'',value:numericCell?numberBackend.fromNumber(3):settings.text},'0,1':{input:'',value:numberBackend.fromNumber(2.5)}},
   borderEdges:{},merges:{},columnWidths:{},rowHeights:{},conditionalFormats:[rule]};
  const options={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion:resolveValueConversion(settings,numberBackend)};
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect(getConditionalFormatPatch(sheet,{row:0,col:0},options)).toEqual({bold:true});
 });
 it('formats comparable numeric cell text with the workbook decimal separator',()=>{
  const rule=normalizeConditionalFormatRule({id:'r',ranges:[{start:{row:0,col:0},end:{row:0,col:0}}],condition:{type:'text',operator:'equalTo',value:settings.text},format:{italic:true}},0);
  if(!rule)throw Error('Expected rule');
  const sheet:Worksheet={id:'s',name:'Sheet1',cells:{'0,0':{input:'',value:numberBackend.fromNumber(2.5)}},borderEdges:{},merges:{},columnWidths:{},rowHeights:{},conditionalFormats:[rule]};
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect(getConditionalFormatPatch(sheet,{row:0,col:0},{clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion:resolveValueConversion(settings,numberBackend)})).toEqual({italic:true});
 });
}
