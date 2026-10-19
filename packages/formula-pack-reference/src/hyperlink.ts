import type {FormulaFunctionDefinition,FormulaFunctionImplementation,FormulaResultImplementation} from "@msheet/formula/function-definition";
import {formulaValue,formulaResult} from "@msheet/formula/reference-value";
import {coerceScalarToText} from "@msheet/formula/coercion";
import {liftFormulaResults} from "@msheet/formula/function-runner";
import {ErrorType,SpreadsheetError,isError} from "@msheet/core/errors";

const resultImpl:FormulaResultImplementation=(args,ctx,evaluate)=>{
  if(args.length<1||args.length>2)return formulaResult(new SpreadsheetError(ErrorType.VALUE));
  const read=(index:number)=>args[index].type==="omitted"?ctx.numeric.fromNumber(0):evaluate(args[index],ctx).value;
  const target=read(0);
  if(isError(target))return formulaResult(target);
  const label=args.length===1?target:read(1);
  const hyperlinkTargets:(string|null)[][]=[];
  const value=liftFormulaResults([target,label],([destination,display],{rowIndex,colIndex})=>{
    const row=hyperlinkTargets[rowIndex]??(hyperlinkTargets[rowIndex]=[]);
    if(isError(destination)||isError(display)){row[colIndex]=null;return isError(destination)?destination:display;}
    row[colIndex]=coerceScalarToText(destination,ctx.numeric);
    return display??ctx.numeric.fromNumber(0);
  },{propagateErrors:false,resources:ctx.resources});
  return {kind:"evaluation",value,hyperlinkTargets};
};
const impl:FormulaFunctionImplementation=(args,ctx,evaluate)=>formulaValue(resultImpl(args,ctx,(node,local)=>formulaResult(evaluate(node,local))));
export const HYPERLINK_FUNCTION:FormulaFunctionDefinition={id:"hyperlink",canonicalName:"HYPERLINK",category:"reference",impl,
  resultCall:{implementation:impl,execute:resultImpl}};
