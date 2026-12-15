/** OOXML local-parameter spelling. This is a syntax conversion, independent of
 * any workbook evaluator or name registry. Keep source layout and quoted data. */
export function tokenizeFormula(expression: string) {
  const tokens: {text:string; start:number; end:number; name:boolean}[] = [];
  const identifier = /[$\p{L}_\\][$\p{L}\p{N}_.\\]*/uy;
  for (let index=0; index<expression.length;) {
    if (/\s/.test(expression[index]!)) {index++; continue;}
    const start=index, char=expression[index]!;
    let name=false;
    if (char === '"' || char === "'") {
      name = char === "'";
      index++;
      while (index<expression.length) {
        if (expression[index++] !== char) continue;
        if (expression[index] === char) {index++; continue;}
        break;
      }
    } else if (char === "[") {
      let depth=1; index++;
      while (index<expression.length && depth) {
        if (expression[index] === "'" && index + 1 < expression.length) {index += 2; continue;}
        if (expression[index] === "[") depth++;
        if (expression[index] === "]") depth--;
        index++;
      }
    } else {
      const special=expression.slice(index).match(/^(?:#[A-Za-z0-9/_]+[!?]?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)/i);
      identifier.lastIndex=index;
      const match=special ? null : identifier.exec(expression);
      if (special) index+=special[0].length;
      else if (match) {index+=match[0].length; name=true;}
      else index++;
    }
    tokens.push({text:expression.slice(start,index),start,end:index,name});
  }
  return tokens;
}

function replaceTokens(expression: string, tokens: ReturnType<typeof tokenizeFormula>, edits: ReadonlyMap<number,string>) {
  let result="",cursor=0;
  for (let i=0;i<tokens.length;i++) {
    const replacement=edits.get(i); if (replacement === undefined) continue;
    const token=tokens[i]!;result+=expression.slice(cursor,token.start)+replacement;cursor=token.end;
  }
  return result+expression.slice(cursor);
}

export function transformFormulaFunctionNames(expression: string, transform: (name: string) => string): string {
  const tokens=tokenizeFormula(expression),edits=new Map<number,string>();
  for(let i=0;i<tokens.length;i++) if(tokens[i]!.name && tokens[i+1]?.text === "(" && tokens[i-1]?.text !== "!")
    edits.set(i,transform(tokens[i]!.text));
  return replaceTokens(expression,tokens,edits);
}

export function transformLocalParameters(expression: string, exporting: boolean,
  options: {isFunctionName?: (name:string)=>boolean; canonicalLocalCalls?:boolean} = {}): string {
  const tokens=tokenizeFormula(expression);
  const closes=new Map<number,number>(), stack:number[]=[];
  for (let i=0;i<tokens.length;i++) {
    if (tokens[i]!.text === "(" || tokens[i]!.text === "{") stack.push(i);
    else if (tokens[i]!.text === ")" || tokens[i]!.text === "}") {
      const start=stack.pop(); if (start !== undefined) closes.set(start,i);
    }
  }
  const edits=new Map<number,string>();
  const unquote=(name:string) => name.startsWith("'") ? name.slice(1,-1).replace(/''/g,"'") : name;
  const bare=(name:string) => unquote(name).replace(/^_xlpm\./i, "");
  const spelling=(name:string) => exporting ? `_xlpm.${bare(name)}`
    : /^_xlpm\./i.test(unquote(name)) ? bare(name) : name;
  function visit(start:number,end:number,scope:ReadonlySet<string>) {
    for (let i=start;i<end;i++) {
      const token=tokens[i]!;
      const close=closes.get(i+1);
      if (token.name && tokens[i+1]?.text === "(" && close !== undefined && close<end) {
        const functionName=token.text.replace(/^_xlfn\./i, "").toUpperCase();
        if ((functionName === "LET" || functionName === "LAMBDA") && tokens[i-1]?.text !== "!") {
          const args: [number,number][]=[]; let argStart=i+2;
          for (let j=argStart;j<close;j++) {
            const nested=closes.get(j);
            if (nested !== undefined) {j=nested; continue;}
            if (tokens[j]!.text === ",") {args.push([argStart,j]);argStart=j+1;}
          }
          args.push([argStart,close]);
          const local=new Set(scope), result=args.length-1;
          for (let a=0;a<result;a+=functionName === "LET" ? 2 : 1) {
            const [from,to]=args[a]!, label=to === from+1 ? tokens[from] : undefined;
            if (functionName === "LET" && a+1<result) visit(...args[a+1]!,local);
            if (label?.name) {
              edits.set(from,spelling(label.text)); local.add(bare(label.text).toUpperCase());
            }
          }
          visit(...args[result]!,local);
        } else {
          if (scope.has(bare(token.text).toUpperCase()) && tokens[i-1]?.text !== "!"
            && (exporting ? options.isFunctionName && !options.isFunctionName(token.text)
              : options.canonicalLocalCalls && /^_xlpm\./i.test(token.text))) edits.set(i,spelling(token.text));
          visit(i+2,close,scope);
        }
        i=close; continue;
      }
      if (token.name && scope.has(bare(token.text).toUpperCase())
        && tokens[i-1]?.text !== "!" && tokens[i+1]?.text !== "!"
        && !tokens[i+1]?.text.startsWith("[")) edits.set(i,spelling(token.text));
    }
  }
  visit(0,tokens.length,new Set());
  return replaceTokens(expression,tokens,edits);
}
