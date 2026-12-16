import {compileScalarInstructions, type ScalarCoordinate, type ScalarExecutable, type ScalarInstruction} from "@msheet/formula/evaluator";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula/function-registry";
import type {ErrorType} from "@msheet/core/errors";
import type {FormulaProgram} from "../model/formula-program";
import type {GraphCapture} from "./packed-graph";
import {ownData} from "./owned-data";

export type ProgramTemplate = GraphCapture<FormulaProgram>["template"];
type Field = ProgramTemplate["root"];

/** Locate channels by schema paths. Equal values never imply equal bindings. */
export function programField(template: ProgramTemplate, path: readonly string[]): Field | undefined {
  let field: Field | undefined = template.root;
  for (const key of path) {
    if (field?.[0] !== 4) return undefined;
    field = template.nodes[field[1]].fields.find(entry => entry[0] === key)?.[1];
  }
  return field;
}

export interface ScalarProgramPlan {
  readonly instruction: ScalarInstruction;
  readonly execute: ScalarExecutable;
  readonly calls: readonly {readonly functionId: string; readonly sourceName: string}[];
}
const plans = new WeakMap<ProgramTemplate, ScalarProgramPlan | null>();

/** Check every call against the captured, untracked environment before the
 * executable charges a node or reads a cell. Inactive calls stay unobserved. */
export function canExecuteScalarPlan(plan: ScalarProgramPlan, registry: FormulaFunctionRegistryReadView | undefined): boolean {
  return plan.calls.every(call => {
    const definition = registry?.getFunctionDefinition(call.functionId)
      ?? registry?.resolveFunctionDefinition(call.sourceName);
    return definition?.id === call.functionId && !!definition.compiledCall;
  });
}

/** Compile executable structure once; plans retain no slot, source tree or
 * backing channels. Other syntax keeps the ordinary AST evaluator. */
export function scalarProgramTemplate(template: ProgramTemplate): ScalarProgramPlan | undefined {
  if (plans.has(template)) return plans.get(template) ?? undefined;
  const active = new Set<number>(), memo = new Map<number, ScalarInstruction>();
  function build(field: Field | undefined): ScalarInstruction | undefined {
    if (field?.[0] !== 4 || active.has(field[1])) return undefined;
    const index = field[1], previous = memo.get(index);
    if (previous) return previous;
    active.add(index);
    const fields = template.nodes[index].fields;
    const at = (key: string) => fields.find(entry => entry[0] === key)?.[1];
    const constant = (key: string) => {const entry = at(key); return entry?.[0] === 1 ? entry[1] : undefined;};
    const parameter = (key: string, kind: 2 | 3) => {const entry = at(key); return entry?.[0] === kind ? entry[1] as number : undefined;};
    const coordinate = (field: Field | undefined): ScalarCoordinate | undefined => {
      if (field?.[0] !== 4) return undefined;
      const entries = template.nodes[field[1]].fields;
      const row = entries.find(entry => entry[0] === "row")?.[1], col = entries.find(entry => entry[0] === "col")?.[1];
      const sheet = entries.find(entry => entry[0] === "sheet")?.[1];
      return row?.[0] === 2 && col?.[0] === 2 && (!sheet || sheet[0] === 0 || (sheet[0] === 1 && typeof sheet[1] === "string"))
        ? {row: row[1], col: col[1], sheet: sheet?.[0] === 1 ? sheet[1] as string : undefined} : undefined;
    };
    let result: ScalarInstruction | undefined;
    switch (constant("type")) {
      case "number": {const literal = parameter("literal", 3); if (literal !== undefined) result = {type: "number", literal}; break;}
      case "string": {const value = parameter("value", 3); if (value !== undefined) result = {type: "string", value}; break;}
      case "boolean": {const value = constant("value"); if (typeof value === "boolean") result = {type: "boolean", value}; break;}
      case "error": {const errorType = constant("errorType"); if (typeof errorType === "string") result = {type: "error", errorType: errorType as ErrorType}; break;}
      case "omitted": {result = {type: "omitted"}; break;}
      case "cellRef": {
        const ref = coordinate(at("ref"));
        if (ref) result = {type: "cellRef", ...ref};
        break;
      }
      case "range": {
        const start = coordinate(at("start")), end = coordinate(at("end"));
        if (start && end) result = {type: "range", start, end};
        break;
      }
      case "unaryOp": case "postfixOp": {
        const operand = build(at("operand")), op = constant("op");
        if (operand && constant("type") === "postfixOp" && op === "%") result = {type: "postfixOp", operand};
        else if (operand && (op === "+" || op === "-")) result = {type: "unaryOp", op, operand};
        break;
      }
      case "binaryOp": {
        const left = build(at("left")), right = build(at("right")), op = constant("op");
        if (left && right && typeof op === "string") result = {type: "binaryOp", op, left, right};
        break;
      }
      case "functionCall": {
        const functionId = constant("functionId"), sourceName = constant("sourceName"), args = at("args");
        if (typeof functionId !== "string" || typeof sourceName !== "string" || args?.[0] !== 4) break;
        const shape = template.nodes[args[1]];
        if (shape.length < 0 || shape.fields.length !== shape.length) break;
        const children: ScalarInstruction[] = [];
        for (let i = 0; i < shape.length; i++) {
          const entry = shape.fields.find(field => field[0] === String(i));
          const child = build(entry?.[1]);
          if (!child) break;
          children.push(child);
        }
        if (children.length === shape.length) result = {type: "functionCall", functionId, sourceName, args: children};
        break;
      }
    }
    active.delete(index);
    if (result) memo.set(index, result);
    return result;
  }
  let result = build(programField(template, ["ast"]));
  const flag = programField(template, ["cancelsAtRoot"]);
  if (flag?.[0] !== 1 || typeof flag[1] !== "boolean") {plans.set(template, null); return undefined;}
  if (flag[1]) {
    if (result?.type !== "binaryOp" || (result.op !== "+" && result.op !== "-")) {
      plans.set(template, null); return undefined;
    }
    result = {...result, cancelAtRoot: true};
  }
  if (!result) {plans.set(template, null); return undefined;}
  const instruction = ownData(result), calls: {functionId: string; sourceName: string}[] = [];
  function collect(node: ScalarInstruction): void {
    if (node.type === "functionCall") {calls.push({functionId: node.functionId, sourceName: node.sourceName}); node.args.forEach(collect);}
    else if (node.type === "unaryOp" || node.type === "postfixOp") collect(node.operand);
    else if (node.type === "binaryOp") {collect(node.left); collect(node.right);}
  }
  collect(instruction);
  const plan = {instruction, execute: compileScalarInstructions(instruction), calls};
  plans.set(template, plan);
  return plan;
}
