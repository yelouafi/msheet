import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType, type Token} from "@msheet/formula/tokens";
import {parseCellReference} from "@msheet/formula/parser";
import {parse, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {ASTNode} from "@msheet/formula/ast";
import type {CellRef} from "@msheet/core/types";
import {collectFormulaDependencies} from "../features/formula-order";
import type {FormulaProgram} from "../model/formula-program";
import {PackedGraphCodec, type GraphCapture} from "./packed-graph";
import {ownData} from "./owned-data";
import {canExecuteScalarPlan, programField, scalarProgramTemplate} from "./scalar-program-template";
import type {CapturedFormulaProgram} from "./stored-formula-program";

interface Layout {readonly key: string; readonly references: ReadonlyMap<number, CellRef>}
interface Binding {
  readonly template: GraphCapture<FormulaProgram>["template"];
  readonly numbers: readonly number[];
  readonly texts: readonly string[];
  readonly literals: readonly {readonly token: number; readonly channel: number}[];
  readonly references: readonly {readonly token: number; readonly rows: readonly number[]; readonly cols: readonly number[]}[];
}
const referenceKey = (sheet: string | null | undefined, row: number, col: number) => JSON.stringify([sheet ?? null, row, col]);

/** Parser-effective positions/widths are fixed in a template. Only literals and
 * decoded reference coordinates vary; anchor flags, sheets and dedup shape do not. */
function tokenLayout(tokens: readonly Token[]): Layout | undefined {
  const references = new Map<number, CellRef>(), equalities = new Map<string, number>(), key: unknown[] = [];
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index], width = token.sourceLength ?? token.value.length;
    // The current layout binder maps each dependency rectangle to one cell
    // token. Range endpoints can normalize across two tokens, so always parse
    // those formulas before capturing their shared packed graph template.
    if (token.type === TokenType.Colon) return undefined;
    if (token.type === TokenType.CellRef) {
      const sheet = tokens[index - 1]?.type === TokenType.Exclamation && tokens[index - 2]?.type === TokenType.Identifier
        ? tokens[index - 2].value : undefined;
      const ref = parseCellReference(token.value, sheet), equality = referenceKey(ref.sheet, ref.row, ref.col);
      if (!equalities.has(equality)) equalities.set(equality, equalities.size);
      references.set(index, ref);
      key.push([token.type, token.position, width, ref.absCol, ref.absRow, equalities.get(equality)]);
    } else if (token.type === TokenType.Number || token.type === TokenType.String)
      key.push([token.type, token.position, width]);
    else if (token.type === TokenType.Identifier) {
      if (!((tokens[index + 1]?.type === TokenType.Exclamation && tokens[index + 2]?.type === TokenType.CellRef)
        || tokens[index + 1]?.type === TokenType.LParen)) return undefined;
      key.push([token.type, token.position, width, token.value]);
    } else if (token.type === TokenType.Boolean || token.type === TokenType.Error
      || (token.type >= TokenType.Plus && token.type <= TokenType.NEQ)
      || token.type === TokenType.LParen || token.type === TokenType.RParen
      || token.type === TokenType.Exclamation || token.type === TokenType.Comma || token.type === TokenType.EOF)
      key.push([token.type, token.position, width, token.value]);
    else return undefined;
  }
  return {key: JSON.stringify(key), references};
}

function templateBinding(program: Extract<FormulaProgram, {kind: "compiled"}>, capture: GraphCapture<FormulaProgram>,
  tokens: readonly Token[], layout: Layout, registry: FormulaFunctionRegistryReadView): Binding | undefined {
  const plan = scalarProgramTemplate(capture.template);
  if (!plan || !canExecuteScalarPlan(plan, registry)) return undefined;
  const literals: {token: number; channel: number}[] = [];
  const references = new Map<number, {token: number; rows: number[]; cols: number[]}>();
  function channel(path: readonly string[], kind: 2 | 3) {
    const field = programField(capture.template, path);
    return field?.[0] === kind ? field[1] as number : undefined;
  }
  function reference(token: number) {
    let binding = references.get(token);
    if (!binding) {binding = {token, rows: [], cols: []}; references.set(token, binding);}
    return binding;
  }
  function bindCoordinates(token: number, rowPaths: readonly string[][], colPaths: readonly string[][]) {
    const rows = rowPaths.map(path => channel(path, 2)), cols = colPaths.map(path => channel(path, 2));
    if (rows.some(index => index === undefined) || cols.some(index => index === undefined)) return false;
    const binding = reference(token);
    binding.rows.push(...rows as number[]); binding.cols.push(...cols as number[]);
    return true;
  }
  function leafToken(node: ASTNode, type: TokenType) {
    const matches: number[] = [];
    for (let index = 0; index < tokens.length; index++) if (tokens[index].type === type
      && tokens[index].position >= node.span.start && tokens[index].position < node.span.end) matches.push(index);
    return matches.length === 1 ? matches[0] : undefined;
  }
  function visit(node: ASTNode, path: string[]): boolean {
    switch (node.type) {
      case "number": case "string": {
        const token = leafToken(node, node.type === "number" ? TokenType.Number : TokenType.String);
        const field = channel([...path, node.type === "number" ? "literal" : "value"], 3);
        if (token === undefined || field === undefined) return false;
        literals.push({token, channel: field}); return true;
      }
      case "cellRef": {
        const token = leafToken(node, TokenType.CellRef);
        return token !== undefined && bindCoordinates(token, [[...path, "ref", "row"]], [[...path, "ref", "col"]]);
      }
      case "boolean": case "error": return true;
      case "unaryOp": case "postfixOp": return visit(node.operand, [...path, "operand"]);
      case "binaryOp": return visit(node.left, [...path, "left"]) && visit(node.right, [...path, "right"]);
      case "functionCall": return typeof node.functionId === "string"
        && node.args.every((arg, index) => visit(arg, [...path, "args", String(index)]));
      default: return false;
    }
  }
  if (!visit(program.ast, ["ast"])) return undefined;
  // The parser's dependency walk owns ordering/deduplication. Bind each exact
  // metadata entry to its decoded coordinate group, never to an equal number.
  for (let index = 0; index < program.references.length; index++) {
    const ref = program.references[index], key = referenceKey(ref.sheet, ref.top, ref.left);
    const token = [...layout.references].find(([, value]) => referenceKey(value.sheet, value.row, value.col) === key)?.[0];
    if (token === undefined || !bindCoordinates(token, [["references", String(index), "top"], ["references", String(index), "bottom"]],
      [["references", String(index), "left"], ["references", String(index), "right"]])) return undefined;
  }
  return {template: capture.template, numbers: [...capture.numbers], texts: [...capture.texts], literals, references: [...references.values()]};
}

/** One captured function environment and one bounded preparation scope. Valid
 * scalar layouts parse once; each cell binds exact parameters without an AST. */
export class FormulaProgramCompiler {
  readonly #graphs = new PackedGraphCodec<FormulaProgram>(false);
  readonly #templates = new Map<string, Binding>();
  constructor(readonly registry: FormulaFunctionRegistryReadView) {}

  compile(expression: string): CapturedFormulaProgram {
    let tokens: Token[];
    try {tokens = tokenize(expression, {decimalSeparator: "."});}
    catch (error) {return this.#invalid(error);}
    const layout = tokenLayout(tokens), retained = layout && this.#templates.get(layout.key);
    if (retained && layout) {
      this.#templates.delete(layout.key); this.#templates.set(layout.key, retained);
      const numbers = [...retained.numbers], texts = [...retained.texts];
      for (const binding of retained.literals) texts[binding.channel] = tokens[binding.token].value;
      for (const binding of retained.references) {
        const ref = layout.references.get(binding.token)!;
        for (const channel of binding.rows) numbers[channel] = ref.row;
        for (const channel of binding.cols) numbers[channel] = ref.col;
      }
      return {kind: "compiled", capture: {template: retained.template, numbers, texts}};
    }
    let program: FormulaProgram;
    try {
      const ast = parse(tokens, {functionRegistry: this.registry});
      program = {kind: "compiled", ast, ...collectFormulaDependencies(ast)};
    } catch (error) {return this.#invalid(error);}
    const capture = this.#graphs.capture(ownData(program));
    const binding = layout && templateBinding(program, capture, tokens, layout, this.registry);
    if (binding && layout) {
      if (this.#templates.size === 128) this.#templates.delete(this.#templates.keys().next().value!);
      this.#templates.set(layout.key, binding);
    }
    return {kind: program.kind, capture};
  }

  #invalid(error: unknown): CapturedFormulaProgram {
    return {kind: "invalid", capture: this.#graphs.capture(ownData({kind: "invalid", message: error instanceof Error ? error.message : "Invalid formula."}))};
  }
  close(): void {this.#templates.clear(); this.#graphs.close();}
}
