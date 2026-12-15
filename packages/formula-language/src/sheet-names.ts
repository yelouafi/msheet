import type { FormulaDialectOptions } from "@msheet/formula/dialect";
import type { ASTNode } from "@msheet/formula/ast";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import { getFormulaInputParts } from "./input";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";
import { ErrorType } from "@msheet/core/errors";
import { CURRENT_WORKBOOK_NAME_QUALIFIER, isValidNamedRangeName } from "@msheet/core/named-ranges";

const UNQUOTED_SHEET_NAME_RE = /^[A-Za-z_][A-Za-z0-9_]*$/;

export function serializeDefinedNameQualifier(qualifier: string): string {
  return qualifier === CURRENT_WORKBOOK_NAME_QUALIFIER ? qualifier : serializeSheetName(qualifier);
}

export function serializeSheetName(name: string): string {
  if (UNQUOTED_SHEET_NAME_RE.test(name)) {
    return name;
  }
  return `'${name.replace(/'/g, "''")}'`;
}

/** Force an identifier when a defined name resembles a cell or a localized
 * boolean. Quoted identifiers preserve the name's spelling without ambiguity. */
export function serializeDefinedName(name: string): string {
  try {
    const tokens = tokenize(name);
    if (tokens.length === 2 && tokens[0].type === TokenType.Identifier && tokens[0].value === name
      && tokens[1].type === TokenType.EOF) return name;
  } catch { /* Quoting also handles otherwise non-tokenizable identifier text. */ }
  return `'${name.replace(/'/g, "''")}'`;
}

function quotedIdentifierEnd(input: string, start: number): number {
  let pos = start + 1;
  while (pos < input.length) {
    if (input[pos] === "'") {
      if (pos + 1 < input.length && input[pos + 1] === "'") {
        pos += 2;
        continue;
      }
      return pos + 1;
    }
    pos++;
  }
  return input.length;
}

export function renameSheetRefsInFormula(
  input: string,
  oldName: string,
  newName: string,
  dialectOptions: FormulaDialectOptions = {},
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  try {
    try {
      tokens = tokenize(body, dialectOptions);
    } catch {
      tokens = tokenize(body);
    }
  } catch {
    return input;
  }

  let changed = false;
  let cursor = 0;
  let result = "";

  for (let i = 0; i < tokens.length - 1; i++) {
    const token = tokens[i];
    const next = tokens[i + 1];
    if (
      token.type !== TokenType.Identifier ||
      next.type !== TokenType.Exclamation ||
      token.value.toUpperCase() !== oldName.toUpperCase()
    ) {
      continue;
    }

    const tokenEnd =
      body[token.position] === "'"
        ? quotedIdentifierEnd(body, token.position)
        : token.position + token.value.length;

    result += body.slice(cursor, token.position);
    result += serializeSheetName(newName);
    cursor = tokenEnd;
    changed = true;
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${input.slice(0, formula.prefixIndex + 1)}${result}`;
}

/** Permanently replaces references qualified by a deleted worksheet with #REF!. */
export function invalidateSheetRefsInFormula(
  input: string,
  sheetName: string,
  dialectOptions: FormulaDialectOptions = {},
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  try {
    try {
      tokens = tokenize(body, dialectOptions);
    } catch {
      tokens = tokenize(body);
    }
  } catch {
    return input;
  }

  const sheetKey = sheetName.trim().toUpperCase();
  let changed = false;
  let cursor = 0;
  let result = "";

  for (let index = 0; index < tokens.length - 2; index += 1) {
    const qualifier = tokens[index]!;
    const bang = tokens[index + 1]!;
    const target = tokens[index + 2]!;
    if (
      qualifier.type !== TokenType.Identifier
      || qualifier.value.trim().toUpperCase() !== sheetKey
      || bang.type !== TokenType.Exclamation
      || (target.type !== TokenType.CellRef && target.type !== TokenType.Identifier && target.type !== TokenType.ColumnRange && target.type !== TokenType.RowRange)
    ) {
      continue;
    }

    let last = target;
    if (
      target.type === TokenType.CellRef
      && tokens[index + 3]?.type === TokenType.Colon
      && tokens[index + 4]?.type === TokenType.CellRef
    ) {
      last = tokens[index + 4]!;
      index += 2;
    }

    result += body.slice(cursor, qualifier.position);
    result += ErrorType.REF;
    cursor = last.position + (last.sourceLength ?? last.value.length);
    changed = true;
    index += 2;
  }

  if (!changed) return input;
  result += body.slice(cursor);
  return `${input.slice(0, formula.prefixIndex + 1)}${result}`;
}

export interface NamedRangeFormulaReference {
  name: string;
  qualifier?: string;
}

export interface RenameNamedRangeRefsOptions extends FormulaDialectOptions {
  functionRegistry?: FormulaFunctionRegistryReadView;
  shouldRename?: (reference: NamedRangeFormulaReference) => boolean;
  /** Optional syntax-owned replacement for hosts that must qualify a renamed
   * reference to avoid capturing a lexical or worksheet-local name. */
  replacementForReference?: (reference: NamedRangeFormulaReference, context: {readonly replacementIsLexicallyBound: boolean}) => string;
}

export type RenameNamedRangeQualifierRefsOptions = RenameNamedRangeRefsOptions;

interface FormulaReplacement {
  start: number;
  end: number;
  reference?: NamedRangeFormulaReference;
  boundNames?: ReadonlySet<string>;
}

/** Token positions are ordered. Restrict each AST lookup to its own span,
 * rather than copying or scanning the entire formula for every name. */
function tokenIndexAtOrAfter(tokens: ReturnType<typeof tokenize>, position: number): number {
  let low = 0, high = tokens.length;
  while (low < high) {
    const middle = low + Math.floor((high - low) / 2);
    if (tokens[middle].position < position) low = middle + 1;
    else high = middle;
  }
  return low;
}

function nameTokenInSpan(tokens: ReturnType<typeof tokenize>, node: Extract<ASTNode, {type: "name"}>, key: string) {
  for (let index = tokenIndexAtOrAfter(tokens, node.span.end) - 1;
    index >= 0 && tokens[index].position >= node.span.start; index--) {
    const token = tokens[index];
    if (token.type === TokenType.Identifier && token.value.trim().toUpperCase() === key) return token;
  }
  return undefined;
}

function isLambdaCall(node: ASTNode): boolean {
  if (node.type === "functionCall") {
    return node.functionId === "lambda"
      || node.sourceName.trim().toUpperCase() === "LAMBDA";
  }
  return node.type === "call"
    && node.callee.type === "name"
    && !node.callee.qualifier
    && node.callee.name.trim().toUpperCase() === "LAMBDA";
}

function isLetCall(node: ASTNode): boolean {
  if (node.type === "functionCall") {
    return node.functionId === "let"
      || node.sourceName.trim().toUpperCase() === "LET";
  }
  return node.type === "call"
    && node.callee.type === "name"
    && !node.callee.qualifier
    && node.callee.name.trim().toUpperCase() === "LET";
}

function visitNamedRangeReferences(
  node: ASTNode,
  oldKey: string,
  boundNames: ReadonlySet<string>,
  replacements: FormulaReplacement[],
  tokens: ReturnType<typeof tokenize>,
  shouldRename: (reference: NamedRangeFormulaReference) => boolean,
  renameCallCallees: boolean,
): void {
  if (node.type === "name") {
    const key = node.name.trim().toUpperCase();
    if (
      key !== oldKey
      || (!node.qualifier && boundNames.has(key))
      || !shouldRename({
        name: node.name,
        ...(node.qualifier ? { qualifier: node.qualifier } : {}),
      })
    ) {
      return;
    }
    const token = nameTokenInSpan(tokens, node, key);
    if (token) {
      replacements.push({
        start: token.position,
        end: token.position + (token.sourceLength ?? token.value.length),
        reference: {name: node.name, ...(node.qualifier ? {qualifier: node.qualifier} : {})},
        boundNames,
      });
    }
    return;
  }

  if (
    (node.type === "call" || node.type === "functionCall")
    && isLambdaCall(node)
  ) {
    const params = node.args.slice(0, -1).flatMap((arg) => (
      arg.type === "name" && !arg.qualifier
        ? [arg.name.trim().toUpperCase()]
        : []
    ));
    const body = node.args[node.args.length - 1];
    if (!body) return;
    visitNamedRangeReferences(
      body,
      oldKey,
      new Set([...boundNames, ...params]),
      replacements,
      tokens,
      shouldRename,
      renameCallCallees,
    );
    return;
  }

  if (
    (node.type === "call" || node.type === "functionCall")
    && isLetCall(node)
  ) {
    let scopedNames = new Set(boundNames);
    const resultIndex = node.args.length - 1;
    for (let index = 0; index < resultIndex; index += 2) {
      const binding = node.args[index];
      const value = node.args[index + 1];
      if (!binding || !value) break;
      if (binding.type !== "name" || binding.qualifier) {
        visitNamedRangeReferences(
          binding,
          oldKey,
          scopedNames,
          replacements,
          tokens,
          shouldRename,
          renameCallCallees,
        );
        visitNamedRangeReferences(
          value,
          oldKey,
          scopedNames,
          replacements,
          tokens,
          shouldRename,
          renameCallCallees,
        );
        continue;
      }
      // LET bindings enter scope after their value expression. This preserves
      // references to outer names in the value while protecting the binding
      // and every later value/result that resolves to it.
      visitNamedRangeReferences(
        value,
        oldKey,
        scopedNames,
        replacements,
        tokens,
        shouldRename,
        renameCallCallees,
      );
      scopedNames = new Set([
        ...scopedNames,
        binding.name.trim().toUpperCase(),
      ]);
    }
    const result = node.args[resultIndex];
    if (!result) return;
    visitNamedRangeReferences(
      result,
      oldKey,
      scopedNames,
      replacements,
      tokens,
      shouldRename,
      renameCallCallees,
    );
    return;
  }

  switch (node.type) {
    case "binaryOp":
      visitNamedRangeReferences(
        node.left,
        oldKey,
        boundNames,
        replacements,
        tokens,
        shouldRename,
        renameCallCallees,
      );
      visitNamedRangeReferences(
        node.right,
        oldKey,
        boundNames,
        replacements,
        tokens,
        shouldRename,
        renameCallCallees,
      );
      return;
    case "unaryOp":
    case "postfixOp":
      visitNamedRangeReferences(
        node.operand,
        oldKey,
        boundNames,
        replacements,
        tokens,
        shouldRename,
        renameCallCallees,
      );
      return;
    case "referenceRange":
      visitNamedRangeReferences(node.start, oldKey, boundNames, replacements, tokens, shouldRename, renameCallCallees);
      visitNamedRangeReferences(
        node.end,
        oldKey,
        boundNames,
        replacements,
        tokens,
        shouldRename,
        renameCallCallees,
      );
      return;
    case "functionCall":
      for (const arg of node.args) {
        visitNamedRangeReferences(
          arg,
          oldKey,
          boundNames,
          replacements,
          tokens,
          shouldRename,
          renameCallCallees,
        );
      }
      return;
    case "call":
      if (renameCallCallees || node.callee.type !== "name" || node.callee.qualifier) {
        visitNamedRangeReferences(
          node.callee,
          oldKey,
          boundNames,
          replacements,
          tokens,
          shouldRename,
          renameCallCallees,
        );
      }
      for (const arg of node.args) {
        visitNamedRangeReferences(
          arg,
          oldKey,
          boundNames,
          replacements,
          tokens,
          shouldRename,
          renameCallCallees,
        );
      }
      return;
    case "arrayConstant":
      for (const row of node.rows) {
        for (const element of row) {
          visitNamedRangeReferences(
            element,
            oldKey,
            boundNames,
            replacements,
            tokens,
            shouldRename,
            renameCallCallees,
          );
        }
      }
      return;
    case "union":
      for (const area of node.areas) {
        visitNamedRangeReferences(
          area,
          oldKey,
          boundNames,
          replacements,
          tokens,
          shouldRename,
          renameCallCallees,
        );
      }
      return;
    case "number":
    case "string":
    case "boolean":
    case "error":
    case "omitted":
    case "cellRef":
    case "range":
    case "structuredReference":
      return;
  }
}

function visitQualifiedNamedRangeReferences(
  node: ASTNode,
  visit: (node: Extract<ASTNode, { type: "name" }>) => void,
): void {
  if (node.type === "name") {
    if (node.qualifier) visit(node);
    return;
  }

  switch (node.type) {
    case "binaryOp":
      visitQualifiedNamedRangeReferences(node.left, visit);
      visitQualifiedNamedRangeReferences(node.right, visit);
      return;
    case "unaryOp":
    case "postfixOp":
      visitQualifiedNamedRangeReferences(node.operand, visit);
      return;
    case "referenceRange":
      visitQualifiedNamedRangeReferences(node.start, visit);
      visitQualifiedNamedRangeReferences(node.end, visit);
      return;
    case "functionCall":
      for (const arg of node.args) {
        visitQualifiedNamedRangeReferences(arg, visit);
      }
      return;
    case "call":
      visitQualifiedNamedRangeReferences(node.callee, visit);
      for (const arg of node.args) {
        visitQualifiedNamedRangeReferences(arg, visit);
      }
      return;
    case "arrayConstant":
      for (const row of node.rows) {
        for (const element of row) {
          visitQualifiedNamedRangeReferences(element, visit);
        }
      }
      return;
    case "union":
      for (const area of node.areas) {
        visitQualifiedNamedRangeReferences(area, visit);
      }
      return;
    case "number":
    case "string":
    case "boolean":
    case "error":
    case "omitted":
    case "cellRef":
    case "range":
    case "structuredReference":
      return;
  }
}

/**
 * Rewrites defined-name references while leaving strings, built-in function
 * names, and lexically bound LAMBDA/LET identifiers untouched. Callers may
 * filter individual qualified or unqualified references through `shouldRename`.
 */
export function renameNamedRangeRefsInFormula(
  input: string,
  oldName: string,
  newName: string,
  options: RenameNamedRangeRefsOptions = {},
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  let ast: ASTNode;
  try {
    try {
      tokens = tokenize(body, options);
    } catch {
      tokens = tokenize(body);
    }
    ast = parse(tokens, { functionRegistry: options.functionRegistry });
  } catch {
    return input;
  }

  const oldKey = oldName.trim().toUpperCase();
  const replacements: FormulaReplacement[] = [];
  visitNamedRangeReferences(
    ast,
    oldKey,
    new Set(),
    replacements,
    tokens,
    options.shouldRename ?? (() => true),
    Boolean(options.functionRegistry),
  );
  if (replacements.length === 0) return input;

  replacements.sort((left, right) => left.start - right.start);
  let cursor = 0;
  let result = "";
  for (const replacement of replacements) {
    if (replacement.start < cursor) continue;
    result += body.slice(cursor, replacement.start);
    result += replacement.reference && options.replacementForReference
      ? options.replacementForReference(replacement.reference, {replacementIsLexicallyBound: !replacement.reference.qualifier
        && Boolean(replacement.boundNames?.has(newName.trim().toUpperCase()))})
      : isValidNamedRangeName(newName) ? serializeDefinedName(newName.trim()) : newName;
    cursor = replacement.end;
  }
  result += body.slice(cursor);
  return `${input.slice(0, formula.prefixIndex + 1)}${result}`;
}

/**
 * Qualifies unqualified references to the supplied worksheet-scoped names.
 * Parsing through the named-reference visitor keeps function names, strings,
 * and lexically bound LAMBDA/LET identifiers out of the replacement set.
 */
export function qualifyNamedRangeRefsInFormula(
  input: string,
  names: readonly string[],
  qualifier: string,
  options: RenameNamedRangeRefsOptions = {},
): string {
  const serializedQualifier = serializeDefinedNameQualifier(qualifier);
  return names.reduce((formula, name) => renameNamedRangeRefsInFormula(
    formula,
    name,
    `${serializedQualifier}!${serializeDefinedName(name)}`,
    {
      ...options,
      shouldRename: (reference) => (
        !reference.qualifier
        && (options.shouldRename?.(reference) ?? true)
      ),
    },
  ), input);
}

/**
 * Rewrites the qualifier of parsed defined-name references. Cell and range
 * references using the same qualifier are intentionally left untouched.
 */
export function renameNamedRangeQualifierRefsInFormula(
  input: string,
  oldQualifier: string,
  newQualifier: string,
  options: RenameNamedRangeQualifierRefsOptions = {},
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  let ast: ASTNode;
  try {
    try {
      tokens = tokenize(body, options);
    } catch {
      tokens = tokenize(body);
    }
    ast = parse(tokens, { functionRegistry: options.functionRegistry });
  } catch {
    return input;
  }

  const oldKey = oldQualifier.trim().toUpperCase();
  const shouldRename = options.shouldRename ?? (() => true);
  const replacements: FormulaReplacement[] = [];
  visitQualifiedNamedRangeReferences(ast, (node) => {
    if (
      node.qualifier?.trim().toUpperCase() !== oldKey
      || !shouldRename({
        name: node.name,
        qualifier: node.qualifier,
      })
    ) {
      return;
    }
    const token = tokens[tokenIndexAtOrAfter(tokens, node.span.start)];
    if (!token || token.type !== TokenType.Identifier || token.position !== node.span.start
      || token.value.trim().toUpperCase() !== oldKey) return;
    replacements.push({
      start: token.position,
      end: body[token.position] === "'"
        ? quotedIdentifierEnd(body, token.position)
        : token.position + token.value.length,
    });
  });
  if (replacements.length === 0) return input;

  replacements.sort((left, right) => left.start - right.start);
  let cursor = 0;
  let result = "";
  for (const replacement of replacements) {
    if (replacement.start < cursor) continue;
    result += body.slice(cursor, replacement.start);
    result += serializeSheetName(newQualifier);
    cursor = replacement.end;
  }
  result += body.slice(cursor);
  return `${input.slice(0, formula.prefixIndex + 1)}${result}`;
}
