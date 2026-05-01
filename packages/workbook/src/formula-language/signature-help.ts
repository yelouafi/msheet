import type { FormulaDialectOptions } from "@msheet/formula/dialect";
import {
  getLocalizedFunctionSignature,
  resolveLocalizedFunctionSignatureParameterIndex,
  type LocalizedFormulaFunctionSignature,
} from "../formula/function-signatures";
import type { FormulaFunctionResolutionOptions } from "../formula/function-registry";
import { resolveFunctionDefinition } from "../formula/functions";
import { getFormulaInputParts } from "../formula/input";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType, type Token } from "@msheet/formula/tokens";

type Frame =
  | { kind: "group" }
  | { kind: "array" }
  | {
      kind: "function";
      functionId: string | null;
      sourceName: string;
      argumentIndex: number;
      argumentStart: number;
      openTokenIndex: number;
    };

export interface FormulaSignatureHelpResult {
  functionId: string;
  sourceName: string;
  argumentIndex: number;
  argumentStart: number;
  argumentEnd: number;
  activeParameterIndex: number | null;
  signature: LocalizedFormulaFunctionSignature;
}

function buildSignatureHelpResult(
  frame: Extract<Frame, { kind: "function" }>,
  parts: ReturnType<typeof getFormulaInputParts>,
  tokens: Token[],
  options: Pick<FormulaDialectOptions, "locale" | "functionLanguage"> & FormulaFunctionResolutionOptions,
): FormulaSignatureHelpResult | null {
  if (!frame.functionId) return null;
  if (!parts) return null;

  const signature = getLocalizedFunctionSignature(
    frame.functionId,
    options.locale,
    options.functionLanguage,
    options,
  );
  if (!signature) return null;

  const argumentBounds = resolveArgumentBounds(
    parts.expression,
    tokens,
    frame.openTokenIndex,
    frame.argumentIndex,
    frame.argumentStart,
  );

  return {
    functionId: frame.functionId,
    sourceName: frame.sourceName,
    argumentIndex: frame.argumentIndex,
    argumentStart: parts.prefixIndex + 1 + argumentBounds.start,
    argumentEnd: parts.prefixIndex + 1 + argumentBounds.end,
    activeParameterIndex: resolveLocalizedFunctionSignatureParameterIndex(
      frame.functionId,
      frame.argumentIndex,
      options,
    ),
    signature,
  };
}

function createFrame(
  previousToken: Token | undefined,
  openTokenIndex: number,
  argumentStart: number,
  options: FormulaFunctionResolutionOptions = {},
): Frame {
  if (previousToken?.type === TokenType.Identifier) {
    return {
      kind: "function",
      functionId: resolveFunctionDefinition(previousToken.value, options)?.id ?? null,
      sourceName: previousToken.value,
      argumentIndex: 0,
      argumentStart,
      openTokenIndex,
    };
  }

  return { kind: "group" };
}

function trimArgumentBounds(
  expression: string,
  start: number,
  end: number,
): { start: number; end: number } {
  let nextStart = start;
  let nextEnd = end;

  while (nextStart < nextEnd && /\s/u.test(expression[nextStart] ?? "")) {
    nextStart += 1;
  }
  while (nextEnd > nextStart && /\s/u.test(expression[nextEnd - 1] ?? "")) {
    nextEnd -= 1;
  }

  return { start: nextStart, end: nextEnd };
}

function resolveArgumentBounds(
  expression: string,
  tokens: Token[],
  openTokenIndex: number,
  argumentIndex: number,
  fallbackStart: number,
): { start: number; end: number } {
  let nestingDepth = 0;
  let currentArgumentIndex = 0;
  let currentArgumentStart = tokens[openTokenIndex]?.position !== undefined
    ? tokens[openTokenIndex]!.position + 1
    : fallbackStart;

  for (let index = openTokenIndex + 1; index < tokens.length; index += 1) {
    const token = tokens[index]!;

    if (
      nestingDepth === 0
      && currentArgumentIndex === argumentIndex
      && (
        token.type === TokenType.Comma
        || token.type === TokenType.RParen
        || token.type === TokenType.EOF
      )
    ) {
      return trimArgumentBounds(expression, currentArgumentStart, token.position);
    }

    switch (token.type) {
      case TokenType.LParen:
      case TokenType.LBrace:
        nestingDepth += 1;
        break;
      case TokenType.RParen:
      case TokenType.RBrace:
        if (nestingDepth > 0) {
          nestingDepth -= 1;
        }
        break;
      case TokenType.Comma:
        if (nestingDepth === 0) {
          currentArgumentIndex += 1;
          currentArgumentStart = token.position + 1;
        }
        break;
      default:
        break;
    }
  }

  return trimArgumentBounds(expression, fallbackStart, expression.length);
}

export interface AppliedFormulaSignatureOption {
  value: string;
  cursor: number;
}

export function resolveFormulaSignatureOptionIndex(
  input: string,
  help: FormulaSignatureHelpResult,
  preferredIndex: number = -1,
): number | null {
  if (help.activeParameterIndex === null) return null;

  const options = help.signature.parameters[help.activeParameterIndex]?.options ?? [];
  if (options.length === 0) return null;

  if (preferredIndex >= 0) {
    return Math.min(preferredIndex, options.length - 1);
  }

  const currentValue = input.slice(help.argumentStart, help.argumentEnd).trim();
  const matchedIndex = options.findIndex((option) => option.value === currentValue);
  return matchedIndex >= 0 ? matchedIndex : 0;
}

export function applyFormulaSignatureOption(
  input: string,
  help: FormulaSignatureHelpResult,
  optionValue: string,
): AppliedFormulaSignatureOption {
  const before = input.slice(0, help.argumentStart);
  const after = input.slice(help.argumentEnd);
  const value = `${before}${optionValue}${after}`;

  return {
    value,
    cursor: before.length + optionValue.length,
  };
}

export function getFormulaSignatureHelp(
  input: string,
  cursor: number,
  options: FormulaDialectOptions & FormulaFunctionResolutionOptions = {},
): FormulaSignatureHelpResult | null {
  const parts = getFormulaInputParts(input);
  if (!parts) return null;
  if (cursor <= parts.prefixIndex || cursor > input.length) return null;

  const expressionCursor = cursor - (parts.prefixIndex + 1);

  let tokens: Token[];
  try {
    tokens = tokenize(parts.expression, options);
  } catch {
    return null;
  }

  const stack: Frame[] = [];
  let justClosedFunction: Extract<Frame, { kind: "function" }> | null = null;
  for (let index = 0; index < tokens.length; index += 1) {
    const token = tokens[index]!;
    if (token.type === TokenType.EOF || token.position >= expressionCursor) {
      break;
    }

    switch (token.type) {
      case TokenType.LParen:
        stack.push(createFrame(tokens[index - 1], index, token.position + 1, options));
        break;
      case TokenType.RParen: {
        const closedFrame = stack.pop();
        justClosedFunction =
          closedFrame?.kind === "function" && token.position === expressionCursor - 1
            ? closedFrame
            : null;
        break;
      }
      case TokenType.LBrace:
        stack.push({ kind: "array" });
        break;
      case TokenType.RBrace:
        stack.pop();
        break;
      case TokenType.Comma:
        {
          const activeFrame = stack[stack.length - 1];
          if (activeFrame?.kind === "function") {
            activeFrame.argumentIndex += 1;
            activeFrame.argumentStart = token.position + 1;
          }
        }
        break;
      default:
        break;
    }
  }

  for (let index = stack.length - 1; index >= 0; index -= 1) {
    const frame = stack[index];
    if (frame?.kind !== "function" || !frame.functionId) continue;

    return buildSignatureHelpResult(frame, parts, tokens, options);
  }

  return justClosedFunction
    ? buildSignatureHelpResult(justClosedFunction, parts, tokens, options)
    : null;
}
