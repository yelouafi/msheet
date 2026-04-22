import type { FormulaDialectOptions } from "./dialect";
import {
  getLocalizedFunctionSignature,
  resolveLocalizedFunctionSignatureParameterIndex,
  type LocalizedFormulaFunctionSignature,
} from "./function-signatures";
import { resolveFunctionDefinition } from "./functions";
import { getFormulaInputParts } from "./input";
import { tokenize } from "./tokenizer";
import { TokenType, type Token } from "./tokens";

type Frame =
  | { kind: "group" }
  | { kind: "array" }
  | {
      kind: "function";
      functionId: string | null;
      sourceName: string;
      argumentIndex: number;
    };

export interface FormulaSignatureHelpResult {
  functionId: string;
  sourceName: string;
  argumentIndex: number;
  activeParameterIndex: number | null;
  signature: LocalizedFormulaFunctionSignature;
}

function buildSignatureHelpResult(
  frame: Extract<Frame, { kind: "function" }>,
  options: Pick<FormulaDialectOptions, "locale" | "functionLanguage">,
): FormulaSignatureHelpResult | null {
  if (!frame.functionId) return null;

  const signature = getLocalizedFunctionSignature(
    frame.functionId,
    options.locale,
    options.functionLanguage,
  );
  if (!signature) return null;

  return {
    functionId: frame.functionId,
    sourceName: frame.sourceName,
    argumentIndex: frame.argumentIndex,
    activeParameterIndex: resolveLocalizedFunctionSignatureParameterIndex(
      frame.functionId,
      frame.argumentIndex,
    ),
    signature,
  };
}

function createFrame(
  previousToken: Token | undefined,
): Frame {
  if (previousToken?.type === TokenType.Identifier) {
    return {
      kind: "function",
      functionId: resolveFunctionDefinition(previousToken.value)?.id ?? null,
      sourceName: previousToken.value,
      argumentIndex: 0,
    };
  }

  return { kind: "group" };
}

export function getFormulaSignatureHelp(
  input: string,
  cursor: number,
  options: FormulaDialectOptions = {},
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
        stack.push(createFrame(tokens[index - 1]));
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

    return buildSignatureHelpResult(frame, options);
  }

  return justClosedFunction
    ? buildSignatureHelpResult(justClosedFunction, options)
    : null;
}
