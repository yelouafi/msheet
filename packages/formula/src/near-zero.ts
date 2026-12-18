import type {ASTNode} from "./ast";

/** Parentheses widen the root span; parentheses on operands do not. */
export function cancelsAtFormulaRoot(ast: ASTNode): boolean {
  return ast.type === "binaryOp" && (ast.op === "+" || ast.op === "-")
    && ast.span.start === ast.left.span.start && ast.span.end === ast.right.span.end;
}

/** Excel cancellation uses strictly fewer than eight ulps of the larger
 * operand's binade. Zero operands and subnormal scales never cancel. */
export function snapNearZeroSum(a: number, b: number, result: number): number {
  if (a === 0 || b === 0 || result === 0) return result;
  const magnitude = Math.max(Math.abs(a), Math.abs(b));
  // The binade threshold is at most magnitude * 2^-49. Most arithmetic
  // cannot cancel, so reject it before finding the exact exponent.
  if (Math.abs(result) >= magnitude * 2 ** -49) return result;
  if (magnitude < 2 ** -1022) return result;
  let exponent = Math.floor(Math.log2(magnitude));
  // log2 rounds up immediately below some powers of two.
  if (2 ** exponent > magnitude) exponent--;
  return Math.abs(result) < 2 ** (exponent - 49) ? 0 : result;
}
