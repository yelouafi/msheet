import type { CellRef } from "@msheet/core/types";
import type { ErrorType } from "@msheet/core/errors";

/** Source location in the formula string */
export interface Span {
  start: number;
  end: number;
}

export interface NumberLiteral {
  type: "number";
  literal: string;
  span: Span;
}

export interface StringLiteral {
  type: "string";
  value: string;
  span: Span;
}

export interface BooleanLiteral {
  type: "boolean";
  value: boolean;
  span: Span;
}

export interface ErrorLiteral {
  type: "error";
  errorType: ErrorType;
  span: Span;
}

export interface OmittedArgumentNode {
  type: "omitted";
  span: Span;
}

export interface NameNode {
  type: "name";
  name: string;
  /** Worksheet or workbook qualifier written before `!`. */
  qualifier?: string;
  span: Span;
}

export interface CellRefNode {
  type: "cellRef";
  ref: CellRef;
  span: Span;
}

export interface RangeNode {
  type: "range";
  start: CellRef;
  end: CellRef;
  span: Span;
}

export interface ReferenceRangeNode {
  type: "referenceRange";
  start: ASTNode;
  end: ASTNode;
  span: Span;
}

export type StructuredReferenceArea = "all" | "data" | "headers" | "totals" | "thisRow";

export interface StructuredReferenceNode {
  type: "structuredReference";
  tableName?: string;
  area?: StructuredReferenceArea;
  columns: string[];
  span: Span;
}

export interface BinaryOpNode {
  type: "binaryOp";
  op: "+" | "-" | "*" | "/" | "^" | "&" | ">" | "<" | ">=" | "<=" | "=" | "<>";
  left: ASTNode;
  right: ASTNode;
  span: Span;
}

export interface UnaryOpNode {
  type: "unaryOp";
  op: "+" | "-" | "@";
  operand: ASTNode;
  span: Span;
}

export interface PostfixOpNode {
  type: "postfixOp";
  op: "%" | "#";
  operand: ASTNode;
  span: Span;
}

export interface FunctionCallNode {
  type: "functionCall";
  functionId: string | null;
  sourceName: string;
  args: ASTNode[];
  span: Span;
}

export interface CallExpressionNode {
  type: "call";
  callee: ASTNode;
  args: ASTNode[];
  span: Span;
}

/**
 * An Excel-style inline array constant such as `{1,2;3,4}`.
 * Commas separate columns within a row; semicolons separate rows.
 * Elements are restricted to literals and unary-sign-prefixed numbers.
 */
export interface ArrayConstantNode {
  type: "arrayConstant";
  /** rows[r][c] is the element at row r, column c */
  rows: ASTNode[][];
  span: Span;
}

/** A nonadjacent reference union such as `A1:A3,C1:C3`. */
export interface UnionNode {
  type: "union";
  areas: ASTNode[];
  span: Span;
}

export type ASTNode =
  | NumberLiteral
  | StringLiteral
  | BooleanLiteral
  | ErrorLiteral
  | OmittedArgumentNode
  | NameNode
  | CellRefNode
  | RangeNode
  | ReferenceRangeNode
  | StructuredReferenceNode
  | BinaryOpNode
  | UnaryOpNode
  | PostfixOpNode
  | FunctionCallNode
  | CallExpressionNode
  | ArrayConstantNode
  | UnionNode;
