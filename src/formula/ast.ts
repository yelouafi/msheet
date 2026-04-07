import type { CellRef } from "../core/types";

/** Source location in the formula string */
export interface Span {
  start: number;
  end: number;
}

export interface NumberLiteral {
  type: "number";
  value: number;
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

export interface BinaryOpNode {
  type: "binaryOp";
  op: "+" | "-" | "*" | "/" | "&" | ">" | "<" | ">=" | "<=" | "=" | "<>";
  left: ASTNode;
  right: ASTNode;
  span: Span;
}

export interface UnaryOpNode {
  type: "unaryOp";
  op: "+" | "-";
  operand: ASTNode;
  span: Span;
}

export interface FunctionCallNode {
  type: "functionCall";
  name: string;
  args: ASTNode[];
  span: Span;
}

export type ASTNode =
  | NumberLiteral
  | StringLiteral
  | BooleanLiteral
  | CellRefNode
  | RangeNode
  | BinaryOpNode
  | UnaryOpNode
  | FunctionCallNode;
