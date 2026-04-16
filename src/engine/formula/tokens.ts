export enum TokenType {
  Number,
  String,
  Boolean,
  Error,
  CellRef,
  Identifier,
  Plus,
  Minus,
  Star,
  Slash,
  Caret,
  Percent,
  Ampersand,
  GT,
  LT,
  GTE,
  LTE,
  EQ,
  NEQ,
  LParen,
  RParen,
  Comma,
  Colon,
  Exclamation,
  EOF,
}

export interface Token {
  type: TokenType;
  value: string;
  position: number;
}
