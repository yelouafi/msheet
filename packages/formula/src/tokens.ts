export enum TokenType {
  Number,
  String,
  Boolean,
  Error,
  CellRef,
  Identifier,
  StructuredReference,
  Plus,
  Minus,
  Star,
  Slash,
  Caret,
  Percent,
  Hash,
  At,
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
  /** Opening brace for array-constant literals: `{` */
  LBrace,
  /** Closing brace for array-constant literals: `}` */
  RBrace,
  /**
   * Semicolon used as the row separator inside array-constant literals.
   * When the formula dialect uses `;` as its argument separator, that character
   * is still emitted as `Comma`; only a `;` that is NOT the dialect's argument
   * separator is emitted as `Semicolon`.
   */
  Semicolon,
  EOF,
  /** Whole-column reference such as `A:A` or `$A:$C` (appended: enum ranges stay stable). */
  ColumnRange,
  /** Whole-row reference such as `1:1` or `$2:$5`. */
  RowRange,
}

export interface Token {
  type: TokenType;
  value: string;
  position: number;
  /** Source width when decoding quotes changes the identifier's value width. */
  sourceLength?: number;
}
