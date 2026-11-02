import {expect, it} from 'vitest';
import {parse} from '../../parser';
import {tokenize} from '../../tokenizer';
import {TokenType} from '../../tokens';

it('tokenizes @ separately from quoted data and structured current-row references', () => {
  expect(tokenize(`@'At@Sheet'!A1&"@"&Sales[@Amount]`).map(token => [TokenType[token.type], token.value])).toEqual([
    ['At', '@'], ['Identifier', 'At@Sheet'], ['Exclamation', '!'], ['CellRef', 'A1'], ['Ampersand', '&'],
    ['String', '@'], ['Ampersand', '&'], ['Identifier', 'Sales'], ['StructuredReference', '[@Amount]'], ['EOF', ''],
  ]);
});
it('uses Excel unary precedence while retaining reference endpoints and source spans', () => {
  const ast = parse(tokenize('-@A1#%+@-A1:A3^2'));
  expect(ast).toMatchObject({type: 'binaryOp', op: '+',
    left: {type: 'postfixOp', op: '%', operand: {type: 'unaryOp', op: '-', operand: {type: 'unaryOp', op: '@', operand: {type: 'postfixOp', op: '#'}}}},
    right: {type: 'binaryOp', op: '^', left: {type: 'unaryOp', op: '@', operand: {type: 'unaryOp', op: '-', operand: {type: 'range'}}}},
  });
  expect(parse(tokenize('@A1#:A3'))).toMatchObject({type: 'unaryOp', op: '@', span: {start: 0, end: 7}, operand: {type: 'referenceRange'}});
  expect(parse(tokenize('@@A1:A3'))).toMatchObject({type: 'unaryOp', op: '@', operand: {type: 'unaryOp', op: '@'}});
  expect(parse(tokenize('@A:A'))).toMatchObject({type: 'unaryOp', op: '@', operand: {type: 'range', start: {row: 0, col: 0}, end: {row: 1048575, col: 0}}});
  expect(() => parse(tokenize('@'))).toThrow();
});
