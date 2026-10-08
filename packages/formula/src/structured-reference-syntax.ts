/** Apostrophe escapes in structured-reference column labels. Keep lexical
 * scanning, parsed names and rewritten names on the same character contract. */
export function isStructuredReferenceEscape(input: string, index: number): boolean {
  return input[index] === "'" && index + 1 < input.length && "'[]#@".includes(input[index + 1]);
}

export function decodeStructuredReferenceColumn(input: string): string {
  let result = "";
  for (let index = 0; index < input.length; index++) {
    if (isStructuredReferenceEscape(input, index)) index++;
    result += input[index];
  }
  return result;
}

export function encodeStructuredReferenceColumn(input: string): string {
  let result = "";
  for (const character of input) result += "'[]#@".includes(character) ? `\'${character}` : character;
  return result;
}
