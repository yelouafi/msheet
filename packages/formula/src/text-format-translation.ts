import {getDisplayFormatSectionKind} from './display-format-compiler';
import {parseDisplayFormat, tokenizeDisplayFormat} from './display-format-parser';

export type TextFormatTranslation = {valid: true; format: string} | {valid: false};
const cache = new Map<string, TextFormatTranslation>();
const isSpace = (text: string) => /^[ \u00a0\u202f]$/.test(text);

/** TEXT reads regional syntax; persisted cell formats remain canonical. */
export function translateTextFormat(format: string, separators: {
  decimalSeparator: string; thousandsSeparator: string;
}): TextFormatTranslation {
  const {decimalSeparator, thousandsSeparator} = separators;
  const key = JSON.stringify([format, decimalSeparator, thousandsSeparator]);
  const cached = cache.get(key);
  if (cached) return cached;
  const result = translate();
  if (format.length <= 4096) {
    if (cache.size >= 128) cache.delete(cache.keys().next().value!);
    cache.set(key, result);
  }
  return result;

  function translate(): TextFormatTranslation {
    if (decimalSeparator === "." && thousandsSeparator === ",") return {valid: true, format};
    const sections: string[] = [];
    for (const section of parseDisplayFormat(format).sections) {
      const kind = getDisplayFormatSectionKind(section);
      const tokens = tokenizeDisplayFormat(section.raw);
      let output = '';
      for (let index = 0; index < tokens.length; index++) {
        const token = tokens[index];
        const raw = token.raw;
        if (token.kind === 'bracket') {
          const condition = raw.match(/^\[(>=|<=|>|<|=)\s*(.+)\]$/);
          if (condition) {
            const numeric = condition[2].replace(decimalSeparator, '.');
            if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(numeric)
              || (decimalSeparator !== '.' && condition[2].includes('.'))) return {valid: false};
            output += `[${condition[1]}${numeric}]`;
          } else output += raw;
          continue;
        }
        if (!['number', 'literal'].includes(token.kind)) {output += raw; continue;}
        if (kind === 'date-time' || kind === 'duration') {
          const previous = tokens[index - 1];
          const afterSeconds = previous && (/^s+$/i.test(previous.raw) || /^\[ss?\]$/i.test(previous.raw));
          if (afterSeconds && (raw === decimalSeparator || raw === '.') && tokens[index + 1]?.raw === '0') {
            if (raw !== decimalSeparator) return {valid: false};
            output += '.';
          } else output += raw === '.' || raw === ',' ? `\\${raw}` : raw;
        } else if (kind === 'number') {
          if (raw === decimalSeparator) output += '.';
          else if (isSpace(thousandsSeparator) && isSpace(raw)) {
            const betweenDigits = /^[0#?]$/.test(tokens[index - 1]?.raw ?? '')
              && /^[0#?]$/.test(tokens[index + 1]?.raw ?? '');
            output += betweenDigits ? ',' : raw;
          } else if (thousandsSeparator && raw === thousandsSeparator) output += ',';
          else output += raw === '.' || raw === ',' ? `\\${raw}` : raw;
        } else output += raw;
      }
      sections.push(output);
    }
    return {valid: true, format: sections.join(';')};
  }
}
