import {parseSpreadsheetMlColor} from "./spreadsheetml-styles";
import {XlsxWorkbookFormatError} from "./xlsx-workbook";
import type {XmlToken, XmlStartElementToken} from "@msheet/ooxml";
import type {XlsxCoreTextRun, XlsxCoreTextRunFontRecord} from "./xlsx-core-records";
import {readXstringAttribute, readXstringText} from "./spreadsheetml-xstring";
import {readSpreadsheetMlStyleColor, type SpreadsheetMlTheme, type SpreadsheetMlThemeWarningSink} from "./spreadsheetml-theme";

const namespaces = new Set(["http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main"]);
const attribute = readXstringAttribute;

/** Use the cell-font parser, retaining the rich-text boundary's leniency. */
function runColor(token: XmlStartElementToken, theme: SpreadsheetMlTheme | undefined, indexed: readonly (string | undefined)[], warnings: SpreadsheetMlThemeWarningSink) {
  try {
    return readSpreadsheetMlStyleColor(parseSpreadsheetMlColor(token), theme, indexed, warnings);
  } catch (error) {
    if (error instanceof XlsxWorkbookFormatError && error.code === "invalid-file") return undefined;
    throw error;
  }
}

type MutableFont = {-readonly [K in keyof XlsxCoreTextRunFontRecord]: XlsxCoreTextRunFontRecord[K]};
/** One streaming builder for si and is. Each t is decoded before joining. */
export class SpreadsheetMlTextBuilder {
  private readonly stack: string[] = [];
  private readonly runs: XlsxCoreTextRun[] = [];
  private run: {text: string; font?: MutableFont} | undefined;
  private sawRun = false;
  private captured: string | undefined;
  private value = "";

  constructor(private readonly theme: SpreadsheetMlTheme | undefined, private readonly indexed: readonly (string | undefined)[], private readonly warnings: SpreadsheetMlThemeWarningSink) {}

  consume(token: XmlToken): void {
    if (token.type === "text" || token.type === "cdata") {
      if (this.captured !== undefined) this.captured += token.value;
    } else if (token.type === "start-element") {
      const name = namespaces.has(token.name.namespaceUri ?? "") ? token.name.localName : "";
      const parent = this.stack[this.stack.length - 1];
      if (name === "r" && this.stack.length === 1) { this.sawRun = true; this.run = {text: ""}; }
      else if (name === "rPr" && this.stack.length === 2 && parent === "r" && this.run) this.run.font = {};
      else if (this.stack.length === 3 && parent === "rPr" && this.run?.font) this.readFont(token, name, this.run.font);
      else if (name === "t" && (this.stack.length === 1 || this.stack.length === 2 && parent === "r")) this.captured = "";
      this.stack.push(name);
    } else if (token.type === "end-element") {
      const name = this.stack.pop();
      if (name === "t" && this.captured !== undefined) {
        const text = readXstringText({localName: "t", namespaceUri: token.name.namespaceUri}, this.captured);
        this.value += text;
        if (this.run) this.run.text += text;
        else if (text) this.runs.push({text});
        this.captured = undefined;
      } else if (name === "r" && this.run) {
        if (this.run.text) this.runs.push(this.run);
        this.run = undefined;
      }
    }
  }

  result(): {text: string; runs?: readonly XlsxCoreTextRun[]} {
    return {text: this.value, ...(this.sawRun && this.runs.length ? {runs: this.runs} : {})};
  }

  private readFont(token: XmlStartElementToken, name: string, font: MutableFont): void {
    const value = attribute(token, "val");
    const booleanKeys = {b: "bold", i: "italic", strike: "strikethrough", outline: "outline", shadow: "shadow", condense: "condense", extend: "extend"} as const;
    const booleanKey = booleanKeys[name as keyof typeof booleanKeys];
    if (booleanKey) {
      if (value === undefined || value === "1" || value === "true") font[booleanKey] = true;
      else if (value === "0" || value === "false") font[booleanKey] = false;
    } else if (name === "u") {
      if (value === undefined || value === "single") font.underline = "single";
      else if (value === "double" || value === "singleAccounting" || value === "doubleAccounting" || value === "none") font.underline = value;
    } else if (name === "vertAlign") {
      if (value === "superscript" || value === "subscript" || value === "baseline") font.vertAlign = value;
    } else if (name === "sz") {
      const size = Number(value);
      if (Number.isFinite(size) && size > 0) font.size = size;
    } else if (name === "rFont" && value !== undefined) font.family = value;
    else if (name === "color") {
      const color = runColor(token, this.theme, this.indexed, this.warnings);
      if (color !== undefined) font.color = color;
    }
  }
}
