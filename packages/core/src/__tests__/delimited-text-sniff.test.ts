import { describe, expect, it } from "vitest";
import { parseDelimitedText, sniffDelimiter } from "../delimited-text";

describe("sniffDelimiter", () => {
  it.each([
    ["comma", "Name,Qty,Price\nTea,2,3.5\nCoffee,1,4\n", ","],
    ["semicolon", "Name;Qty\nTea;2\nCoffee;1", ";"],
    ["tab", "Name\tQty\r\nTea\t2\r\nCoffee\t1\r\n", "\t"],
    ["pipe", "Name|Qty\nTea|2\nCoffee|1", "|"],
  ] as const)("detects %s", (_name, text, delimiter) => {
    expect(sniffDelimiter(text)).toBe(delimiter);
  });

  it("chooses the semicolon for French decimal commas, even when the comma count is also consistent", () => {
    expect(sniffDelimiter("1,5;2,5")).toBe(";");
    expect(sniffDelimiter("Prix;Taux\n1,5;2,5\n3,25;4,75")).toBe(";");
    // Ragged decimal commas: only the semicolon splits every record alike.
    expect(sniffDelimiter("1,5;2\n3;4,75\n5;6")).toBe(";");
  });

  it("decides by consistent field count, not by how often a character appears", () => {
    // Commas are the most frequent character, but only the semicolon splits every record into the same number of fields.
    expect(sniffDelimiter("a,b,c,d;e\nf;g,h\ni,j;k")).toBe(";");
    // Prose semicolons in one record do not beat a consistent comma.
    expect(sniffDelimiter("Name,Note\nAda,hi; there\nBob,ok\nCy,fine")).toBe(",");
  });

  it("ignores delimiters inside quoted fields, including escaped quotes and quoted line breaks", () => {
    expect(sniffDelimiter('Name,Note\n"Ada","a;b;c"\n"Bob","x"')).toBe(",");
    // Unquoted, every record would split alike on the semicolon, which outranks the comma.
    expect(sniffDelimiter('a,"x;y"\nb,"z;w"')).toBe(",");
    expect(sniffDelimiter('Name;Note\n"Ada";"1,2,3"\n"Bob";"say ""a,b"""\n"Cy";"line 1\nline, 2"')).toBe(";");
  });

  it("returns null when no candidate splits the sample, and ignores blank records", () => {
    expect(sniffDelimiter("")).toBeNull();
    expect(sniffDelimiter("Name\nTea\nCoffee")).toBeNull();
    expect(sniffDelimiter("a;b\n\n\nc;d\n")).toBe(";");
  });

  it("counts records holding only delimiters: a record is blank only when it is empty", () => {
    expect(sniffDelimiter(";;\n;;")).toBe(";");
    expect(sniffDelimiter("\t\t\n\t\t\n")).toBe("\t");
    // Mixed with populated rows, the empty-field records keep the semicolon consistent.
    expect(sniffDelimiter("a;b;c\n;;\nd;e;f\n;;")).toBe(";");
    // Skipping them would leave only the populated record, which the comma splits.
    expect(sniffDelimiter("a,b\n;;\n;;\n;;")).toBe(";");
  });

  it("applies the default 65,536-character sample bound without explicit limits", () => {
    expect(sniffDelimiter("x".repeat(65_536) + ";y")).toBeNull();
    expect(sniffDelimiter("x".repeat(65_534) + ";y")).toBe(";");
  });

  it("samples a bounded number of records and characters, dropping a record cut by the bound", () => {
    const head = Array.from({length: 20}, (_, row) => `${row};x`).join("\n");
    // Records past the first 20 would make the semicolon inconsistent and the comma consistent.
    const tail = Array.from({length: 40}, (_, row) => `${row},a,b`).join("\n");
    expect(sniffDelimiter(`${head}\n${tail}`)).toBe(";");
    expect(sniffDelimiter(`${head}\n${tail}`, 100)).toBe(",");
    // The length bound cuts the third record to "e": it is dropped, leaving one 2-field record per candidate (a tie the
    // semicolon wins). Unbounded, the comma's 4-field record decides.
    expect(sniffDelimiter("a;b\nc,d\ne,f,g,h", 20, 9)).toBe(";");
    expect(sniffDelimiter("a;b\nc,d\ne,f,g,h")).toBe(",");
  });

  it("leaves parseDelimitedText to the caller's explicit delimiter (clipboard and TSV callers are unaffected)", () => {
    expect(parseDelimitedText("1,5;2,5\n3;4", {delimiter: ","})).toEqual([["1", "5;2", "5"], ["3;4"]]);
    expect(parseDelimitedText("a;b|c\td\ne,f\tg", {delimiter: "\t"})).toEqual([["a;b|c", "d"], ["e,f", "g"]]);
  });
});
