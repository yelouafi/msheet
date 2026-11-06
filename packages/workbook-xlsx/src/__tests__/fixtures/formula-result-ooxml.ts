import {createOoxmlPackage, escapeXmlText, writeOoxmlArchive} from "@msheet/ooxml";

const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/** Hand-built caches: a writer that requests recalculation would hide the comparison. */
export async function formulaResultFixture(sheets: readonly {name: string; cells: string; afterSheetData?: string}[], options: {
  calcPr?: string; externalLink?: boolean; definedNames?: string; date1904?: boolean; dynamicArrays?: boolean;
} = {}) {
  const parts: [string, Uint8Array][] = [];
  const add = (name: string, xml: string) => parts.push([name, new TextEncoder().encode(xml)]);
  add("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${options.dynamicArrays ? `<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>` : ""}${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`);
  add("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="workbook" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  add("xl/workbook.xml", `<workbook xmlns="${ns}" xmlns:r="${rel}"><workbookPr date1904="${options.date1904 ? 1 : 0}"/><sheets>${sheets.map((sheet, i) => `<sheet name="${sheet.name}" sheetId="${i + 1}" r:id="sheet${i + 1}"/>`).join("")}</sheets>${options.definedNames ? `<definedNames>${options.definedNames}</definedNames>` : ""}<calcPr ${options.calcPr ?? ""}/></workbook>`);
  add("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>${sheets.map((_, i) => `<Relationship Id="sheet${i + 1}" Type="${rel}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}${options.dynamicArrays ? `<Relationship Id="metadata" Type="${rel}/sheetMetadata" Target="metadata.xml"/>` : ""}${options.externalLink ? `<Relationship Id="external" Type="${rel}/externalLink" Target="externalLinks/externalLink1.xml"/>` : ""}</Relationships>`);
  add("xl/styles.xml", `<styleSheet xmlns="${ns}"><fonts count="1"><font/></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>`);
  sheets.forEach((sheet, i) => add(`xl/worksheets/sheet${i + 1}.xml`, `<worksheet xmlns="${ns}"><sheetData>${sheet.cells}</sheetData>${sheet.afterSheetData ?? ""}</worksheet>`));
  if (options.dynamicArrays) add("xl/metadata.xml", `<metadata xmlns="${ns}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`);
  if (options.externalLink) add("xl/externalLinks/externalLink1.xml", `<externalLink xmlns="${ns}"/>`);
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

export function formulaCell(address: string, expression: string, cached?: string, attributes = "", formulaAttributes = "") {
  return `<c r="${address}" ${attributes}><f ${formulaAttributes}>${escapeXmlText(expression)}</f>${cached === undefined ? "" : `<v>${escapeXmlText(cached)}</v>`}</c>`;
}
export const legacyResultCells = `<row r="1"><c r="B1"><v>1</v></c>${formulaCell("D1", "SUM(B1:B5)", "15")}</row><row r="2"><c r="B2"><v>2</v></c></row><row r="3"><c r="B3"><v>3</v></c></row><row r="4"><c r="B4"><v>4</v></c>${formulaCell("C4", "SUM(IF(B1:B5>2,B1:B5))", "15")}</row><row r="5"><c r="B5"><v>5</v></c></row><row r="12">${formulaCell("C12", "SUM(B1:B5*2)", "#VALUE!", 't="e"')}</row><row r="13">${formulaCell("C13", "MAX(ABS(B1:B5))", "#VALUE!", 't="e"')}</row>`;
