import {normalizeWorkbookRegionalSettings, type WorkbookSettings} from "@msheet/workbook-runtime";
import {readFile} from "node:fs/promises";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {compareXlsxCachedResults} from "../external-tests/xlsx-cached-diff";

const usage = "Usage: bun packages/workbook-xlsx/scripts/xlsx-cached-diff.ts <file.xlsx> [--json] [--samples N] [--locale LOCALE] [--decimal SEP] [--thousands SEP] [--date-order browser|mdy|dmy|ymd] [--currency SYMBOL]";

async function main(args: string[]) {
  const file = args.shift();
  if (!file || file.startsWith("--")) throw new Error(usage);
  let json = false, sampleLimit = 5;
  const importSettings: Omit<Partial<WorkbookSettings>, "workbookName"> = {};
  const flags = {"--locale": "locale", "--decimal": "decimalSeparator", "--thousands": "thousandsSeparator",
    "--date-order": "dateOrderPreference", "--currency": "currencySymbol"} as const;
  while (args.length) {
    const arg = args.shift();
    if (arg === "--json") json = true;
    else if (arg === "--samples") {
      const value = args.shift();
      if (value === undefined || !/^\d+$/.test(value) || !Number.isSafeInteger(Number(value))) throw new Error(usage);
      sampleLimit = Number(value);
    } else if (arg && Object.hasOwn(flags, arg)) {
      const value = args.shift();
      if (value === undefined || value.startsWith("--")) throw new Error(usage);
      Object.assign(importSettings, {[flags[arg as keyof typeof flags]]: value});
    } else throw new Error(usage);
  }
  try {normalizeWorkbookRegionalSettings(importSettings);} catch {throw new Error(usage);}
  const report = await compareXlsxCachedResults(await readFile(file), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, sampleLimit, importSettings});
  if (json) {console.log(JSON.stringify(report, null, 2)); return;}
  console.log(`Regional settings: ${JSON.stringify(report.importSettings)}`);
  console.log(`Formula cells: ${report.totalFormulaCells}; compared: ${report.compared}; skipped: ${Object.values(report.skipped).reduce((sum, count) => sum + count, 0)}; differing: ${report.differing}`);
  for (const [reason, count] of Object.entries(report.skipped)) console.log(`Skipped ${reason}: ${count}`);
  for (const [category, {count, samples}] of Object.entries(report.byCategory)) {
    console.log(`${category}: ${count}`);
    for (const sample of samples) console.log(`  ${JSON.stringify(sample.sheet)}!${sample.cell} ${JSON.stringify(sample.formula)} Excel=${JSON.stringify(sample.excel)} msheet=${JSON.stringify(sample.msheet)}`);
  }
}

try {await main(process.argv.slice(2));}
catch (error) {
  // Decoder/runtime errors can contain private workbook text; do not echo them.
  console.log(error instanceof Error && error.message === usage ? usage : `Unable to compare workbook. Check the input file and arguments.\n${usage}`);
  process.exitCode = 1;
}
