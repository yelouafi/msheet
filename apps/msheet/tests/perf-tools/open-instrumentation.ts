import ts from "typescript";
import type {Plugin} from "vite";
import {installOpenBenchmark} from "./open-probe";

// Build-time instrumentation only. No hooks, counters or new exports in runtime.
export const openPhaseFunctions = [
  ["workbook-runtime/src/prepare-workbook-document.ts", "planWorkbookDocument", "documentPreparation"],
  ["workbook-runtime/src/prepare-workbook-import.ts", "planWorkbookImport", "importPreparation"],
  ["workbook-runtime/src/decode-document-authored.ts", "planDecodeDocumentAuthored", "decodeAuthored"],
  ["workbook-runtime/src/reconstruct-document-results.ts", "planReconstructDocumentResults", "reconstructResults"],
  ["workbook-runtime/src/prepare-document-formula-calculation.ts", "planDocumentFormulaCalculation", "formulaCalculation"],
  ["workbook-runtime/src/prepare-workbook-candidate.ts", "planWorkbookCandidate", "pivotsAndFilters"],
  ["workbook-runtime/src/export-workbook-document.ts", "planExportWorkbookDocument", "exportDocument"],
  ["workbook-runtime/src/validate-workbook-document.ts", "validateWorkbookDocument", "validation"],
  ["msheet-format/src/native-compression.ts", "gunzipNativeBytes", "gunzip"],
  ["msheet-format/src/native-document-v5.ts", "decodeNativeDocumentV5", "decodeNative"],
  ["msheet-format/src/export-runtime-msheet.ts", "encodeRuntimeMsheetFile", "serializeAndGzip"],
  ["msheet-format/src/export-runtime-msheet.ts", "encodeRuntimeMsheetReader", "serializeAndGzip"],
  ["workbook-xlsx/src/runtime-xlsx-import.ts", "prepareRuntimeXlsxWorkbook", "xlsxImport"],
  ["workbook-xlsx/src/xlsx-codec.ts", "planMapDecodedXlsxWorkbook", "mapDecodedXlsxWorkbook"],
  ["workbook-xlsx/src/runtime-xlsx-formulas.ts", "planMapRuntimeXlsxFormulas", "mapRuntimeXlsxFormulas"],
  ["workbook-xlsx/src/runtime-xlsx-formula-results.ts", "compareFormulaResults", "compareFormulaResults"],
] as const;

function replaceOnce(source: string, anchor: string, replacement: string) {
  if (source.split(anchor).length !== 2) throw Error(`Missing or repeated open benchmark anchor: ${anchor}`);
  return source.replace(anchor, replacement);
}

export function instrumentOpenSource(source: string, id: string): string | undefined {
  id = id.replaceAll("\\", "/").split("?")[0]!;
  const targets = openPhaseFunctions.filter(([suffix]) => id.endsWith(`/packages/${suffix}`));
  if (targets.length) {
    const ast = ts.createSourceFile(id, source, ts.ScriptTarget.Latest, true);
    const edits: {position: number; text: string}[] = [];
    for (const [, name, phase] of targets) {
      const declaration = ast.statements.find(node => ts.isFunctionDeclaration(node) && node.name?.text === name);
      if (!declaration || !ts.isFunctionDeclaration(declaration) || !declaration.body)
        throw Error(`Missing open benchmark function: ${name}`);
      edits.push({position: declaration.body.getStart(ast) + 1, text:
        `\nconst __openSpan = globalThis.__msheetOpenBench.begin(${JSON.stringify(phase)}); try {\n`});
      edits.push({position: declaration.body.end - 1, text:
        `\n} finally {globalThis.__msheetOpenBench.end(__openSpan);}\n`});
      // An async return can hand back a pending compression promise. Await it
      // in the bench build so finally marks settlement, not promise creation.
      if (declaration.modifiers?.some(modifier => modifier.kind === ts.SyntaxKind.AsyncKeyword)) {
        const awaitReturns = (node: ts.Node) => {
          if (ts.isFunctionLike(node)) return;
          if (ts.isReturnStatement(node) && node.expression && !ts.isAwaitExpression(node.expression)) {
            edits.push({position: node.expression.getStart(ast), text: "await ("});
            edits.push({position: node.expression.end, text: ")"});
          }
          ts.forEachChild(node, awaitReturns);
        };
        awaitReturns(declaration.body);
      }
    }
    for (const edit of edits.sort((a, b) => b.position - a.position))
      source = source.slice(0, edit.position) + edit.text + source.slice(edit.position);
  }
  if (id.endsWith("/packages/msheet-format/src/runtime-msheet-adapter.ts")) {
    source = replaceOnce(source, 'try {envelope = JSON.parse(new TextDecoder("utf-8", {fatal: true}).decode(json));}',
      'try {const span = globalThis.__msheetOpenBench.begin("parseNativeJson"); try {envelope = JSON.parse(new TextDecoder("utf-8", {fatal: true}).decode(json));} finally {globalThis.__msheetOpenBench.end(span);}}');
    return source;
  }
  if (id.endsWith("/packages/workbook-xlsx/src/runtime-xlsx-import.ts")) {
    source = replaceOnce(source, "  const raw = await readXlsx(bytes, checkpoints);",
      '  const __xlsxRead = globalThis.__msheetOpenBench.begin("xlsxUnzipAndParse");\n  const raw = await readXlsx(bytes, checkpoints);\n  globalThis.__msheetOpenBench.end(__xlsxRead);');
  }
  if (id.endsWith("/apps/msheet/src/browser-persistence/workbook-library-host.ts")) {
    source = replaceOnce(source, "const record = staged = await repository.create(imported.bytes, imported.name, file.name, file, link);",
      'let record; const __create = globalThis.__msheetOpenBench.begin("repository.create"); try {record = staged = await repository.create(imported.bytes, imported.name, file.name, file, link);} finally {globalThis.__msheetOpenBench.end(__create);}');
    return source;
  }
  if (id.endsWith("/packages/workbook-runtime/src/features/calculation.ts")) {
    // Coarse existing boundaries, never a per-cell hook. These spans nest inside
    // formulaCalculation; timings are inclusive wall times, not additive CPU time.
    source = replaceOnce(source, "    const { order } = yield* planFormulaOrder({",
      '    const __evaluation = globalThis.__msheetOpenBench.begin("formulaOrderAndEvaluation");\n    const __ordering = globalThis.__msheetOpenBench.begin("formulaOrdering");\n    const { order } = yield* planFormulaOrder({');
    source = replaceOnce(source, "    // The restart calculates only its scope; everything else dirty keeps what the first run left.",
      '    globalThis.__msheetOpenBench.end(__ordering);\n    const __formulaEvaluation = globalThis.__msheetOpenBench.begin("formulaEvaluation");\n    // The restart calculates only its scope; everything else dirty keeps what the first run left.');
    source = replaceOnce(source, "    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {",
      '    globalThis.__msheetOpenBench.end(__formulaEvaluation);\n    globalThis.__msheetOpenBench.end(__evaluation);\n    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {');
    source = replaceOnce(source, "      yield* planPrepareCalculationMetadata(",
      '      const __dependencies = globalThis.__msheetOpenBench.begin("dependencyIndex");\n      yield* planPrepareCalculationMetadata(');
    source = replaceOnce(source, "      const readIndex = yield* readIndexEditor.planFinish();",
      "      const readIndex = yield* readIndexEditor.planFinish();\n      globalThis.__msheetOpenBench.end(__dependencies);");
    return source;
  }
  return targets.length ? source : undefined;
}

export function openBenchmarkPlugin(mode: string): Plugin | undefined {
  if (mode !== "open-bench") return undefined;
  return {name: "bench-only-open-instrumentation", enforce: "pre",
    transform(source, id) {return instrumentOpenSource(source, id);},
    transformIndexHtml: {order: "pre", handler() {return [{tag: "script", injectTo: "head-prepend",
      children: `(${installOpenBenchmark.toString()})();`}];}},
  };
}
