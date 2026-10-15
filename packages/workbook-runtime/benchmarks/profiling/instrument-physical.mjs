import ts from 'typescript';

// Diagnostic build only. Coarse scopes use exclusive accounting in the runner.
export const physicalScopes = {
  'msheet-format/src/runtime-msheet-adapter.ts': {'#decode': 'nativeEnvelope'},
  'msheet-format/src/native-document-v3.ts': {decodeNativeDocumentV3: 'nativeRecords'},
  'workbook-runtime/src/decode-document-authored.ts': {decodeDocumentAuthored: 'authored'},
  'workbook-runtime/src/features/document-calculated-cells.ts': {prepareDocumentCalculatedCells: 'savedResults'},
  'workbook-runtime/src/features/document-formula-evaluations.ts': {decodeDocumentFormulaEvaluations: 'savedStamps'},
  'workbook-runtime/src/reconstruct-document-results.ts': {planReconstructDocumentResults: 'reconstruction'},
  'workbook-runtime/src/prepare-document-formula-calculation.ts': {planDocumentFormulaCalculation: 'formulaScan'},
  'workbook-runtime/src/features/formula-order.ts': {planFormulaOrder: 'ordering'},
  'workbook-runtime/src/prepare-workbook-candidate.ts': {planWorkbookCandidate: 'settlement'},
  'workbook-runtime/src/features/calculation.ts': {
    planCalculation: 'evaluation', planCompiledSheet: 'programs',
    planFinishedCalculatedCells: 'resultSeal', planPrepareCalculationMetadata: 'metadata',
    planFinishedDependencies: 'traceSeal',
  },
};

function replaceOnce(source, anchor, replacement) {
  if (source.split(anchor).length !== 2) throw Error(`Physical probe anchor changed: ${anchor}`);
  return source.replace(anchor, replacement);
}

function enterFunction(source, filename, name, text) {
  const tree = ts.createSourceFile(filename, source, ts.ScriptTarget.Latest, true);
  const matches = tree.statements.filter(node => ts.isFunctionDeclaration(node) && node.name?.text === name && node.body);
  if (matches.length !== 1) throw Error(`Physical probe function changed: ${name}`);
  const at = matches[0].body.getStart(tree) + 1;
  return source.slice(0, at) + '\n' + text + '\n' + source.slice(at);
}

export function instrumentPhysical(source, filename, census = false, copies = false) {
  const suffix = Object.keys(physicalScopes).find(key => filename.endsWith('/' + key));
  if (suffix) {
    const scopes = physicalScopes[suffix], found = new Set(), edits = [];
    const tree = ts.createSourceFile(filename, source, ts.ScriptTarget.Latest, true);
    function visit(node) {
      const name = node.name?.getText(tree);
      if ((ts.isFunctionDeclaration(node) || ts.isMethodDeclaration(node)) && scopes[name] && node.body) {
        if (found.has(name)) throw Error(`Duplicate physical scope: ${name}`);
        found.add(name);
        edits.push([node.body.getStart(tree) + 1, `\nconst __physicalFrame = globalThis.__physical.enter(${JSON.stringify(scopes[name])}); try {\n`]);
        edits.push([node.body.end - 1, '\n} finally {globalThis.__physical.leave(__physicalFrame);}\n']);
      }
      ts.forEachChild(node, visit);
    }
    visit(tree);
    for (const name of Object.keys(scopes)) if (!found.has(name)) throw Error(`Missing physical scope: ${name}`);
    for (const [position, text] of edits.sort((a, b) => b[0] - a[0])) source = source.slice(0, position) + text + source.slice(position);
  }
  if (filename.endsWith('/workbook-runtime/src/features/calculation.ts')) {
    source = replaceOnce(source, 'const readIndex = yield* readIndexEditor.planFinish();',
      'const __indexFrame = globalThis.__physical.enter("reverseIndex");\nlet readIndex; try {readIndex = yield* readIndexEditor.planFinish();} finally {globalThis.__physical.leave(__indexFrame);}');
    const anchor = 'for (const [id, editor] of evaluationEditors) formulaEvaluations[id] = (yield* editor.planFinishCells());';
    source = replaceOnce(source, anchor,
      'const __stampFrame = globalThis.__physical.enter("stampSeal");\ntry {' + anchor + '} finally {globalThis.__physical.leave(__stampFrame);}');
  }
  if (census && filename.endsWith('/workbook-runtime/src/WorkbookRuntime.ts')) {
    const anchor = 'preparedLoads.set(handle, {state: prepared.state, registry, limits, report: prepared.report});';
    source = replaceOnce(source, anchor, anchor + '\nglobalThis.__physical.state = prepared.state;');
  }
  if (census && filename.endsWith('/workbook-runtime/src/internal/packed-graph.ts')) {
    source = replaceOnce(source, 'return {templates: uniform ? first : captures.map(capture => capture.template),',
      'return globalThis.__physical.pack({templates: uniform ? first : captures.map(capture => capture.template),');
    source = replaceOnce(source, '...(identities.length ? {identities} : {})};\n  }\n  read(',
      '...(identities.length ? {identities} : {})});\n  }\n  read(');
  }
  // Block-level weak observations avoid adding one probe WeakRef per formula.
  // Private registries are exposed only in this diagnostic bundle, never plain
  // probes or production; no token/payload is retained through these weak maps.
  if (census && filename.endsWith('/workbook-runtime/src/internal/dependency-trace.ts'))
    source = enterFunction(source, filename, 'registerTrace', 'globalThis.__physical.traceMaps ??= {traces, segments};');
  if (census && filename.endsWith('/workbook-runtime/src/internal/dependency-cell-codec.ts'))
    source = enterFunction(source, filename, 'payload', 'globalThis.__physical.dependencyBlock(tokens);');
  if (census && filename.endsWith('/workbook-runtime/src/internal/read-index.ts') && source.includes('function sealLeaf('))
    source = enterFunction(source, filename, 'sealLeaf', 'globalThis.__physical.indexPages ??= pages;');
  if (copies) source = instrumentCopyCounters(source, filename);
  return source;
}

/** Counts run only in a separate diagnostic process, never a timing baseline. */
function instrumentCopyCounters(source, filename) {
  const count = name => `globalThis.__physical?.count(${JSON.stringify(name)});`;
  if (filename.endsWith('/core/src/owned-data.ts')) {
    source = replaceOnce(source, 'export function ownData<T>(input: T): Immutable<T> {',
      'export function ownData<T>(input: T): Immutable<T> {' + count('ownDataCalls'));
    source = replaceOnce(source, 'if (OwnedBrand.has(input)) return input as Immutable<T>;',
      'if (OwnedBrand.has(input)) {' + count('ownedInputReuse') + ' return input as Immutable<T>;}');
    source = replaceOnce(source, 'if (shallow) {', 'if (shallow) {' + count('ownedShallowRecords'));
    source = replaceOnce(source, 'const copy: object = array ? [] : Object.setPrototypeOf({}, null);',
      'globalThis.__physical?.count(array ? "ownedDeepArrays" : "ownedDeepRecords");\nconst copy: object = array ? [] : Object.setPrototypeOf({}, null);');
  }
  if (filename.endsWith('/workbook-runtime/src/internal/packed-graph.ts')) {
    source = replaceOnce(source, '#read(pack: PackedGraph<Value>, slot: number, remember: boolean, selected?: ReadonlySet<string>): Immutable<Value> {',
      '#read(pack: PackedGraph<Value>, slot: number, remember: boolean, selected?: ReadonlySet<string>): Immutable<Value> {' + count('packedGraphReads'));
    source = replaceOnce(source, 'const draft: Record<string, unknown> | unknown[] = shape.length < 0 ? Object.create(null)',
      count('packedGraphNodes') + '\nconst draft: Record<string, unknown> | unknown[] = shape.length < 0 ? Object.create(null)');
  }
  if (filename.endsWith('/workbook-runtime/src/internal/stored-program-root.ts')) {
    const tree = ts.createSourceFile(filename, source, ts.ScriptTarget.Latest, true);
    const declaration = tree.statements.find(node => ts.isFunctionDeclaration(node) && node.name?.text === 'createStoredProgramRoot');
    if (!declaration?.body) throw Error('Missing stored program root counter body');
    const at = declaration.body.getStart(tree) + 1;
    source = source.slice(0, at) + count('programRootTokens') + source.slice(at);
  }
  if (filename.endsWith('/workbook-runtime/src/internal/stored-formula-program.ts')) {
    source = replaceOnce(source, 'export function readStoredProgramReferences(root: StoredFormulaProgram): Immutable<ProgramReferences> {',
      'export function readStoredProgramReferences(root: StoredFormulaProgram): Immutable<ProgramReferences> {' + count('programReferenceReads'));
  }
  if (filename.endsWith('/workbook-runtime/src/prepare-document-formula-calculation.ts')) {
    const replay = 'const after = readUnobservedStoredCell(authored, row, col);';
    if (source.includes(replay)) source = replaceOnce(source, replay, count('replayAuthoredReads') + '\n' + replay);
    else {
      if (!source.includes('createDocumentFormulaFeed(')) throw Error('Missing authored replay or explicit document feed');
      const fields = 'const kind = read(["content", "kind"]);';
      source = replaceOnce(source, fields, count('authoredFieldScans') + '\n' + fields);
    }
  }
  if (filename.endsWith('/workbook-runtime/src/internal/initial-calculated-projection.ts')) {
    source = replaceOnce(source, 'read(row: number, col: number): CellPresence<CalculatedCell> {',
      'read(row: number, col: number): CellPresence<CalculatedCell> {' + count('resultProjectionReads'));
  }
  if (filename.endsWith('/workbook-runtime/src/internal/packed-cell-codec.ts')) {
    source = replaceOnce(source, 'return graphs.readCaptured(capture);', count('resultDraftGraphReads') + '\nreturn graphs.readCaptured(capture);');
  }
  if (filename.endsWith('/workbook-runtime/src/internal/dependency-trace.ts')) {
    for (const [name, counter] of [['readDependencies', 'dependencyLogicalReads'], ['registerTrace', 'dependencyTraceTokens'], ['sealSegment', 'dependencySegments']])
      source = enterFunction(source, filename, name, count(counter));
  }
  return source;
}
