export function instrumentCalculationSource(source){
 function replace(a,b){if(!source.includes(a))throw Error('Missing instrumentation anchor: '+a.slice(0,100));source=source.replace(a,b);}
 replace('  function evaluationAt(location: Location) {',`  const __probe = globalThis.__calcProbe;
  const __budgetKeys = ['maxFormulaEvaluations','maxExpressionSteps','maxCellReads','maxDependencyEdges','maxMaterializedCells'];
  const __budgetBefore = __probe && Object.fromEntries(__budgetKeys.map(key => [key,input.budget.remaining(key)]));
  let __last = performance.now();
  function __phase(name: string) {const end=performance.now();if(__probe)__probe.phases[name]=(__probe.phases[name]??0)+end-__last;__last=end;}
  function __measure(name: string, start: number) {if(__probe)__probe.phases[name]=(__probe.phases[name]??0)+performance.now()-start;}
  function evaluationAt(location: Location) {`);
 replace('  // Program roots are immutable after compilation;',`  __phase('dirtySelectionAndProgramEdits');
  // Program roots are immutable after compilation;`);
 replace('  for (let pass = 0; pass <= selected.dirty.size + 1; pass++) {',`  __phase('prelude');
  for (let pass = 0; pass <= selected.dirty.size + 1; pass++) {`);
 replace('    const editors = yield* cleanProjection();',`    const editors = yield* cleanProjection();
    __phase('cleanProjection');`);
 replace('    const { order } = yield* planFormulaOrder({',`    __phase('passSetup');
    const { order } = yield* planFormulaOrder({`);
 replace('    // Static references order work;',`    __phase('formulaOrder');
    // Static references order work;`);
 replace('    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {',`    __phase('evaluationAndWrites');
    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {`);
 replace('    if (stable) {',`    __phase('spillStability');
    if (stable) {`);
 const initialization = source.includes('      let readIndex = input.previousReadIndex;') ? '      let readIndex = input.previousReadIndex;' : '      const readIndexEditor = new ReadIndexEditor(input.previousReadIndex);';
 replace(initialization, `      __phase('resultTreeFinalization');\n`+initialization);
 replace('      const dependencies: Record<string, CellStore<CalculationDependencies>> = {};',`      __phase('traceAndMetadataSettlement');
      const dependencies: Record<string, CellStore<CalculationDependencies>> = {};`);
 replace('      const formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>> = {};',`      __phase('indexAndMetadataTrees');
      const formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>> = {};`);
 replace('      return Object.freeze({ formulaEvaluations, cells, programs, dependencies, readIndex, volatileFormulas, spillAnchors, requiredGrid });',`      __phase('evaluationProvenanceTree');
      if(__probe)__probe.budgetCharges = Object.fromEntries(__budgetKeys.map(key => [key,__budgetBefore[key]-input.budget.remaining(key)]));
      return Object.freeze({ formulaEvaluations, cells, programs, dependencies, readIndex, volatileFormulas, spillAnchors, requiredGrid });`);
 replace('            const reads = observation.finish(previous.present ? previous.value : undefined);', `            const __traceStart = performance.now();
            const reads = observation.finish(previous.present ? previous.value : undefined);
            __measure('traceConstruction', __traceStart);`);
 replace('        const finished = yield* editor.planFinish();', `        const __storeStart = performance.now();
        const finished = yield* editor.planFinish();
        __measure('dependencyStoreFinalization', __storeStart);`);
 const updating = source.includes('          readIndex = updateReadIndex(') ? '          readIndex = updateReadIndex(readIndex, { sheetId, row: change.row, col: change.col },' : '          readIndexEditor.update({ sheetId, row: change.row, col: change.col },';
 replace(updating, `          const __indexStart = performance.now();\n`+updating);
 replace('            change.before.present ? change.before.value : undefined, change.after.present ? change.after.value : undefined);', `            change.before.present ? change.before.value : undefined, change.after.present ? change.after.value : undefined);
          __measure('reverseIndexUpdates', __indexStart);`);
 if(source.includes('      const readIndex = yield* readIndexEditor.planFinish();')) replace('      const readIndex = yield* readIndexEditor.planFinish();', `      const __finishIndexStart = performance.now();
      const readIndex = yield* readIndexEditor.planFinish();
      __measure('reverseIndexFinalization', __finishIndexStart);`);
 return source;
}
export function instrumentReadIndexSource(source) {
 const replacements = [
  ['function node(entry: ReadIndexEntry, left: ReadIndexTree, right: ReadIndexTree): Immutable<ReadIndexNode> {', 'sealedIndexNodes'],
  ['export function insertRead(root: ReadIndexTree, entry: ReadIndexEntry): ReadIndexTree {', 'insertVisits'],
  ['export function removeRead(root: ReadIndexTree, entry: ReadIndexEntry): ReadIndexTree {', 'removeVisits'],
  ['  if (before === after) return index;', 'indexUpdateCalls'],
  [source.includes('function traceEntries(') ? '  const result = new Map<string, ReadIndexEntry>();' : '    const result = new Map<string, ReadIndexEntry>();', 'entryMaps'],
  [source.includes('function traceEntries(') ? '    result.set(JSON.stringify([kind, range.sheet, range.top, range.left, range.bottom, range.right]), { ...range, owner, kind });' : '      result.set(JSON.stringify([kind, range.sheet, range.top, range.left, range.bottom, range.right]), { ...range, owner, kind });', 'entryKeys'],
 ];
 if(source.includes('export class ReadIndexEditor')) replacements.push(['    if (this.#closed) throw Error("Read index editor is closed.");', 'batchedUpdateCalls'],['  #insert(root: WorkingTree, entry: Immutable<ReadIndexEntry>): WorkingTree {','batchedInsertVisits'],['  #remove(root: WorkingTree, entry: ReadIndexEntry): WorkingTree {','batchedRemoveVisits']);
 for(const [anchor, name] of replacements) {
  if(!source.includes(anchor))throw Error('Missing read-index instrumentation anchor: '+anchor);
  source=source.replace(anchor, anchor+`
  if(globalThis.__calcProbe)globalThis.__calcProbe.counts.${name}=(globalThis.__calcProbe.counts.${name}??0)+1;`);
 }
 return source;
}
