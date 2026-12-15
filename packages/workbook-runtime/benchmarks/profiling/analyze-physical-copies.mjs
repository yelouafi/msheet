import {readFile} from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {TraceMap, originalPositionFor} from '@jridgewell/trace-mapping';
import {physicalScopes} from './instrument-physical.mjs';

function source(frame, locate) {
  const position = locate(frame);
  return {name: frame.functionName || '(anonymous)', file: position?.source ?? frame.url ?? '',
    line: position?.line ?? frame.lineNumber + 1, column: position?.column ?? frame.columnNumber};
}
function scope(frame, previous) {
  if (frame.file.endsWith('/internal/read-index.ts')) return 'reverseIndex';
  const name = frame.name.replace(/\$\d+$/, '');
  for (const [suffix, functions] of Object.entries(physicalScopes))
    if (frame.file.endsWith(suffix) && functions[name]) return functions[name];
  return previous;
}
function label(frame) {
  const file = frame.file.replace(/^.*?packages\//, 'packages/');
  return `${file}:${frame.line}:${frame.column} ${frame.name}`;
}
const owned = frame => frame.file.endsWith('/core/src/owned-data.ts') && frame.name === 'ownData';
const packed = frame => frame.file.endsWith('/internal/packed-graph.ts');
const entry = list => list.findIndex(owned);
const readEntry = list => list.findIndex(frame => packed(frame) && ['#read', 'read', 'readCaptured', 'selectFields'].includes(frame.name));
function callers(list, at) {
  return list.slice(Math.max(0, at - 6), at).filter(frame => frame.file.includes('/packages/')).map(label).join(' > ') || '(no mapped caller)';
}
function consumer(list) {
  const has = (suffix, name) => list.some(frame => frame.file.endsWith(suffix) && frame.name === name);
  if (has('/features/document-result-agreement.ts', 'compareDocumentResultAgreement')) return 'resultAgreement';
  if (has('/internal/stored-formula-program.ts', 'readStoredProgramReferences')) return 'programReferenceProjection';
  if (has('/prepare-document-formula-calculation.ts', '(anonymous)')) return 'authoredReplay';
  if (has('/features/calculation.ts', 'currentValue') && has('/internal/packed-graph.ts', 'readCaptured')) return 'resultDraftRead';
  if (has('/features/calculation.ts', 'currentValue') && readEntry(list) >= 0) return 'otherResultRead';
  if (has('/features/calculation.ts', 'write')) return 'resultWrite';
  if (has('/model/value.ts', 'storeValue')) return 'resultValueStore';
  if (has('/features/calculation.ts', 'makeContext')) return 'formulaContext';
  if (has('/internal/stored-program-root.ts', 'createStoredProgramRoot')) return 'programRootToken';
  if (list.some(frame => frame.file.endsWith('/internal/read-index.ts'))) return 'reverseIndex';
  if (has('/features/calculation-reads.ts', 'finish')) return 'traceFinish';
  return 'other';
}
function accumulate(groups, name, list, weight) {
  const group = groups[name] ??= {weight: 0, sites: new Map(), ownership: new Map(), packedReads: new Map(), consumers: new Map()};
  group.weight += weight;
  const add = (map, key) => map.set(key, (map.get(key) ?? 0) + weight);
  add(group.sites, label(list.at(-1)));
  add(group.consumers, consumer(list));
  const ownAt = entry(list), readAt = readEntry(list);
  // Each allocation/sample contributes once per dimension. These dimensions
  // overlap: an owned-data capture can occur inside a packed read.
  if (ownAt >= 0) add(group.ownership, callers(list, ownAt));
  if (readAt >= 0) add(group.packedReads, callers(list, readAt));
}
function finish(groups) {
  const top = map => [...map].sort((a, b) => b[1] - a[1]).map(([site, weight]) => ({site, weight}));
  return Object.fromEntries(Object.entries(groups).map(([key, value]) => [key, {
    weight: value.weight, sites: top(value.sites), ownership: top(value.ownership), packedReads: top(value.packedReads), consumers: top(value.consumers),
  }]));
}

/** Allocation-origin weights, not bytes copied or dominator retained sizes. */
export function analyzeHeapCopies(profile, locate = () => null) {
  const groups = {}, frames = [];
  function visit(node, previous = 'other') {
    const frame = source(node.callFrame, locate), current = scope(frame, previous);
    frames.push(frame);
    if (node.selfSize) accumulate(groups, current, frames, node.selfSize);
    for (const child of node.children) visit(child, current);
    frames.pop();
  }
  visit(profile.head);
  return finish(groups);
}

/** CPU self weights by live stack; GC without a JS ancestor stays unattributed. */
export function analyzeCpuCopies(profile, locate = () => null) {
  const nodes = new Map(profile.nodes.map(node => [node.id, node])), parents = new Map(), cache = new Map(), groups = {};
  for (const node of profile.nodes) for (const child of node.children ?? []) parents.set(child, node.id);
  function stack(id) {
    let value = cache.get(id);
    if (value) return value;
    const frames = [], ids = [];
    for (let current = id; current !== undefined; current = parents.get(current)) ids.push(current);
    let currentScope = 'other';
    for (const current of ids.reverse()) {
      const frame = source(nodes.get(current).callFrame, locate);
      frames.push(frame); currentScope = scope(frame, currentScope);
    }
    value = {frames, scope: currentScope}; cache.set(id, value); return value;
  }
  for (let index = 0; index < profile.samples.length; index++) {
    const sample = stack(profile.samples[index]);
    accumulate(groups, sample.scope, sample.frames, profile.timeDeltas[index] / 1000);
  }
  return finish(groups);
}

export function bundleLocator(map, bundle) {
  const cache = new Map();
  return frame => {
    // Inspector and Node builtin coordinates are not positions in our bundle.
    if (!frame.url?.endsWith('/' + bundle) || frame.lineNumber < 0) return null;
    const key = `${frame.lineNumber}:${frame.columnNumber}`;
    if (!cache.has(key)) cache.set(key, originalPositionFor(map,
      {line: frame.lineNumber + 1, column: frame.columnNumber}));
    return cache.get(key);
  };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const directory = process.argv[2] ?? '.tmp/physical-profile';
  const maps = Object.fromEntries(await Promise.all(['census', 'phases'].map(async name => [name,
    new TraceMap(JSON.parse(await readFile(path.join(directory, `${name}.mjs.map`), 'utf8')))])));
  const locators = Object.fromEntries(Object.entries(maps).map(([name, map]) => [name, bundleLocator(map, `${name}.mjs`)]));
  for (const fixture of ['all-formula-1m', 'typical-100k']) {
    const cpu = JSON.parse(await readFile(path.join(directory, `${fixture}-phases-cpu-1.json.cpuprofile`), 'utf8'));
    const allocation = JSON.parse(await readFile(path.join(directory, `${fixture}-census-allocation-1.json.heapprofile`), 'utf8'));
    console.log(JSON.stringify({fixture, units: {cpu: 'sampled milliseconds', allocation: 'sampled JS allocation bytes'},
      accounting: 'exclusive weights within each phase; sites, ownership and packedReads overlap and must not be added',
      cpu: analyzeCpuCopies(cpu, locators.phases), allocation: analyzeHeapCopies(allocation, locators.census)}));
  }
}
