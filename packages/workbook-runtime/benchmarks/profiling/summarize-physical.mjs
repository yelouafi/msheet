import {readFile, readdir} from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {TraceMap, originalPositionFor} from '@jridgewell/trace-mapping';
import {physicalScopes} from './instrument-physical.mjs';

const scopeNames = Object.assign({}, ...Object.values(physicalScopes));
const classify = (name, fallback) => scopeNames[name.replace(/\$\d+$/, '')] ?? fallback;
export function summarizeHeap(profile, locate = () => null) {
  const groups = {}, top = [];
  function visit(node, group = 'other') {
    group = classify(node.callFrame.functionName, group);
    if (locate(node.callFrame)?.source?.endsWith('/read-index.ts')) {
      group = node.callFrame.functionName === 'node' ? 'reverseNodes'
        : node.callFrame.functionName === 'update' ? 'reverseEntries' : 'reverseIndex';
    }
    groups[group] = (groups[group] ?? 0) + node.selfSize;
    if (node.selfSize) top.push({function: node.callFrame.functionName, bytes: node.selfSize, group});
    for (const child of node.children) visit(child, group);
  }
  visit(profile.head);
  return {sampledBytes: Object.values(groups).reduce((a, b) => a + b, 0), groups,
    top: top.sort((a, b) => b.bytes - a.bytes).slice(0, 20)};
}
export function summarizeCpu(profile) {
  const names = new Map(profile.nodes.map(node => [node.id, node.callFrame.functionName]));
  const functions = {};
  for (let index = 0; index < profile.samples.length; index++) {
    const name = names.get(profile.samples[index]);
    functions[name] = (functions[name] ?? 0) + profile.timeDeltas[index] / 1000;
  }
  return Object.entries(functions).sort((a, b) => b[1] - a[1]).slice(0, 30);
}
export const median = values => {
  const sorted = [...values].sort((a, b) => a - b), middle = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
};

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const directory = process.argv[2] ?? '.tmp/physical-profile';
  const maps = new Map();
  for (const variant of ['phases', 'census']) {
    try {maps.set(variant, new TraceMap(JSON.parse(await readFile(path.join(directory, variant + '.mjs.map'), 'utf8'))));}
    catch (error) {if (error.code !== 'ENOENT') throw error;}
  }
  const locate = variant => frame => maps.has(variant) && frame.lineNumber >= 0
    ? originalPositionFor(maps.get(variant), {line: frame.lineNumber + 1, column: frame.columnNumber}) : null;
  const filenames = (await readdir(directory)).filter(name => /^(all-formula-1m|typical-100k)-.*\.json$/.test(name));
  const results = await Promise.all(filenames.map(async name => ({...JSON.parse(await readFile(path.join(directory, name), 'utf8')), filename: name})));
  for (const shape of ['all-formula-1m', 'typical-100k']) {
    const samples = results.filter(result => result.filename.startsWith(shape + '-'));
    const summary = {shape};
    for (const variant of ['plain', 'phases']) {
      const timed = samples.filter(result => result.mode === 'timing' && result.filename.includes('-' + variant + '-'));
      if (!timed.length) continue;
      const keys = new Set(timed.flatMap(result => Object.keys(result.phases)));
      summary[variant] = {samplesMs: timed.map(result => result.elapsedMs), medianMs: median(timed.map(result => result.elapsedMs)),
        peakRssBytes: median(timed.map(result => result.atLoad.peakRssBytes)),
        phasesMs: Object.fromEntries([...keys].map(key => [key, median(timed.map(result => result.phases[key] ?? 0))]))};
    }
    for (const result of samples.filter(result => result.mode !== 'timing')) {
      if (result.mode === 'cpu') {
        const profile = JSON.parse(await readFile(path.join(directory, result.filename + '.cpuprofile'), 'utf8'));
        summary.cpuSelfMs = summarizeCpu(profile);
        const nodes = new Map(profile.nodes.map(node => [node.id, node])), sources = {};
        for (let index = 0; index < profile.samples.length; index++) {
          const frame = nodes.get(profile.samples[index]).callFrame;
          const source = locate('phases')(frame)?.source ?? frame.functionName;
          sources[source] = (sources[source] ?? 0) + profile.timeDeltas[index] / 1000;
        }
        summary.cpuSourceSelfMs = Object.entries(sources).sort((a, b) => b[1] - a[1]).slice(0, 20);
      }
      else summary[result.mode] = {
        before: result.before, atLoad: result.atLoad, retained: result.retained, census: result.census,
        heap: summarizeHeap(JSON.parse(await readFile(path.join(directory, result.filename + '.heapprofile'), 'utf8')), locate('census')),
      };
    }
    console.log(JSON.stringify(summary, null, 2));
  }
}
