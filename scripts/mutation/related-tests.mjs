import {existsSync, readdirSync, readFileSync} from "node:fs";
import {dirname, join, relative, resolve} from "node:path";

const barrel = /\/(index|runtime)\.tsx?$/;
const walk = dir => readdirSync(dir, {withFileTypes: true}).flatMap(entry =>
  entry.isDirectory() ? (entry.name === "node_modules" ? [] : walk(join(dir, entry.name))) : [join(dir, entry.name)]);

// Resolves a relative import specifier to an existing source file, or undefined.
export function resolveImport(fromFile, specifier, exists = existsSync) {
  const base = resolve(dirname(fromFile), specifier).replace(/\.(js|jsx|ts|tsx)$/, "");
  return [`${base}.ts`, `${base}.tsx`, join(base, "index.ts"), join(base, "index.tsx")].find(exists);
}

export function relativeImports(source) {
  return [...source.matchAll(/(?:from|import)\s*\(?\s*["'](\.[^"']*)["']/g)].map(match => match[1]);
}

// Reverse import graph over `files` ({path: source}) -> Map(target -> Set(importer)).
export function importerGraph(sources, exists) {
  const importers = new Map();
  for (const [file, source] of Object.entries(sources)) {
    for (const specifier of relativeImports(source)) {
      const target = resolveImport(file, specifier, exists);
      if (target) (importers.get(target) ?? importers.set(target, new Set()).get(target)).add(file);
    }
  }
  return importers;
}

// `*.large.test.ts` files are multi-minute capacity regressions with their own npm
// script; mutation runs one test process per mutant and must not select them.
const mutationTest = file => /\.test\.tsx?$/.test(file) && !/\.large\.test\.tsx?$/.test(file);

// Test files that transitively import any target. With `followBarrels` false, propagation stops
// at barrel files (index/runtime): through them nearly every test in the package is selected.
export function selectTests(importers, targets, {followBarrels = false} = {}) {
  const seen = new Set(targets), queue = [...targets];
  while (queue.length) {
    const current = queue.pop();
    if (!followBarrels && !targets.includes(current) && barrel.test(current)) continue;
    for (const importer of importers.get(current) ?? []) {
      if (!seen.has(importer)) { seen.add(importer); queue.push(importer); }
    }
  }
  return [...seen].filter(file => mutationTest(file) && !targets.includes(file)).sort();
}

// Strict (stop-at-barrel) selection first; a target with no strict tests falls back to following
// barrels, because some modules are only tested through the package entry point.
export function selectTestsWithFallback(importers, target) {
  const strict = selectTests(importers, [target]);
  if (strict.length > 0) return {tests: strict, viaBarrel: false};
  return {tests: selectTests(importers, [target], {followBarrels: true}), viaBarrel: true};
}

// pkgDir: absolute workspace directory; targets: paths relative to pkgDir.
export function relatedTests(pkgDir, targets) {
  const sources = {};
  for (const file of walk(join(pkgDir, "src")).filter(file => /\.tsx?$/.test(file))) sources[file] = readFileSync(file, "utf8");
  const importers = importerGraph(sources, file => file in sources);
  const byTarget = {}, viaBarrel = [];
  for (const target of targets) {
    const {tests, viaBarrel: fallback} = selectTestsWithFallback(importers, resolve(pkgDir, target));
    byTarget[target] = tests.map(file => relative(pkgDir, file));
    if (fallback && tests.length > 0) viaBarrel.push(target);
  }
  const all = [...new Set(Object.values(byTarget).flat())].sort();
  return {byTarget, all, viaBarrel};
}
