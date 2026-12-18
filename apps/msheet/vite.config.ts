import { configDefaults, defineConfig } from "vitest/config";
import type { Plugin, PluginOption } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import { visualizer } from "rollup-plugin-visualizer";
import {openBenchmarkPlugin} from "./tests/perf-tools/open-instrumentation";
import {posix} from "node:path";

type ModuleGraph = {getModuleInfo(id: string): {importers: readonly string[]; dynamicImporters: readonly string[]} | null};

// Owner decision, 2026-11-02: the app modules the workspace needs before the grid is usable form one chunk, so the
// modules they share with the lazy workspace surfaces (src/ui/workspace-surfaces.ts) are not split into many small
// shared chunks. A module joins only when an eager module imports it statically (index.html, main.tsx and the
// workspace mount are the roots): a module only the lazy surfaces reach stays in their chunk. The entry modules, the
// entry stylesheet and the locale dictionaries keep their own chunks, so the entry still imports nothing but React
// before main.tsx runs (it reports a failed workspace load); the group's dependencies that no higher-priority group
// claims (formula packs, the native format) join it. The static imports between chunks must stay acyclic.
// An app module that several lazily loaded chunks share joins too: after a failed load the app imports a lazy chunk
// again under a new URL (src/ui/lazy-chunk.ts), and its dependencies must be chunks that already loaded.
const WORKSPACE_UI_MODULE = /[/\\]apps[/\\]msheet[/\\]src[/\\]|[/\\]node_modules[/\\]@tabler[/\\]/;
const WORKSPACE_UI_EXCLUDED = /[/\\]apps[/\\]msheet[/\\]src[/\\](?:main\.tsx|mount-workbook-workspace\.tsx|ui[/\\]ui-i18n[/\\])|\.css$|\?/;
const EAGER_ROOT = /[/\\]apps[/\\]msheet[/\\](?:index\.html|src[/\\](?:main|mount-workbook-workspace)\.tsx)$/;
function workspaceUiChunkName() {
  const eager = new Map<string, boolean>();
  const isEager = (id: string, graph: ModuleGraph): boolean => {
    const known = eager.get(id);
    if (known !== undefined) return known;
    eager.set(id, false);
    const result = EAGER_ROOT.test(id) || (graph.getModuleInfo(id)?.importers ?? []).some(importer => isEager(importer, graph));
    eager.set(id, result);
    return result;
  };
  // The dynamically imported modules (lazy chunk entries) that reach a module through static imports.
  const lazyEntries = new Map<string, ReadonlySet<string>>();
  const entriesOf = (id: string, graph: ModuleGraph, visiting = new Set<string>()): ReadonlySet<string> => {
    const known = lazyEntries.get(id);
    if (known) return known;
    if (visiting.has(id)) return new Set();
    visiting.add(id);
    const info = graph.getModuleInfo(id), entries = new Set<string>(info?.dynamicImporters.length ? [id] : []);
    for (const importer of info?.importers ?? []) for (const entry of entriesOf(importer, graph, visiting)) entries.add(entry);
    visiting.delete(id);
    if (visiting.size === 0) lazyEntries.set(id, entries);
    return entries;
  };
  return (id: string, graph: ModuleGraph) => WORKSPACE_UI_MODULE.test(id) && !WORKSPACE_UI_EXCLUDED.test(id)
    && (isEager(id, graph) || entriesOf(id, graph).size > 1) ? "workspace-ui" : null;
}

const codeSplittingGroups = [
  {name: "grid-renderer", test: /[/\\]packages[/\\]renderer[/\\]/, priority: 10},
  {name: workspaceUiChunkName(), priority: 5},
  // The entry also uses Vite's dynamic-import preload helper: keep it out of workspace-ui, so the entry chunk does not
  // import (and evaluate) the workspace before main.tsx runs.
  {name: "preload-helper", test: /^\0vite[/\\]preload-helper/, priority: 50},
  // Load the complete storage/ownership closure eagerly, without an
  // initialization cycle back into the semantic runtime chunk.
  {
    name: "msheet-storage",
    test: /(?:[/\\]packages[/\\]workbook-runtime[/\\]src[/\\]internal[/\\](?:cell-store(?:-(?:builder|block|root|codec))?|cell-field|numeric-tree|owned-data|equal-data|detach-data|packed-graph|packed-cell-codec|stored-formula-program|stored-program-root|uniform-cell-codec)\.ts$|[/\\]packages[/\\]core[/\\]src[/\\]owned-data\.ts$)/,
    priority: 25,
  },
  // Keep stable UI dictionaries together so they compress and cache independently.
  {
    name: "ui-locales",
    test: /[/\\]apps[/\\]msheet[/\\]src[/\\]ui[/\\]ui-i18n[/\\]/,
    priority: 30,
  },
  {
    name: "react-vendor",
    test: /[/\\]node_modules[/\\](?:react|react-dom|scheduler)[/\\]/,
    priority: 40,
  },
  // Formula packs are needed before the grid is usable (owner, 2026-10-12).
  // Keep the runtime group scoped here; lazy formula packs are not a goal.
  {
    name: "msheet-runtime",
    test: /[/\\]packages[/\\](?:workbook-runtime|session|formula-language|conditional-formatting|core|interaction|grid-layout)[/\\]/,
    priority: 20,
  },
];

// Writes lazily loaded chunks' URLs where src/ui/lazy-chunk.ts placeholders name them
// (`__msheet_lazy_chunk__<source path>__`), relative to the chunk holding the placeholder: after a failed load the app
// imports the chunk under a new query string (WebKit never refetches a failed module URL).
const LAZY_CHUNK_PLACEHOLDER = /__msheet_lazy_chunk__([\w./-]+?)__/g;
function lazyChunkUrls(): Plugin {
  return {name: "msheet-lazy-chunk-urls", apply: "build", generateBundle(_options, bundle) {
    const chunks = Object.values(bundle).flatMap(output => output.type === "chunk" ? [output] : []);
    for (const output of chunks) {
      output.code = output.code.replace(LAZY_CHUNK_PLACEHOLDER, (_placeholder, source: string) => {
        const target = chunks.find(chunk => chunk.facadeModuleId?.replaceAll("\\", "/").endsWith(`/apps/msheet/${source}`));
        if (!target) this.error(`No chunk is built from ${source}, which a lazy chunk placeholder names.`);
        const relative = posix.relative(posix.dirname(output.fileName), target.fileName);
        return relative.startsWith(".") ? relative : `./${relative}`;
      });
    }
  }};
}

function workbookModuleInventory(worker = false): Plugin {
  return {name: "workbook-runtime-module-inventory", generateBundle(_options, bundle) {
    const chunks = Object.values(bundle).flatMap(output => output.type === "chunk" ? [{
      fileName: output.fileName, isEntry: output.isEntry, imports: output.imports, dynamicImports: output.dynamicImports,
      modules: Object.entries(output.modules).map(([id, module]) => ({id, renderedLength: module.renderedLength,
        imports: this.getModuleInfo(id)?.importedIds ?? [], dynamicImports: this.getModuleInfo(id)?.dynamicallyImportedIds ?? []})),
    }] : []);
    const entry = chunks.find(chunk => chunk.isEntry)?.fileName.split("/").at(-1);
    const fileName = worker ? `runtime-worker-inventories/${entry}.json` : "runtime-module-inventory.json";
    // Every module's static and dynamic imports, including modules no chunk renders (re-export barrels), so the
    // import graph is complete (scripts/check-build-budgets.mjs checks the lazy workspace surfaces with it).
    const modules = [...this.getModuleIds()].map(id => {
      const info = this.getModuleInfo(id);
      return {id, imports: info?.importedIds ?? [], dynamicImports: info?.dynamicallyImportedIds ?? []};
    });
    this.emitFile({type: "asset", fileName, source: JSON.stringify({chunks, modules}, null, 2)});
  }};
}

export default defineConfig(({ mode }) => {
  const plugins: PluginOption[] = [react(), tailwindcss(), workbookModuleInventory(), lazyChunkUrls()];
  const openBenchmark = openBenchmarkPlugin(mode);
  if (openBenchmark) plugins.push(openBenchmark);

  if (mode === "analyze") {
    plugins.push(
      visualizer({
        emitFile: true,
        filename: "bundle-report.html",
        title: "msheet bundle report",
        template: "treemap",
        gzipSize: true,
        brotliSize: true,
      }) as PluginOption,
    );
  }

  return {
    plugins,
    // Bundle JSZip's module entry instead of nesting its prebuilt UMD bundle.
    resolve: {alias: [{find: /^jszip$/, replacement: "jszip/lib/index.js"}]},
    worker: {plugins: () => [workbookModuleInventory(true)], rolldownOptions: {optimization: {inlineConst: {mode: "all", pass: 3}}}},
    build: {
      manifest: true,
      rolldownOptions: {
        // Inline imported constants before minification to keep the compressed release within budget.
        optimization: {inlineConst: {mode: "all", pass: 3}},
        output: {
          codeSplitting: {
            groups: codeSplittingGroups,
          },
        },
      },
    },
    server: {
      port: 5180,
    },
    test: {
      // Large DOM suites load both workbook implementations; bound file contention.
      maxWorkers: 2,
      // DOM files start with the lazy workspace surfaces loaded (src/test-utils/preload-workspace-surfaces.ts); fake
      // IndexedDB key ranges are global, as in a browser.
      setupFiles: ["./src/test-utils/preload-workspace-surfaces.ts", "./src/browser-persistence/__tests__/indexeddb-key-range.ts"],
      exclude: [...configDefaults.exclude, "tests/webview/**", ".claude/worktrees/**"],
    },
  };
});
