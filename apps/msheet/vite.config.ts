import { configDefaults, defineConfig } from "vitest/config";
import type { Plugin, PluginOption } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import { visualizer } from "rollup-plugin-visualizer";
import {openBenchmarkPlugin} from "./tests/perf-tools/open-instrumentation";

const codeSplittingGroups = [
  {name: "grid-renderer", test: /[/\\]packages[/\\]renderer[/\\]/, priority: 10},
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

function resolveModulePreloadDependencies(_filename: string, deps: string[]): string[] {
  return deps.filter((dep) => !/formula-packs-[^/]+\.js$/.test(dep));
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
    this.emitFile({type: "asset", fileName, source: JSON.stringify({chunks}, null, 2)});
  }};
}

export default defineConfig(({ mode }) => {
  const plugins: PluginOption[] = [react(), tailwindcss(), workbookModuleInventory()];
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
      modulePreload: {
        resolveDependencies: resolveModulePreloadDependencies,
      },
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
      exclude: [...configDefaults.exclude, "tests/webview/**", ".claude/worktrees/**"],
    },
  };
});
