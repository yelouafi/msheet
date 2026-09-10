import { configDefaults, defineConfig } from "vitest/config";
import type { Plugin, PluginOption } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import { visualizer } from "rollup-plugin-visualizer";

const codeSplittingGroups = [
  {name: "grid-renderer", test: /[/\\]packages[/\\]renderer[/\\]/, priority: 10, includeDependenciesRecursively: false},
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
  // Leave formula packs to the dynamic import. A named group can pull shared
  // runtime formula modules behind the lazy pack chunk and put it back on startup.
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
