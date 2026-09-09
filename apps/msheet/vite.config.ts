import { configDefaults, defineConfig } from "vitest/config";
import type { Plugin, PluginOption } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import { visualizer } from "rollup-plugin-visualizer";

const codeSplittingGroups = [
  {
    name: "react-vendor",
    test: /[/\\]node_modules[/\\](?:react|react-dom|scheduler)[/\\]/,
    priority: 40,
  },
  // Leave formula packs to the dynamic import. A named group can pull shared
  // runtime formula modules behind the lazy pack chunk and put it back on startup.
  {
    name: "msheet-runtime",
    test: /[/\\]packages[/\\](?:workbook|session|formula|formula-language|conditional-formatting|core|interaction|grid-layout)[/\\]/,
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
  const plugins: PluginOption[] = [react(), tailwindcss()];

  if (mode === "workbook-runtime") {
    plugins.push(workbookModuleInventory());
  }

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
    worker: {plugins: () => mode === "workbook-runtime" ? [workbookModuleInventory(true)] : []},
    build: {
      modulePreload: {
        resolveDependencies: resolveModulePreloadDependencies,
      },
      rolldownOptions: {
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
      exclude: [...configDefaults.exclude, "tests/webview/**", ".claude/worktrees/**"],
    },
  };
});
