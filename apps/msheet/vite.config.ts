import { configDefaults, defineConfig } from "vitest/config";
import type { PluginOption } from "vite";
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

export default defineConfig(({ mode }) => {
  const plugins: PluginOption[] = [react(), tailwindcss()];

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
