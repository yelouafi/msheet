import fs from "node:fs";
import path from "node:path";

const repoRoot = process.cwd();

const IMPORT_RE = /\b(?:import|export)\s+(?:type\s+)?(?:[^'"]*?\s+from\s*)?["']([^"']+)["']|import\s*\(\s*["']([^"']+)["']\s*\)|require\s*\(\s*["']([^"']+)["']\s*\)/g;
const REEXPORT_RE = /\bexport\s+(?:type\s+)?(?:\*|\{[\s\S]*?\})\s+from\s*["']([^"']+)["']/g;
const SOURCE_EXTENSIONS = new Set([".ts", ".tsx", ".mts", ".cts"]);
const IGNORED_DIRS = new Set(["__tests__", "node_modules", "dist"]);

const browserGlobalPatterns = [
  {
    name: "browser global",
    pattern: /\b(?:navigator|localStorage|sessionStorage)\s*\.|\bwindow\s*\.\s*(?:addEventListener|removeEventListener|document|location|navigator|innerWidth|innerHeight|requestAnimationFrame|cancelAnimationFrame|localStorage|sessionStorage)/,
  },
  {
    name: "document DOM API",
    pattern: /\bdocument\s*\.\s*(?:addEventListener|body|createElement|querySelector|getElementById)/,
  },
  {
    name: "DOM event/type",
    pattern: /\b(?:HTMLElement|MouseEvent|KeyboardEvent|PointerEvent|ClipboardEvent)\b/,
  },
];

const uiImports = [
  "react",
  "react-dom",
  "zustand",
  "@msheet/app",
  "@tabler/icons-react",
];

function collectWorkspacePackages() {
  const packages = [];
  for (const workspaceRoot of ["apps", "packages"]) {
    const root = repoPath(workspaceRoot);
    if (!fs.existsSync(root)) continue;

    for (const entry of fs.readdirSync(root, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;

      const manifestPath = path.join(root, entry.name, "package.json");
      if (!fs.existsSync(manifestPath)) continue;

      const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
      if (typeof manifest.name !== "string") continue;

      packages.push({
        name: manifest.name,
        dir: `${workspaceRoot}/${entry.name}`,
        manifest: `${workspaceRoot}/${entry.name}/package.json`,
        sourceRoot: `${workspaceRoot}/${entry.name}/src`,
      });
    }
  }

  return packages.sort((a, b) => a.name.localeCompare(b.name));
}

const workspacePackages = collectWorkspacePackages();
const workspacePackageNames = workspacePackages.map((pkg) => pkg.name);
const thirdPartyUiImports = uiImports.filter((specifier) => !specifier.startsWith("@msheet/"));
const formulaPackPackages = workspacePackages.filter((pkg) => (
  pkg.dir.startsWith("packages/formula-pack-")
));

function forbiddenRuntimeDependenciesFor(packageName, allowedDependencies) {
  const allowed = new Set([packageName, ...allowedDependencies]);
  return [
    ...workspacePackageNames.filter((name) => (
      name.startsWith("@msheet/")
      && !allowed.has(name)
    )),
    ...thirdPartyUiImports,
  ];
}

const sourceRules = [
  {
    name: "@msheet/data-validation",
    root: "packages/data-validation/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/data-validation", ["@msheet/core", "@msheet/formula", "@msheet/formula-language"]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/pivot",
    root: "packages/pivot/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/pivot", ["@msheet/core", "@msheet/formula"]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/workbook-runtime",
    root: "packages/workbook-runtime/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/workbook-runtime", [
      "@msheet/data-validation",
      "@msheet/pivot",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/conditional-formatting",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/ooxml",
    root: "packages/ooxml/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/ooxml", []),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/xlsx",
    root: "packages/xlsx/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/xlsx", [
      "@msheet/ooxml",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/workbook-io",
    root: "packages/workbook-io/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/workbook-io", []),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/msheet-format",
    root: "packages/msheet-format/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/msheet-format", [
      "@msheet/workbook-runtime",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/pivot",
      "@msheet/workbook-io",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/workbook-xlsx",
    root: "packages/workbook-xlsx/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/workbook-xlsx", [
      "@msheet/workbook-runtime",
      "@msheet/charts",
      "@msheet/data-validation",
      "@msheet/pivot",
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/workbook-io",
      "@msheet/xlsx",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/formula",
    root: "packages/formula/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/formula", [
      "@msheet/core",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/formula-language",
    root: "packages/formula-language/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/formula-language", [
      "@msheet/core",
      "@msheet/formula",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/charts",
    root: "packages/charts/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/charts", [
      "@msheet/core",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/grid-layout",
    root: "packages/grid-layout/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/grid-layout", [
      "@msheet/core",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/renderer",
    root: "packages/renderer/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/renderer", [
      "@msheet/charts",
      "@msheet/core",
      "@msheet/grid-layout",
      "@msheet/interaction",
      "@msheet/session",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/workbook",
    root: "packages/workbook/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/workbook", [
      "@msheet/charts",
      "@msheet/data-validation",
      "@msheet/pivot",
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
    ]),
    forbiddenText: browserGlobalPatterns,
  },
  {
    name: "@msheet/session",
    root: "packages/session/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/session", [
      "@msheet/pivot",
      "@msheet/data-validation",
      "@msheet/charts",
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/workbook",
      "@msheet/workbook-runtime",
    ]),
  },
  {
    name: "@msheet/interaction",
    root: "packages/interaction/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/interaction", [
      "@msheet/core",
      "@msheet/session",
    ]),
  },
  {
    name: "@msheet/conditional-formatting",
    root: "packages/conditional-formatting/src",
    forbiddenImports: forbiddenRuntimeDependenciesFor("@msheet/conditional-formatting", [
      "@msheet/core",
      "@msheet/formula",
    ]),
  },
  {
    name: "@msheet/app production source",
    root: "apps/msheet/src",
    ignoredPaths: [
      "apps/msheet/src/engine/__benchmarks__",
      "apps/msheet/src/test-utils",
    ],
    forbiddenImports: [
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/charts",
      "./test-utils",
      "../test-utils",
      "../../test-utils",
      "/src/test-utils",
    ],
  },
];

const manifestRules = [
  {
    name: "@msheet/data-validation",
    manifest: "packages/data-validation/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/data-validation", ["@msheet/core", "@msheet/formula", "@msheet/formula-language"]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/pivot",
    manifest: "packages/pivot/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/pivot", ["@msheet/core", "@msheet/formula"]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/workbook-runtime",
    manifest: "packages/workbook-runtime/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/workbook-runtime", [
      "@msheet/data-validation",
      "@msheet/pivot",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/conditional-formatting",
    ]),
    allowedExports: [".", "./validation", "./package.json"],
  },
  {
    name: "@msheet/ooxml",
    manifest: "packages/ooxml/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/ooxml", []),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/xlsx",
    manifest: "packages/xlsx/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/xlsx", [
      "@msheet/ooxml",
    ]),
    allowedExports: [".", "./format", "./package.json"],
  },
  {
    name: "@msheet/workbook-io",
    manifest: "packages/workbook-io/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/workbook-io", []),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/msheet-format",
    manifest: "packages/msheet-format/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/msheet-format", [
      "@msheet/workbook-runtime",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/pivot",
      "@msheet/workbook-io",
    ]),
    allowedExports: [".", "./runtime", "./runtime-export", "./clipboard", "./package.json"],
  },
  {
    name: "@msheet/workbook-xlsx",
    manifest: "packages/workbook-xlsx/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/workbook-xlsx", [
      "@msheet/workbook-runtime",
      "@msheet/charts",
      "@msheet/data-validation",
      "@msheet/pivot",
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/workbook-io",
      "@msheet/xlsx",
    ]),
    allowedExports: [".", "./runtime", "./package.json", "./format"],
  },
  {
    name: "@msheet/formula",
    manifest: "packages/formula/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/formula", [
      "@msheet/core",
    ]),
  },
  {
    name: "@msheet/formula-language",
    manifest: "packages/formula-language/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/formula-language", [
      "@msheet/core",
      "@msheet/formula",
    ]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/charts",
    manifest: "packages/charts/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/charts", [
      "@msheet/core",
    ]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/grid-layout",
    manifest: "packages/grid-layout/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/grid-layout", [
      "@msheet/core",
    ]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/renderer",
    manifest: "packages/renderer/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/renderer", [
      "@msheet/charts",
      "@msheet/core",
      "@msheet/grid-layout",
      "@msheet/interaction",
      "@msheet/session",
    ]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/workbook",
    manifest: "packages/workbook/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/workbook", [
      "@msheet/charts",
      "@msheet/data-validation",
      "@msheet/pivot",
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
    ]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/session",
    manifest: "packages/session/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/session", [
      "@msheet/pivot",
      "@msheet/data-validation",
      "@msheet/charts",
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/workbook",
      "@msheet/workbook-runtime",
    ]),
    allowedExports: [".", "./package.json", "./runtime"],
  },
  {
    name: "@msheet/interaction",
    manifest: "packages/interaction/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/interaction", [
      "@msheet/core",
      "@msheet/session",
    ]),
    allowedExports: [".", "./package.json"],
  },
  {
    name: "@msheet/conditional-formatting",
    manifest: "packages/conditional-formatting/package.json",
    forbiddenDependencies: forbiddenRuntimeDependenciesFor("@msheet/conditional-formatting", [
      "@msheet/core",
      "@msheet/formula",
    ]),
  },
  {
    name: "@msheet/app",
    manifest: "apps/msheet/package.json",
    forbiddenDependencies: [
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/charts",
    ],
  },
];

for (const pack of formulaPackPackages) {
  const forbiddenDependencies = forbiddenRuntimeDependenciesFor(pack.name, [
    "@msheet/core",
    "@msheet/formula",
  ]);

  sourceRules.push({
    name: pack.name,
    root: pack.sourceRoot,
    forbiddenImports: forbiddenDependencies,
    forbiddenText: browserGlobalPatterns,
  });

  manifestRules.push({
    name: pack.name,
    manifest: pack.manifest,
    forbiddenDependencies,
  });
}

const importSurfaceRules = [
  {
    packageName: "@msheet/ooxml",
    allowedSpecifiers: ["@msheet/ooxml"],
  },
  {
    packageName: "@msheet/xlsx",
    allowedSpecifiers: ["@msheet/xlsx", "@msheet/xlsx/format"],
  },
  {
    packageName: "@msheet/workbook-io",
    allowedSpecifiers: ["@msheet/workbook-io"],
  },
  {
    packageName: "@msheet/msheet-format",
    allowedSpecifiers: ["@msheet/msheet-format", "@msheet/msheet-format/runtime", "@msheet/msheet-format/runtime-export", "@msheet/msheet-format/clipboard"],
  },
  {
    packageName: "@msheet/workbook-xlsx",
    allowedSpecifiers: ["@msheet/workbook-xlsx", "@msheet/workbook-xlsx/runtime", "@msheet/workbook-xlsx/format"],
  },
  {
    packageName: "@msheet/formula-language",
    allowedSpecifiers: ["@msheet/formula-language"],
  },
  {
    packageName: "@msheet/workbook",
    allowedSpecifiers: ["@msheet/workbook"],
  },
  {
    packageName: "@msheet/session",
    allowedSpecifiers: ["@msheet/session", "@msheet/session/runtime"],
  },
  {
    packageName: "@msheet/interaction",
    allowedSpecifiers: ["@msheet/interaction"],
  },
  {
    packageName: "@msheet/renderer",
    allowedSpecifiers: ["@msheet/renderer"],
  },
];

const reexportSurfaceRules = [
  {
    file: "packages/workbook/src/index.ts",
    packageName: "@msheet/workbook",
    reason: "@msheet/workbook root should expose workbook-owned APIs instead of lower-layer passthroughs.",
    forbiddenSpecifiers: [
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/grid-layout",
      "./autofill",
      "./cell-source",
      "./clipboard",
      "./conditional-formatting",
      "./config",
      "./display-format",
      "./display-format-compiler",
      "./display-format-parser",
      "./filters",
      "./formatting",
      "./formula",
      "./merge-model",
    ],
  },
  {
    file: "apps/msheet/src/store/spreadsheet-store.ts",
    packageName: "app store runtime boundary",
    reason: "spreadsheet-store should not re-export live runtime handles; import them from spreadsheet-runtime directly.",
    forbiddenSpecifiers: [
      "./spreadsheet-runtime",
    ],
  },
];

function collectAppUiComponentFiles() {
  return collectAppUiSourceFiles({ extensions: [".tsx"] });
}

function collectAppOverlayAndMenuSourceFiles() {
  const files = new Set([
    ...collectAppUiSourceFiles({
      except: ["apps/msheet/src/ui/spreadsheet-ui-renderer.ts"],
    })
      .filter((file) => {
        const basename = path.basename(file);
        const lowerBasename = basename.toLowerCase();
        return (
          basename === "CellEditor.tsx"
          || basename.startsWith("FormulaAutocomplete")
          || basename.startsWith("FormulaSignature")
          || lowerBasename.includes("cell-editor")
          || lowerBasename.includes("overlay")
          || lowerBasename.includes("context-menu")
          || lowerBasename.includes("filter-header-menu")
          || lowerBasename.includes("quick-action")
          || lowerBasename.includes("quick-button")
          || lowerBasename.includes("table-button")
          || basename.startsWith("FilterHeaderMenu")
          || basename.startsWith("GridContextMenu")
        );
      }),
    "apps/msheet/src/ui/GridInteractionLayer.tsx",
  ]);

  return [...files]
    .filter((file) => fs.existsSync(repoPath(file)))
    .sort();
}

function collectAppUiSourceFiles({
  except = [],
  extensions = [".ts", ".tsx"],
} = {}) {
  const exceptSet = new Set(except);
  const extensionSet = new Set(extensions);
  return collectSourceFiles(repoPath("apps/msheet/src/ui"))
    .map(relativeRepoPath)
    .filter((file) => extensionSet.has(path.extname(file)))
    .filter((file) => !exceptSet.has(file))
    .sort();
}

function collectCommandDescriptorModelSurfaceFiles() {
  const sessionModelFiles = collectSourceFiles(repoPath("packages/session/src"))
    .map(relativeRepoPath)
    .filter((file) => path.basename(file).endsWith("model.ts"));
  const rendererViewModelFiles = collectSourceFiles(repoPath("packages/renderer/src"))
    .map(relativeRepoPath)
    .filter((file) => path.basename(file).endsWith("view-model.ts"));

  return [
    ...sessionModelFiles,
    ...rendererViewModelFiles,
  ].sort();
}

const appUiFacadeRules = [
  {
    name: "app toolbar/session facade boundary",
    reason: "should consume workbook/session semantics through @msheet/session facades.",
    files: collectAppUiSourceFiles(),
    forbiddenImports: [
      "@msheet/conditional-formatting",
      "@msheet/core",
      "@msheet/formula",
      "@msheet/formula-language",
      "@msheet/workbook",
    ],
  },
  {
    name: "app store runtime composition boundary",
    reason: "should compose engine/session/interaction through apps/msheet/src/store/spreadsheet-runtime.ts.",
    files: [
      "apps/msheet/src/store/spreadsheet-store.ts",
    ],
    forbiddenImports: [
      "@msheet/formula-packs-full-preset",
      "@msheet/interaction",
      "@msheet/workbook",
    ],
  },
  {
    name: "app UI session facade boundary",
    reason: "should consume UI-facing session helpers through apps/msheet/src/ui/spreadsheet-ui-session.ts.",
    files: collectAppUiSourceFiles({
      except: ["apps/msheet/src/ui/spreadsheet-ui-session.ts"],
    }),
    forbiddenImports: [
      "@msheet/session",
    ],
  },
  {
    name: "app UI layout facade boundary",
    reason: "should consume UI-facing layout helpers through apps/msheet/src/ui/spreadsheet-ui-layout.ts.",
    files: collectAppUiSourceFiles({
      except: ["apps/msheet/src/ui/spreadsheet-ui-layout.ts"],
    }),
    forbiddenImports: [
      "@msheet/grid-layout",
    ],
  },
  {
    name: "app overlay renderer view-model boundary",
    reason: "should consume renderer overlay view models through apps/msheet/src/ui/spreadsheet-ui-renderer.ts and avoid sheet layout derivation in React overlays.",
    files: collectAppOverlayAndMenuSourceFiles(),
    forbiddenImports: [
      "@msheet/grid-layout",
      "@msheet/renderer",
      "./spreadsheet-ui-layout",
      "../spreadsheet-ui-layout",
      "./layout/sheet-layout",
      "../layout/sheet-layout",
    ],
  },
  {
    name: "app overlay sheet-geometry derivation boundary",
    reason: "grid-adjacent DOM overlays should render session/renderer view models and must not recompute sheet geometry, pane placement, table membership, or filter visibility in React.",
    files: collectAppOverlayAndMenuSourceFiles(),
    forbiddenText: [
      {
        name: "layout helper call",
        pattern: /\b(?:getCellLayoutRect|getBoundsLayoutRect|getBoundsSideLayoutRect|normalizeBounds)\s*\(/,
      },
      {
        name: "renderer geometry field",
        pattern: /\b(?:columnBoundaries|rowBoundaries|visibleWindow|renderTransaction|sheetSurfaceRect|frozenRows|frozenColumns|scrollLeft|scrollTop)\b/,
      },
      {
        name: "spreadsheet semantic derivation helper",
        pattern: /\b(?:findActiveTable|getTableBounds|getWorksheetFilterRegionsForSheet|worksheetFilterTargetsEqual)\s*\(/,
      },
      {
        name: "raw table range derivation",
        pattern: /\b[A-Za-z_$][\w$]*\.range\s*\.\s*(?:start|end)\s*\.\s*(?:row|col)\b/,
      },
      {
        name: "raw sheet visibility state",
        pattern: /\b(?:filteredRows|hiddenRows|hiddenColumns)\b/,
      },
    ],
  },
  {
    name: "app store runtime direction boundary",
    reason: "spreadsheet-runtime should stay below the Zustand store and store helper modules.",
    files: [
      "apps/msheet/src/store/spreadsheet-runtime.ts",
    ],
    forbiddenImports: [
      "./grid-read-model",
      "./selectors",
      "./spreadsheet-store",
      "./spreadsheet-store-types",
    ],
  },
  {
    name: "app UI selector boundary",
    reason: "should read live session details through store selector/helper modules.",
    files: collectAppUiSourceFiles(),
    forbiddenImports: [
      "../store/spreadsheet-runtime",
    ],
  },
  {
    name: "app UI direct store access boundary",
    reason: "should keep imperative store reads in focused UI hooks/helpers instead of render components.",
    files: collectAppUiComponentFiles(),
    forbiddenImports: [
      "../store",
      "../../store",
    ],
    forbiddenText: [
      {
        name: "useSpreadsheetStore.getState()",
        pattern: /useSpreadsheetStore\s*\.\s*getState\s*\(/,
      },
      {
        name: "useSpreadsheetStore.subscribe()",
        pattern: /useSpreadsheetStore\s*\.\s*subscribe\s*\(/,
      },
    ],
  },
  {
    name: "app command descriptor crossing boundary",
    reason: "should send spreadsheet settings, custom-color, history, and clipboard mutations through session command descriptors instead of direct app-side session mutation calls.",
    files: collectAppUiSourceFiles(),
    forbiddenText: [
      {
        name: "direct session command-descriptor mutation",
        pattern: /(?:\bgetSession\(\)|\bgetBinding\(\)\.session|\bsession)\s*\.\s*(?:applyFormulaAutocomplete|applyFormulaSignatureOption|clearReferenceHighlightSource|commitEdit|copy|cut|doubleClickCell|handleFormulaAssistKey|paste|pasteText|pasteSpecial|redo|rememberCustomColor|setEditValue|setEditorSelection|setFormulaAutocompleteIndex|setFormulaSignatureOptionIndex|setReferenceHighlightSource|setSettings|startEditing|undo)\s*\(/,
      },
    ],
  },
  {
    name: "session/renderer view-model command descriptor boundary",
    reason: "should expose spreadsheet behavior as command descriptors under commands, not callback actions.",
    files: collectCommandDescriptorModelSurfaceFiles(),
    forbiddenText: [
      {
        name: "actions field",
        pattern: /\bactions\s*:/,
      },
    ],
  },
];

const appStoreAllowedFiles = [
  "apps/msheet/src/store/display-language-model.ts",
  "apps/msheet/src/store/display-language-persistence.ts",
  "apps/msheet/src/store/grid-focus-model.ts",
  "apps/msheet/src/store/grid-renderer-runtime-binding.ts",
  "apps/msheet/src/store/persistence.ts",
  "apps/msheet/src/store/spreadsheet-runtime.ts",
  "apps/msheet/src/store/spreadsheet-session-runtime-binding.ts",
  "apps/msheet/src/store/spreadsheet-store-types.ts",
  "apps/msheet/src/store/spreadsheet-store.ts",
];

function repoPath(...parts) {
  return path.join(repoRoot, ...parts);
}

function relativeRepoPath(filePath) {
  return path.relative(repoRoot, filePath).split(path.sep).join("/");
}

function isInside(child, parent) {
  const relative = path.relative(parent, child);
  return relative === "" || (!relative.startsWith("..") && !path.isAbsolute(relative));
}

function collectSourceFiles(root) {
  const files = [];

  function walk(dir) {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      if (entry.isDirectory()) {
        if (!IGNORED_DIRS.has(entry.name)) {
          walk(path.join(dir, entry.name));
        }
        continue;
      }

      if (entry.isFile() && SOURCE_EXTENSIONS.has(path.extname(entry.name))) {
        files.push(path.join(dir, entry.name));
      }
    }
  }

  walk(root);
  return files;
}

function collectRepoSourceFiles() {
  const files = [];
  const ignoredDirs = new Set(["node_modules", "dist"]);

  function walk(dir) {
    if (!fs.existsSync(dir)) return;

    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      if (entry.isDirectory()) {
        if (!ignoredDirs.has(entry.name)) {
          walk(path.join(dir, entry.name));
        }
        continue;
      }

      if (entry.isFile() && SOURCE_EXTENSIONS.has(path.extname(entry.name))) {
        files.push(path.join(dir, entry.name));
      }
    }
  }

  walk(repoPath("apps"));
  walk(repoPath("packages"));
  return files;
}

function matchesSpecifier(specifier, forbidden) {
  return specifier === forbidden || specifier.startsWith(`${forbidden}/`);
}

function extractImports(source) {
  const specifiers = [];
  IMPORT_RE.lastIndex = 0;

  let match;
  while ((match = IMPORT_RE.exec(source)) !== null) {
    const specifier = match[1] ?? match[2] ?? match[3];
    if (specifier) specifiers.push(specifier);
  }

  return specifiers;
}

function extractReexports(source) {
  const specifiers = [];
  REEXPORT_RE.lastIndex = 0;

  let match;
  while ((match = REEXPORT_RE.exec(source)) !== null) {
    const specifier = match[1];
    if (specifier) specifiers.push(specifier);
  }

  return specifiers;
}

function checkSourceRule(rule, issues) {
  const root = repoPath(rule.root);
  for (const file of collectSourceFiles(root)) {
    const relativeFile = relativeRepoPath(file);
    if ((rule.ignoredPaths ?? []).some((ignoredPath) => (
      relativeFile === ignoredPath || relativeFile.startsWith(`${ignoredPath}/`)
    ))) {
      continue;
    }

    const source = fs.readFileSync(file, "utf8");
    for (const specifier of extractImports(source)) {
      for (const forbidden of rule.forbiddenImports) {
        if (matchesSpecifier(specifier, forbidden)) {
          issues.push(
            `${relativeRepoPath(file)} imports "${specifier}", but ${rule.name} must not depend on "${forbidden}".`,
          );
        }
      }

      if (specifier.startsWith(".")) {
        const resolved = path.resolve(path.dirname(file), specifier);
        if (!isInside(resolved, root)) {
          issues.push(
            `${relativeRepoPath(file)} imports "${specifier}", which escapes ${rule.root}.`,
          );
        }
      }
    }

    for (const textRule of rule.forbiddenText ?? []) {
      if (textRule.pattern.test(source)) {
        issues.push(
          `${relativeRepoPath(file)} references ${textRule.name}, which is outside ${rule.name}'s headless boundary.`,
        );
      }
    }
  }
}

function checkManifestRule(rule, issues) {
  const manifestPath = repoPath(rule.manifest);
  const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
  const sections = ["dependencies", "peerDependencies", "optionalDependencies"];

  for (const section of sections) {
    const dependencies = manifest[section] ?? {};
    for (const forbidden of rule.forbiddenDependencies) {
      if (Object.prototype.hasOwnProperty.call(dependencies, forbidden)) {
        issues.push(
          `${rule.manifest} lists "${forbidden}" in ${section}, but ${rule.name} must not depend on it.`,
        );
      }
    }
  }

  const exports = manifest.exports ?? {};
  if (rule.allowedExports) {
    const allowedExports = new Set(rule.allowedExports);
    for (const exportKey of Object.keys(exports)) {
      if (!allowedExports.has(exportKey)) {
      issues.push(
          `${rule.manifest} exports "${exportKey}", but ${rule.name} should only expose: ${rule.allowedExports.join(", ")}.`,
      );
    }
  }
  }
}

function checkImportSurfaceRules(rules, issues) {
  const sourceFiles = collectRepoSourceFiles();
  for (const file of sourceFiles) {
    const source = fs.readFileSync(file, "utf8");
    for (const specifier of extractImports(source)) {
      for (const rule of rules) {
        if (
          specifier === rule.packageName
          || specifier.startsWith(`${rule.packageName}/`)
        ) {
          const allowed = rule.allowedSpecifiers.includes(specifier);
          if (!allowed) {
            issues.push(
              `${relativeRepoPath(file)} imports "${specifier}", but ${rule.packageName} should be consumed through: ${rule.allowedSpecifiers.join(", ")}.`,
            );
          }
        }
      }
    }
  }
}

function checkReexportSurfaceRules(rules, issues) {
  for (const rule of rules) {
    const file = repoPath(rule.file);
    const source = fs.readFileSync(file, "utf8");

    for (const specifier of extractReexports(source)) {
      for (const forbidden of rule.forbiddenSpecifiers) {
        if (matchesSpecifier(specifier, forbidden)) {
          issues.push(
            `${rule.file} re-exports "${specifier}", but ${rule.reason}`,
          );
        }
      }
    }
  }
}

function checkExplicitFileImportRules(rules, issues) {
  for (const rule of rules) {
    for (const relativeFile of rule.files) {
      const file = repoPath(relativeFile);
      const source = fs.readFileSync(file, "utf8");
      for (const specifier of extractImports(source)) {
        for (const forbidden of rule.forbiddenImports ?? []) {
          if (matchesSpecifier(specifier, forbidden)) {
            issues.push(
              `${relativeFile} imports "${specifier}", but ${rule.name} ${rule.reason}`,
            );
          }
        }
      }

      for (const textRule of rule.forbiddenText ?? []) {
        if (textRule.pattern.test(source)) {
          issues.push(
            `${relativeFile} references ${textRule.name}, but ${rule.name} ${rule.reason}`,
          );
        }
      }
    }
  }
}

function checkAppStoreAllowlist(issues) {
  const allowed = new Set(appStoreAllowedFiles);
  const actual = collectSourceFiles(repoPath("apps/msheet/src/store"))
    .map(relativeRepoPath)
    .sort();

  for (const file of actual) {
    if (!allowed.has(file)) {
      issues.push(
        `${file} is not in the app store allowlist. apps/msheet/src/store should stay limited to runtime composition, persistence/bootstrap, snapshot mirroring, display-language state, focus glue, and runtime bindings.`,
      );
    }
  }

  for (const file of appStoreAllowedFiles) {
    if (!fs.existsSync(repoPath(file))) {
      issues.push(
        `${file} is listed in the app store allowlist but does not exist.`,
      );
    }
  }
}

function checkWorkbookRuntimeFeatureBoundaries(issues) {
  const featureRoot = repoPath("packages/workbook-runtime/src/features");
  const forbiddenModules = new Set([
    "packages/workbook-runtime/src/internal/version-store",
    "packages/workbook-runtime/src/internal/command-coordinator",
    "packages/workbook-runtime/src/WorkbookRuntime",
    "packages/workbook-runtime/src/index",
    "packages/workbook-runtime/src/create-workbook-runtime",
    "packages/workbook-runtime/src/export-workbook-document",
    "packages/workbook-runtime/src/decode-document-sheets",
    "packages/workbook-runtime/src/decode-document-objects",
    "packages/workbook-runtime/src/decode-document-authored",
    "packages/workbook-runtime/src/prepare-workbook-document",
    "packages/workbook-runtime/src/prepare-data-validation-edit",
    "packages/workbook-runtime/src/prepare-outline-edit",
    "packages/workbook-runtime/src/prepare-visual-object-edit",
    "packages/workbook-runtime/src/prepare-slicer-deletion",
    "packages/workbook-runtime/src/prepare-slicer-creation",
    "packages/workbook-runtime/src/prepare-slicer-selection",
    "packages/workbook-runtime/src/prepare-slicer-connections",
    "packages/workbook-runtime/src/prepare-slicer-presentation",
    "packages/workbook-runtime/src/reconstruct-document-pivots",
    "packages/workbook-runtime/src/reconstruct-document-formulas",
    "packages/workbook-runtime/src/reconstruct-document-visibility",
    "packages/workbook-runtime/src/reconstruct-document-results",
    "packages/workbook-runtime/src/restore-document-identities",
    "packages/workbook-runtime/src/prepare-command",
    "packages/workbook-runtime/src/prepare-calculated-state",
    "packages/workbook-runtime/src/remove-calculation-sheet",
    "packages/workbook-runtime/src/prepare-pivot-order",
    "packages/workbook-runtime/src/prepare-pivot-refresh",
    "packages/workbook-runtime/src/prepare-pivot-installation",
    "packages/workbook-runtime/src/prepare-settled-pivot-refresh",
    "packages/workbook-runtime/src/prepare-automatic-pivot-refresh",
    "packages/workbook-runtime/src/prepare-pivot-source-revisions",
    "packages/workbook-runtime/src/prepare-sheet-deletion",
    "packages/workbook-runtime/src/prepare-sort",
    "packages/workbook-runtime/src/prepare-table-row-resize",
    "packages/workbook-runtime/src/prepare-structural-sheet-base",
    "packages/workbook-runtime/src/prepare-structural-workbook-base",
    "packages/workbook-runtime/src/prepare-table-column-resize",
    "packages/workbook-runtime/src/prepare-pivot-creation",
    "packages/workbook-runtime/src/prepare-pivot-definition-edit",
    "packages/workbook-runtime/src/prepare-pivot-deletion",
    "packages/workbook-runtime/src/prepare-pivot-movement",
    "packages/workbook-runtime/src/prepare-pivot-source-edit",
    "packages/workbook-runtime/src/prepare-workbook-candidate",
    "packages/workbook-runtime/src/prepare-conditional-format-edit",
    "packages/workbook-runtime/src/prepare-pivot-format-scopes",
    "packages/workbook-runtime/src/create-candidate-format-reader",
    "packages/workbook-runtime/src/create-candidate-validation-list-reader",
    "packages/workbook-runtime/src/create-candidate-validation-formula-reader",
    "packages/workbook-runtime/src/validate-command-writes",
    "packages/workbook-runtime/src/create-workbook-snapshot",
    "packages/workbook-runtime/src/create-candidate-chart-reader",
    "packages/workbook-runtime/src/read-candidate-chart-vectors",
    "packages/workbook-runtime/src/read-candidate-chart-matrix",
    "packages/workbook-runtime/src/read-candidate-table-chart",
    "packages/workbook-runtime/src/read-candidate-range-chart",
    "packages/workbook-runtime/src/read-candidate-named-chart",
    "packages/workbook-runtime/src/read-candidate-chart-source",
    "packages/workbook-runtime/src/read-candidate-chart-series-name",
    "packages/workbook-runtime/src/read-candidate-indexed-chart-series",
    "packages/workbook-runtime/src/read-candidate-chart-categories",
    "packages/workbook-runtime/src/read-candidate-chart-data",
    "packages/workbook-runtime/src/read-candidate-pivot-chart",
    "packages/workbook-runtime/src/create-candidate-chart-visibility",
    "packages/workbook-runtime/src/read-workbook-chart-data",
    "packages/workbook-runtime/src/read-candidate-explicit-chart-series",
  ].map(value => repoPath(value)));
  for (const file of collectSourceFiles(featureRoot)) {
    const source = fs.readFileSync(file, "utf8");
    for (const specifier of extractImports(source)) {
      if (specifier === "@msheet/workbook-runtime" || specifier.startsWith("@msheet/workbook-runtime/")) {
        issues.push(`${relativeRepoPath(file)} imports workbook lifecycle authority through the package surface; features must use scoped preparation inputs.`);
      }
      if (!specifier.startsWith(".")) continue;
      const resolved = path.resolve(path.dirname(file), specifier).replace(/\.(?:ts|tsx|mts|cts)$/, "");
      if (forbiddenModules.has(resolved)) {
        issues.push(`${relativeRepoPath(file)} imports workbook lifecycle authority; features must use scoped preparation inputs.`);
      }
    }
    if (/\b(?:WorkbookState|AuthoredWorkbook)\b/.test(source)) {
      issues.push(`${relativeRepoPath(file)} depends on the complete workbook aggregate; pass explicit feature queries or scoped inputs instead.`);
    }
  }
}

const issues = [];
for (const rule of sourceRules) {
  checkSourceRule(rule, issues);
}
for (const rule of manifestRules) {
  checkManifestRule(rule, issues);
}
checkImportSurfaceRules(importSurfaceRules, issues);
checkReexportSurfaceRules(reexportSurfaceRules, issues);
checkExplicitFileImportRules(appUiFacadeRules, issues);
checkAppStoreAllowlist(issues);
checkWorkbookRuntimeFeatureBoundaries(issues);

if (issues.length > 0) {
  console.error("Package boundary check failed:");
  for (const issue of issues) {
    console.error(`- ${issue}`);
  }
  process.exit(1);
}

console.log("Package boundary check passed.");
