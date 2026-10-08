import fs from "node:fs";
import path from "node:path";
import {fileURLToPath} from "node:url";
import ts from "typescript";

export function auditLegacyWorkbookImports(root) {
  const imports = [], manifests = [];
  const legacy = value => value === "@msheet/workbook" || value.startsWith("@msheet/workbook/");
  function responsibility(file) {
    if (/(?:^|\/)(?:__tests__|tests|external-tests|benchmarks|__benchmarks__)\//.test(file)) return "test-oracle-or-fixture";
    if (file.startsWith("packages/msheet-format/")) return "native-format-and-migration";
    if (file.startsWith("packages/workbook-xlsx/")) return "legacy-xlsx-adapter";
    if (file.startsWith("packages/workbook-io/")) return "legacy-io-contract";
    if (file.startsWith("packages/session/")) return "session-consumer";
    if (file.startsWith("apps/")) return "app-consumer";
    return "other-consumer";
  }
  function scanFile(absolute) {
    const file = path.relative(root, absolute).split(path.sep).join("/");
    const source = ts.createSourceFile(file, fs.readFileSync(absolute, "utf8"), ts.ScriptTarget.Latest, true);
    function record(node, specifier, syntax, bindings) {
      if (!legacy(specifier)) return;
      imports.push({file, line: source.getLineAndCharacterOfPosition(node.getStart(source)).line + 1,
        specifier, syntax, responsibility: responsibility(file), bindings});
    }
    function visit(node) {
      if ((ts.isImportDeclaration(node) || ts.isExportDeclaration(node)) && node.moduleSpecifier
        && ts.isStringLiteral(node.moduleSpecifier)) {
        const bindings = [], isImport = ts.isImportDeclaration(node);
        const clause = isImport ? node.importClause : node.exportClause;
        const typeOnly = isImport ? clause?.isTypeOnly : node.isTypeOnly;
        if (isImport && clause?.name) bindings.push({name: "default", kind: typeOnly ? "type" : "value"});
        const named = isImport ? clause?.namedBindings : clause;
        if (named && (ts.isNamedImports(named) || ts.isNamedExports(named)))
          for (const element of named.elements) bindings.push({name: (element.propertyName ?? element.name).text,
            kind: typeOnly || element.isTypeOnly ? "type" : "value"});
        else if (named || !isImport) bindings.push({name: "*", kind: typeOnly ? "type" : "value"});
        if (!clause && isImport) bindings.push({name: "(side effect)", kind: "value"});
        record(node, node.moduleSpecifier.text, isImport ? "import" : "export", bindings);
      } else if (ts.isImportEqualsDeclaration(node) && ts.isExternalModuleReference(node.moduleReference)
        && node.moduleReference.expression && ts.isStringLiteral(node.moduleReference.expression)) {
        record(node, node.moduleReference.expression.text, "import-equals", [{name: "*", kind: node.isTypeOnly ? "type" : "value"}]);
      } else if (ts.isImportTypeNode(node) && ts.isLiteralTypeNode(node.argument)
        && ts.isStringLiteral(node.argument.literal)) {
        record(node, node.argument.literal.text, "import-type", [{name: node.qualifier?.getText(source) ?? "*", kind: "type"}]);
      } else if (ts.isCallExpression(node) && node.arguments.length === 1 && ts.isStringLiteral(node.arguments[0])
        && (node.expression.kind === ts.SyntaxKind.ImportKeyword || ts.isIdentifier(node.expression) && node.expression.text === "require")) {
        record(node, node.arguments[0].text, "dynamic-import-or-require", [{name: "*", kind: "value"}]);
      }
      ts.forEachChild(node, visit);
    }
    visit(source);
  }
  function walk(directory) {
    for (const entry of fs.readdirSync(directory, {withFileTypes: true}).sort((a, b) => a.name.localeCompare(b.name))) {
      if (entry.name.startsWith(".") || ["node_modules", "dist", "coverage"].includes(entry.name)) continue;
      const absolute = path.join(directory, entry.name);
      if (entry.isDirectory()) walk(absolute);
      else if (entry.name === "package.json") {
        const json = JSON.parse(fs.readFileSync(absolute, "utf8"));
        if (typeof json.name === "string" && legacy(json.name))
          manifests.push({file: path.relative(root, absolute), package: json.name, section: "name", name: json.name});
        for (const section of ["dependencies", "devDependencies", "peerDependencies", "optionalDependencies"])
          for (const [name, version] of Object.entries(json[section] ?? {})) if (legacy(name))
            manifests.push({file: path.relative(root, absolute), package: json.name, section, name, version});
      } else if (/\.[cm]?[jt]sx?$/.test(entry.name)) scanFile(absolute);
    }
  }
  for (const directory of ["apps", "packages"]) walk(path.join(root, directory));
  return {
    scope: "Retired package presence, direct source import/export syntax and package manifests; value syntax is not proof of runtime reachability after bundling.",
    exclusions: "Hidden directories, node_modules, dist and coverage. Test classifications are path-based and include fixtures, not only differential oracles.",
    manifests, imports,
    retiredPaths: fs.existsSync(path.join(root, "packages/workbook")) ? ["packages/workbook"] : [],
  };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
  const report = auditLegacyWorkbookImports(root);
  if (process.argv.includes("--check-consumers")) {
    if (report.imports.length || report.manifests.length || report.retiredPaths.length) {
      console.error(JSON.stringify(report, null, 2));
      process.exitCode = 1;
    } else console.log("Legacy workbook retirement: package absent; 0 source imports and 0 manifest references.");
  } else console.log(JSON.stringify(report, null, 2));
}
