import {retiredWorkbookSources} from "./retired-workbook-sources.mjs";
import fs from "node:fs";
import path from "node:path";
import {fileURLToPath} from "node:url";
import {createHash} from "node:crypto";
import ts from "typescript";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
function testFiles(directory) {
  return fs.readdirSync(directory, {withFileTypes: true}).flatMap(entry => {
    if (entry.name.startsWith(".") || ["node_modules", "dist", "coverage"].includes(entry.name)) return [];
    const absolute = path.join(directory, entry.name);
    return entry.isDirectory() ? testFiles(absolute) : /\.(?:test|spec)\.tsx?$/.test(entry.name) ? [absolute] : [];
  }).sort();
}
function declarationKind(expression) {
  if (ts.isIdentifier(expression)) return ["it", "test", "describe"].includes(expression.text) ? expression.text : null;
  if (ts.isPropertyAccessExpression(expression)) return declarationKind(expression.expression);
  if (ts.isCallExpression(expression) || ts.isTaggedTemplateExpression(expression)) return declarationKind(expression.expression ?? expression.tag);
  return null;
}
function declarationName(expression) {
  if (ts.isIdentifier(expression)) return expression.text;
  if (ts.isPropertyAccessExpression(expression)) return `${declarationName(expression.expression)}.${expression.name.text}`;
  if (ts.isCallExpression(expression)) return `${declarationName(expression.expression)}(...)`;
  if (ts.isTaggedTemplateExpression(expression)) return `${declarationName(expression.tag)}\`...\``;
  return "unknown";
}
function inventory(absolute, archivedText) {
  const file = path.relative(root, absolute), text = archivedText ?? fs.readFileSync(absolute, "utf8");
  const source = ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true);
  const tests = [];
  function visit(node, suites = []) {
    if (ts.isCallExpression(node)) {
      const kind = declarationKind(node.expression), title = node.arguments[0];
      const callback = node.arguments.find(argument => ts.isArrowFunction(argument) || ts.isFunctionExpression(argument));
      if (kind && title && callback) {
        const name = ts.isStringLiteralLike(title) ? title.text : title.getText(source);
        if (kind !== "describe") {
          const body = callback.getText(source);
          const commands = new Set(), calls = new Set();
          function collect(child) {
            if (ts.isPropertyAssignment(child) && child.name.getText(source) === "kind" && ts.isStringLiteralLike(child.initializer)
              && /^[a-zA-Z]+\.[a-zA-Z]+$/.test(child.initializer.text)) commands.add(child.initializer.text);
            if (ts.isCallExpression(child) && ts.isPropertyAccessExpression(child.expression)) calls.add(child.expression.name.text);
            ts.forEachChild(child, collect);
          }
          collect(callback);
          tests.push({title: [...suites, name].join(" > "), line: source.getLineAndCharacterOfPosition(node.getStart(source)).line + 1,
            declaration: declarationName(node.expression), bodySha256: createHash("sha256").update(body).digest("hex"),
            commands: [...commands].sort(), calls: [...calls].sort()});
        }
        ts.forEachChild(callback.body, child => visit(child, kind === "describe" ? [...suites, name] : suites));
        return;
      }
    }
    ts.forEachChild(node, child => visit(child, suites));
  }
  visit(source);
  return {file, sourceSha256: createHash("sha256").update(text).digest("hex"), tests};
}
export function auditWorkbookParity() {
const baseline = [...retiredWorkbookSources].filter(([file]) => /\.(?:test|spec)\.tsx?$/.test(file))
  .sort(([a], [b]) => a.localeCompare(b)).map(([file, text]) => inventory(path.join(root, file), text));
// Some legacy workbook helpers now belong to independent domain packages, and
// historical native-document compatibility belongs to the native format adapter.
// Persistence scheduling and backend effects belong to the app host.
// Inventory their tests at the owning layer rather than copying them into the
// runtime solely to make the evidence checker see them.
const replacement = ["packages/workbook-runtime/src", "packages/core/src", "packages/pivot/src", "packages/data-validation/src", "packages/msheet-format/src", "packages/session/src/__tests__/legacy-parity",
  "apps/msheet/src/browser-persistence/__tests__/legacy-parity"]
  .flatMap(directory => testFiles(path.join(root, directory))).map(file => inventory(file));
return {
  scope: "Static legacy and replacement test-declaration inventory. A declaration is not an executed parameterized case or proof of semantic parity. Calls/commands are direct syntax only; helpers and computed arguments need manual review.",
  auditRule: "Map each baseline behavior to reviewed replacement evidence or an explicit architectural migration before retiring its legacy suite. Matching titles, calls, hashes or command names alone do not establish coverage.",
  counts: {legacyFiles: baseline.length, legacyDeclarations: baseline.reduce((n, file) => n + file.tests.length, 0),
    replacementFiles: replacement.length, replacementDeclarations: replacement.reduce((n, file) => n + file.tests.length, 0)},
  baseline, replacement,
};
}
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url))
  console.log(JSON.stringify(auditWorkbookParity(), null, 2));
