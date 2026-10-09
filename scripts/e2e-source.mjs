import ts from "typescript";

/** Bun can silently omit tests under .only, without a filtered-output count. */
export function findFocusedTests(source, fileName = "suite.ts") {
  const file = ts.createSourceFile(fileName, source, ts.ScriptTarget.Latest, true);
  const imports = new Set(), namespaces = new Set(), findings = [];
  for (const statement of file.statements) {
    if (!ts.isImportDeclaration(statement) || statement.moduleSpecifier.text !== "bun:test") continue;
    const bindings = statement.importClause?.namedBindings;
    if (bindings && ts.isNamedImports(bindings)) for (const binding of bindings.elements) {
      if (["test", "it", "describe"].includes((binding.propertyName ?? binding.name).text)) imports.add(binding.name.text);
    }
    if (bindings && ts.isNamespaceImport(bindings)) namespaces.add(bindings.name.text);
  }
  const root = node => {
    while (ts.isPropertyAccessExpression(node) || ts.isElementAccessExpression(node) || ts.isCallExpression(node) || ts.isParenthesizedExpression(node)) node = node.expression;
    return ts.isIdentifier(node) ? node.text : null;
  };
  const visit = node => {
    const focused = ts.isPropertyAccessExpression(node) && node.name.text === "only"
      || ts.isElementAccessExpression(node) && ts.isStringLiteralLike(node.argumentExpression) && node.argumentExpression.text === "only";
    if (focused && (imports.has(root(node)) || namespaces.has(root(node))))
      findings.push(file.getLineAndCharacterOfPosition(node.getStart(file)).line + 1);
    ts.forEachChild(node, visit);
  };
  visit(file);
  return findings;
}
