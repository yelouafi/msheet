import path from "node:path";
import ts from "typescript";

/** Only the coordinator may load publication authority. Type-only version and
 * history contracts remain usable by the runtime and its preparation modules. */
export function publicationBoundaryIssues(root, file, source) {
  const store = path.resolve(root, "packages/workbook-runtime/src/internal/version-store");
  const coordinator = path.resolve(root, "packages/workbook-runtime/src/internal/command-coordinator.ts");
  if (path.resolve(file) === coordinator) return [];
  const issues = [], tree = ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true);
  const check = literal => {
    if (!literal || !ts.isStringLiteralLike(literal)) return;
    const specifier = literal.text;
    const resolved = specifier.startsWith(".") ? path.resolve(path.dirname(file), specifier).replace(/\.(?:[cm]?[jt]sx?)$/, "") : "";
    if (resolved === store || /^@msheet\/workbook-runtime\/(?:src\/)?internal\/version-store(?:\.[cm]?[jt]s)?$/.test(specifier)) {
      const {line} = tree.getLineAndCharacterOfPosition(literal.getStart(tree));
      issues.push(`${path.relative(root, file)}:${line + 1} loads workbook publication authority; only the command coordinator may import version-store values.`);
    }
  };
  const visit = node => {
    if (ts.isImportDeclaration(node)) {
      const clause = node.importClause, bindings = clause?.namedBindings;
      const onlyTypes = clause?.isTypeOnly || !clause?.name && bindings && ts.isNamedImports(bindings)
        && bindings.elements.length > 0 && bindings.elements.every(item => item.isTypeOnly);
      if (!onlyTypes) check(node.moduleSpecifier);
    } else if (ts.isExportDeclaration(node)) {
      const clause = node.exportClause;
      const onlyTypes = node.isTypeOnly || clause && ts.isNamedExports(clause)
        && clause.elements.length > 0 && clause.elements.every(item => item.isTypeOnly);
      if (!onlyTypes) check(node.moduleSpecifier);
    } else if (ts.isImportEqualsDeclaration(node)) {
      if (!node.isTypeOnly && ts.isExternalModuleReference(node.moduleReference)) check(node.moduleReference.expression);
    } else if (ts.isCallExpression(node) && (node.expression.kind === ts.SyntaxKind.ImportKeyword
      || ts.isIdentifier(node.expression) && node.expression.text === "require")) check(node.arguments[0]);
    ts.forEachChild(node, visit);
  };
  visit(tree);
  return issues;
}
