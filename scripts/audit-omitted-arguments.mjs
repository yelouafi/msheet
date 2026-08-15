import fs from "node:fs";
import path from "node:path";
import * as ts from "typescript";

const repoRoot = process.cwd();

const SPECIAL_FORM_EXCEPTIONS = new Map([
  [
    "lambda",
    "LAMBDA is a variadic special form: zero or more parameter-name bindings followed by a required calculation body. Its optional-looking parameter slot is not a skippable positional argument.",
  ],
]);

function repoPath(...parts) {
  return path.join(repoRoot, ...parts);
}

function relativeRepoPath(filePath) {
  return path.relative(repoRoot, filePath).split(path.sep).join("/");
}

function collectSignatureFiles() {
  const packagesRoot = repoPath("packages");
  const files = [];

  for (const entry of fs.readdirSync(packagesRoot, { withFileTypes: true })) {
    if (!entry.isDirectory() || !entry.name.startsWith("formula-pack-")) {
      continue;
    }

    const signatureFile = path.join(packagesRoot, entry.name, "src", "signatures.ts");
    if (fs.existsSync(signatureFile)) {
      files.push(signatureFile);
    }
  }

  return files.sort();
}

function propertyNameText(name) {
  if (
    ts.isIdentifier(name) ||
    ts.isStringLiteral(name) ||
    ts.isNumericLiteral(name)
  ) {
    return name.text;
  }
  return null;
}

function parseParameterExpression(expression) {
  if (!ts.isCallExpression(expression) || !ts.isIdentifier(expression.expression)) {
    return null;
  }

  const helperName = expression.expression.text;
  if (helperName !== "req" && helperName !== "opt") {
    return null;
  }

  const idArg = expression.arguments[0];
  return {
    id: idArg && ts.isStringLiteral(idArg) ? idArg.text : null,
    optional: helperName === "opt",
  };
}

function parseSignatureExpression(expression, localSignatures) {
  let allowOmittedArguments = false;
  let current = expression;

  if (
    ts.isCallExpression(current) &&
    ts.isIdentifier(current.expression) &&
    current.expression.text === "allowOmittedArguments"
  ) {
    allowOmittedArguments = true;
    current = current.arguments[0];
  }

  if (ts.isIdentifier(current) && localSignatures.has(current.text)) {
    const signature = localSignatures.get(current.text);
    return {
      ...signature,
      allowOmittedArguments: allowOmittedArguments || signature.allowOmittedArguments,
    };
  }

  if (
    !ts.isCallExpression(current) ||
    !ts.isIdentifier(current.expression) ||
    current.expression.text !== "sig"
  ) {
    return null;
  }

  const paramsArg = current.arguments[0];
  if (!paramsArg || !ts.isArrayLiteralExpression(paramsArg)) {
    return null;
  }

  const parameters = [];
  for (const element of paramsArg.elements) {
    const parameter = parseParameterExpression(element);
    if (!parameter) {
      return null;
    }
    parameters.push(parameter);
  }

  const repeatableParameterStart = (
    current.arguments[1] && ts.isNumericLiteral(current.arguments[1])
      ? Number(current.arguments[1].text)
      : undefined
  );

  return {
    parameters,
    repeatableParameterStart,
    allowOmittedArguments,
  };
}

function collectSignaturesFromFile(filePath) {
  const source = ts.createSourceFile(
    filePath,
    fs.readFileSync(filePath, "utf8"),
    ts.ScriptTarget.Latest,
    true,
    ts.ScriptKind.TS,
  );
  const localSignatures = new Map();
  const functions = [];

  for (const statement of source.statements) {
    if (!ts.isVariableStatement(statement)) {
      continue;
    }

    for (const declaration of statement.declarationList.declarations) {
      if (!ts.isIdentifier(declaration.name) || !declaration.initializer) {
        continue;
      }

      const signature = parseSignatureExpression(declaration.initializer, localSignatures);
      if (signature) {
        localSignatures.set(declaration.name.text, signature);
      }
    }
  }

  function visit(node) {
    if (ts.isPropertyAssignment(node)) {
      const id = propertyNameText(node.name);
      const signature = parseSignatureExpression(node.initializer, localSignatures);
      if (id && signature) {
        functions.push({
          id,
          file: relativeRepoPath(filePath),
          ...signature,
        });
      }
    }
    ts.forEachChild(node, visit);
  }

  visit(source);
  return functions;
}

function hasSkippedOptionalSlot(signature) {
  return signature.parameters.some((parameter, index) => (
    parameter.optional && index < signature.parameters.length - 1
  ));
}

const functions = collectSignatureFiles().flatMap(collectSignaturesFromFile);
const skippedOptionalCandidates = functions
  .filter(hasSkippedOptionalSlot)
  .sort((left, right) => left.id.localeCompare(right.id));

const ordinaryBlocked = skippedOptionalCandidates.filter((fn) => (
  !fn.allowOmittedArguments && !SPECIAL_FORM_EXCEPTIONS.has(fn.id)
));

const specialFormExceptions = skippedOptionalCandidates
  .filter((fn) => !fn.allowOmittedArguments && SPECIAL_FORM_EXCEPTIONS.has(fn.id))
  .map((fn) => ({
    id: fn.id,
    file: fn.file,
    reason: SPECIAL_FORM_EXCEPTIONS.get(fn.id),
  }));

const allowed = functions
  .filter((fn) => fn.allowOmittedArguments)
  .map((fn) => fn.id)
  .sort((left, right) => left.localeCompare(right));

const report = {
  scannedSignatureFiles: collectSignatureFiles().map(relativeRepoPath),
  skippedOptionalCandidates: skippedOptionalCandidates.length,
  allowOmittedArgumentsEnabled: allowed.length,
  ordinaryBlocked: ordinaryBlocked.map((fn) => ({
    id: fn.id,
    file: fn.file,
  })),
  specialFormExceptions,
};

console.log(JSON.stringify(report, null, 2));

if (ordinaryBlocked.length > 0) {
  process.exitCode = 1;
}
