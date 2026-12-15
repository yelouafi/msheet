import ts from "typescript";
import {existsSync, readFileSync} from "node:fs";
import {dirname, join, resolve} from "node:path";
import {fileURLToPath} from "node:url";
import {spawnSync} from "node:child_process";
import {changedFiles, isLintableTestFile, parseBaseFlag} from "./changed-files.mjs";
import {root} from "./workspaces.mjs";

// Test-smell lint. Rules:
//   vacuous-every      expect(x.every(..)).toBe(true) / expect(x.some(..)).toBe(false) with no assertion on x's size or contents
//   spy-only           every assertion in a test is a mock/spy call assertion
//   no-assertion       a test with no assertion (directly or through an assertion helper)
//   dead-legacy-mock   vi.mock of the removed "@msheet/workbook" module
//   focused-or-skipped .only / .skip / .todo / xit / fit and friends
// Opt out with `// lint-tests-disable <rule-id>: <reason>` on the line before the finding.

export const rules = ["vacuous-every", "spy-only", "no-assertion", "dead-legacy-mock", "focused-or-skipped"];

const TEST_FNS = new Set(["it", "test"]);
const SUITE_FNS = new Set(["describe"]);
const ASSERT_HELPER = /^(assert|expect|verify|check|run.*Case|run.*Audit)/i;
// Spy assertions that check only that/how often a mock ran. Argument- and result-checking matchers
// (toHaveBeenCalledWith, toHaveReturnedWith, ...) verify data, so they do not make a test spy-only.
const SPY_COUNT_MATCHER = /^(toHaveBeenCalled|toHaveBeenCalledOnce|toHaveBeenCalledTimes|toBeCalled|toBeCalledTimes|toHaveReturned|toHaveReturnedTimes)$/;
const SPY_MATCHER = /^(toHaveBeen|toBeCalled|toHaveReturned|toHaveLastReturned|toHaveNthReturned|toHaveLastCalled|toHaveNthCalled)/;
const MODIFIERS = new Set(["not", "resolves", "rejects"]);

const calleeName = call => {
  const e = call.expression;
  if (ts.isIdentifier(e)) return e.text;
  if (ts.isPropertyAccessExpression(e)) return e.name.text;
  return undefined;
};
const rootIdentifier = node => {
  let current = node;
  for (;;) {
    if (ts.isPropertyAccessExpression(current) || ts.isElementAccessExpression(current) || ts.isNonNullExpression(current) || ts.isParenthesizedExpression(current)) current = current.expression;
    else if (ts.isCallExpression(current)) current = current.expression;
    else return ts.isIdentifier(current) ? current.text : undefined;
  }
};

// Name of a `it`/`test`/`describe`-style call with its modifiers: it.only -> {base: "it", modifiers: ["only"]}.
function testCallInfo(call) {
  let e = call.expression;
  // it.each(table)(name, fn)
  if (ts.isCallExpression(e)) e = e.expression;
  const modifiers = [];
  while (ts.isPropertyAccessExpression(e)) { modifiers.unshift(e.name.text); e = e.expression; }
  return ts.isIdentifier(e) ? {base: e.text, modifiers} : undefined;
}

// Functions/consts defined in a source file: `locals` is every defined name, `asserting` those whose
// body asserts, directly or through another asserting function.
function assertingNames(sf) {
  const defs = new Map();
  const visit = node => {
    let name, body;
    if (ts.isFunctionDeclaration(node) && node.name && node.body) { name = node.name.text; body = node; }
    else if (ts.isVariableDeclaration(node) && ts.isIdentifier(node.name) && node.initializer && (ts.isArrowFunction(node.initializer) || ts.isFunctionExpression(node.initializer))) { name = node.name.text; body = node.initializer; }
    if (name) defs.set(name, body);
    ts.forEachChild(node, visit);
  };
  visit(sf);
  const asserting = new Set(), locals = new Set(defs.keys());
  for (let grew = true; grew;) {
    grew = false;
    for (const [name, body] of defs) {
      if (asserting.has(name)) continue;
      if (containsAssertion(body, {asserting, locals})) { asserting.add(name); grew = true; }
    }
  }
  return {asserting, locals};
}

// ctx: {asserting, locals}. A helper defined in this file (or resolved from a relative import) counts
// only if its body really asserts; a name match is enough only for helpers we cannot see.
function isAssertionCall(call, ctx) {
  const e = call.expression;
  const name = calleeName(call);
  if (name === undefined) return false;
  if (ts.isIdentifier(e) && (e.text === "expect" || e.text === "expectTypeOf" || e.text === "assert" || e.text === "fail")) return true;
  if (ts.isPropertyAccessExpression(e)) {
    const base = rootIdentifier(e);
    if (base === "expect" || base === "assert" || base === "expectTypeOf") return true;
  }
  if (ctx.locals.has(name)) return ctx.asserting.has(name);
  return ASSERT_HELPER.test(name);
}

// A nested closure contributes its assertions only if it can run: it is passed to/invoked by a call,
// or its name is referenced elsewhere in the body. A bare or never-referenced closure does not count.
function closureCanRun(fn, root) {
  const parent = fn.parent;
  if (ts.isParenthesizedExpression(parent) && ts.isCallExpression(parent.parent) && parent.parent.expression === parent) return true;
  if (ts.isCallExpression(parent)) return true;
  if (ts.isExpressionStatement(parent)) return false;
  let name;
  if (ts.isFunctionDeclaration(fn) && fn.name) name = fn.name.text;
  else if (ts.isVariableDeclaration(parent) && ts.isIdentifier(parent.name)) name = parent.name.text;
  if (!name) return true;
  let uses = 0;
  const visit = n => {
    if (ts.isIdentifier(n) && n.text === name) uses += 1;
    ts.forEachChild(n, visit);
  };
  visit(root);
  return uses >= 2;
}

function containsAssertion(node, ctx, predicate = isAssertionCall) {
  let found = false;
  const root = ts.isFunctionLike(node) && node.body ? node.body : node;
  const visit = n => {
    if (found) return;
    if (n !== root && ts.isFunctionLike(n) && !closureCanRun(n, root)) return;
    if (ts.isCallExpression(n) && predicate(n, ctx)) { found = true; return; }
    ts.forEachChild(n, visit);
  };
  visit(root);
  return found;
}

// All `expect(arg).<modifiers>.<matcher>(args)` chains inside a node.
function expectChains(node) {
  const chains = [];
  const visit = n => {
    if (ts.isCallExpression(n) && ts.isIdentifier(n.expression) && n.expression.text === "expect") {
      let outer = n, negated = false, matcher, matcherCall;
      for (;;) {
        const parent = outer.parent;
        if (ts.isPropertyAccessExpression(parent) && parent.expression === outer) {
          if (parent.name.text === "not") negated = !negated;
          matcher = parent.name.text;
          outer = parent;
          if (ts.isCallExpression(outer.parent) && outer.parent.expression === outer && !MODIFIERS.has(matcher)) { matcherCall = outer.parent; break; }
        } else break;
      }
      chains.push({expectCall: n, arg: n.arguments[0], negated, matcher: MODIFIERS.has(matcher) ? undefined : matcher, matcherCall});
    }
    ts.forEachChild(n, visit);
  };
  visit(node);
  return chains;
}

const isBool = (node, value) => node && (value ? node.kind === ts.SyntaxKind.TrueKeyword : node.kind === ts.SyntaxKind.FalseKeyword);
const numberOf = node => node && ts.isNumericLiteral(node) ? Number(node.text) : undefined;

// The boolean the chain asserts about its argument, or undefined when it asserts something else.
function assertedBoolean(chain) {
  const arg0 = chain.matcherCall?.arguments[0];
  let truthy;
  if (chain.matcher === "toBe" || chain.matcher === "toEqual" || chain.matcher === "toStrictEqual") {
    if (isBool(arg0, true)) truthy = true;
    else if (isBool(arg0, false)) truthy = false;
  } else if (chain.matcher === "toBeTruthy") truthy = true;
  else if (chain.matcher === "toBeFalsy") truthy = false;
  if (truthy === undefined) return undefined;
  return chain.negated ? !truthy : truthy;
}

// Vacuous: every() asserted true or some() asserted false both hold on an empty collection.
// A leading `!` flips the call's outcome: expect(!xs.every(p)).toBe(true) means "some element fails p"
// (fails on empty, fine); expect(!xs.some(p)).toBe(true) holds on empty (vacuous).
function vacuousOutcome(arg, chain) {
  let call = arg, flipped = false;
  while (ts.isParenthesizedExpression(call) || (ts.isPrefixUnaryExpression(call) && call.operator === ts.SyntaxKind.ExclamationToken)) {
    if (ts.isPrefixUnaryExpression(call)) flipped = !flipped;
    call = call.operand ?? call.expression;
  }
  if (!ts.isCallExpression(call) || !ts.isPropertyAccessExpression(call.expression)) return undefined;
  const method = call.expression.name.text;
  if (method !== "every" && method !== "some") return undefined;
  let outcome = assertedBoolean(chain);
  if (outcome === undefined) return undefined;
  if (flipped) outcome = !outcome;
  const vacuous = method === "every" ? outcome === true : outcome === false;
  return vacuous ? {call, method} : undefined;
}

const isEmptyArray = node => node && ts.isArrayLiteralExpression(node) && node.elements.length === 0;
const isNonEmptyArray = node => node && ts.isArrayLiteralExpression(node) && node.elements.length > 0;

// Does `other` prove the collection non-empty? Only guards that fail on an empty collection count;
// toBeDefined/toBeTruthy/toBe(0)/>=0/toEqual([]) hold for empty and do not.
function guardsNonEmpty(other, text, sf) {
  if (!other.arg || !other.matcher) return false;
  const t = other.arg.getText(sf);
  const isLength = t === `${text}.length` || t === `${text}.size` || t === `Object.keys(${text}).length` || (t.startsWith(`${text}.`) && /\.(length|size)$/.test(t));
  const isCollection = t === text || (t.startsWith(`${text}.`) && !isLength);
  if (!isLength && !isCollection) return false;
  // Another every()/some() over the same receiver is itself vacuous on an empty collection.
  if (isCollection && /^(every|some)\b/.test(t.slice(text.length + 1))) return false;
  const arg0 = other.matcherCall?.arguments[0], n = numberOf(arg0), neg = other.negated;
  const m = other.matcher;
  if (isLength) {
    if (m === "toBe" || m === "toEqual" || m === "toStrictEqual") return neg ? n === 0 : n !== undefined && n > 0;
    if (m === "toBeGreaterThan") return !neg && n !== undefined && n >= 0;
    if (m === "toBeGreaterThanOrEqual") return !neg && n !== undefined && n >= 1;
    if (m === "toBeTruthy") return !neg;
    if (m === "toBeFalsy") return neg;
    return false;
  }
  if (m === "toHaveLength") return neg ? n === 0 : arg0 !== undefined && n !== 0;
  if (m === "toEqual" || m === "toStrictEqual" || m === "toMatchObject") return neg ? isEmptyArray(arg0) : arg0 !== undefined && !isEmptyArray(arg0);
  if (m === "toContain" || m === "toContainEqual") return !neg;
  return false;
}

function lintTestBlock(sf, call, fn, ctx, report) {
  const chains = expectChains(fn);
  for (const chain of chains) {
    if (!chain.arg) continue;
    const vacuous = vacuousOutcome(chain.arg, chain);
    if (!vacuous) continue;
    const {call: inner, method} = vacuous;
    // some()==false is usually a meaningful absence check (`calls.some(c => c[0] === "x")`). Only
    // flag it for flag-reading predicates (`o => o.enabled`), the mirror image of every(o => !o.enabled).
    if (method === "some" && !isFlagPredicate(inner.arguments[0])) continue;
    const text = inner.expression.expression.getText(sf);
    // Testing-library getAll*/findAll* queries throw when nothing matches, so they cannot be empty.
    if (/\b(getAll|findAll)\w*\(/.test(text)) continue;
    if (!chains.some(other => other !== chain && guardsNonEmpty(other, text, sf))) report("vacuous-every", chain.expectCall, `${text}.${method}(..) passes on an empty collection; also assert it is non-empty (length > 0, non-empty toEqual/toContain)`);
  }
  const matchers = chains.map(chain => chain.matcher).filter(Boolean);
  if (matchers.length > 0 && matchers.length === chains.length && matchers.every(matcher => SPY_COUNT_MATCHER.test(matcher)) && !containsAssertion(fn, ctx, isNonExpectAssertion)) {
    report("spy-only", call, "every assertion only counts mock calls; also assert a returned value or resulting state");
  }
  if (!containsAssertion(fn, ctx) && !callsEnclosingParameter(call, fn) && !ctx.externalRunner) report("no-assertion", call, "test has no assertion (directly or through an assertion helper)");
}

function isFlagPredicate(callback) {
  if (!callback || !ts.isArrowFunction(callback) || ts.isBlock(callback.body)) return false;
  let body = callback.body;
  while (ts.isParenthesizedExpression(body)) body = body.expression;
  return ts.isIdentifier(body) || ts.isPropertyAccessExpression(body);
}

// A test body that calls a parameter of the function enclosing the test (a case callback)
// delegates its assertions to the caller.
function callsEnclosingParameter(testCall, fn) {
  const params = new Set();
  for (let parent = testCall.parent; parent; parent = parent.parent) {
    if (ts.isFunctionLike(parent)) for (const parameter of parent.parameters) if (ts.isIdentifier(parameter.name)) params.add(parameter.name.text);
  }
  let found = false;
  const visit = n => {
    if (found) return;
    if (ts.isCallExpression(n) && ts.isIdentifier(n.expression) && params.has(n.expression.text)) { found = true; return; }
    ts.forEachChild(n, visit);
  };
  visit(fn);
  return found;
}

// Assertion helper calls other than expect() count as value assertions for spy-only.
function isNonExpectAssertion(call, ctx) {
  if (!isAssertionCall(call, ctx)) return false;
  const e = call.expression;
  return !(ts.isIdentifier(e) && e.text === "expect") && !(ts.isPropertyAccessExpression(e) && rootIdentifier(e) === "expect");
}

function importedAssertingNames(sf, fileName, readFile) {
  const asserting = new Set(), locals = new Set();
  for (const statement of sf.statements) {
    if (!ts.isImportDeclaration(statement) || !ts.isStringLiteral(statement.moduleSpecifier) || !statement.moduleSpecifier.text.startsWith(".")) continue;
    const bindings = statement.importClause?.namedBindings;
    if (!bindings || !ts.isNamedImports(bindings)) continue;
    const spec = resolve(dirname(fileName), statement.moduleSpecifier.text.replace(/\.(js|jsx)$/, ""));
    const target = [`${spec}.ts`, `${spec}.tsx`, join(spec, "index.ts")].find(candidate => readFile(candidate) !== undefined);
    if (!target) continue;
    const imported = assertingNames(ts.createSourceFile(target, readFile(target), ts.ScriptTarget.Latest, true));
    for (const element of bindings.elements) {
      const original = (element.propertyName ?? element.name).text;
      if (imported.locals.has(original)) locals.add(element.name.text);
      if (imported.asserting.has(original)) asserting.add(element.name.text);
    }
  }
  return {asserting, locals};
}

// Returns [{rule, line, message}] for one test file.
export function lintSource(fileName, text, {readFile = file => existsSync(file) ? readFileSync(file, "utf8") : undefined} = {}) {
  const sf = ts.createSourceFile(fileName, text, ts.ScriptTarget.Latest, true, fileName.endsWith("x") ? ts.ScriptKind.TSX : ts.ScriptKind.TS);
  const lines = text.split("\n");
  const findings = [];
  // external-tests run a validator process whose exit status is the assertion.
  const own = assertingNames(sf), imported = importedAssertingNames(sf, fileName, readFile);
  const ctx = {asserting: new Set([...own.asserting, ...imported.asserting]), locals: new Set([...own.locals, ...imported.locals]), externalRunner: /[\\/]external-tests[\\/]/.test(fileName)};
  const report = (rule, node, message) => {
    const line = sf.getLineAndCharacterOfPosition(node.getStart(sf)).line + 1;
    const previous = lines[line - 2] ?? "";
    const disable = previous.match(/\/\/\s*lint-tests-disable\s+([\w-]+)\s*(?::\s*(\S.*))?$/);
    if (disable && disable[1] === rule) {
      if (disable[2]) return;
      findings.push({rule: "disable-needs-reason", line: line - 1, message: `lint-tests-disable ${rule} requires a reason: // lint-tests-disable ${rule}: <reason>`});
    }
    findings.push({rule, line, message});
  };
  const visit = node => {
    if (ts.isCallExpression(node)) {
      const info = testCallInfo(node);
      if (info) {
        const isTest = TEST_FNS.has(info.base), isSuite = SUITE_FNS.has(info.base);
        const focusModifier = info.modifiers.find(modifier => modifier === "only" || modifier === "skip" || modifier === "todo");
        if ((isTest || isSuite) && focusModifier) report("focused-or-skipped", node, `${info.base}.${focusModifier}`);
        else if (/^(xit|xtest|xdescribe|fit|fdescribe)$/.test(info.base) && info.modifiers.length === 0 && node.arguments[0] && ts.isStringLiteralLike(node.arguments[0])) report("focused-or-skipped", node, info.base);
        const fn = node.arguments.find(arg => ts.isArrowFunction(arg) || ts.isFunctionExpression(arg));
        if (isTest && fn && !focusModifier?.match(/todo/)) lintTestBlock(sf, node, fn, ctx, report);
      }
      const e = node.expression;
      if (ts.isPropertyAccessExpression(e) && ts.isIdentifier(e.expression) && e.expression.text === "vi" && (e.name.text === "mock" || e.name.text === "doMock")) {
        const spec = node.arguments[0];
        if (spec && ts.isStringLiteralLike(spec) && (spec.text === "@msheet/workbook" || spec.text.startsWith("@msheet/workbook/"))) report("dead-legacy-mock", node, `${spec.text} no longer exists; remove the mock`);
      }
    }
    ts.forEachChild(node, visit);
  };
  visit(sf);
  return findings.sort((a, b) => a.line - b.line);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const all = args.includes("--all");
  let files;
  if (all) {
    files = spawnSync("git", ["ls-files", "--cached", "--others", "--exclude-standard", "packages", "apps"], {cwd: root, encoding: "utf8"}).stdout.split("\n").filter(isLintableTestFile);
  } else {
    files = changedFiles(parseBaseFlag(args)).files.filter(isLintableTestFile);
  }
  files = files.filter(file => existsSync(join(root, file)));
  const counts = Object.fromEntries(rules.map(rule => [rule, 0]));
  let total = 0;
  for (const file of files) {
    for (const finding of lintSource(join(root, file), readFileSync(join(root, file), "utf8"))) {
      counts[finding.rule] = (counts[finding.rule] ?? 0) + 1;
      total += 1;
      console.log(`${file}:${finding.line}  ${finding.rule}  ${finding.message}`);
    }
  }
  console.log(`\nlint:tests: ${files.length} test file(s), ${total} finding(s)`);
  if (all) {
    for (const [rule, count] of Object.entries(counts)) console.log(`  ${rule}: ${count}`);
    process.exit(0);
  }
  process.exit(total > 0 ? 1 : 0);
}
