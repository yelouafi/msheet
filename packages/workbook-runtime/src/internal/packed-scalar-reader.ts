import {ErrorType} from "@msheet/core/errors";
import type {DocumentValueFields} from "../model/document-value";
import type {Field, NodeShape, PackedGraph, Template} from "./packed-graph";

type Source = {readonly fixed: null | boolean | string} | {readonly number: number} | {readonly text: number};
type Plan = {readonly kind: "scalar"; readonly value: Source}
  | {readonly kind: "number"; readonly value: number}
  | {readonly kind: "error"; readonly type: Source; readonly message?: Source};

// A plan owns only immutable shape/index metadata. In particular it cannot keep
// a pack, a channel view, or a workbook version alive after its block is gone.
const plans = new WeakMap<Template, Plan | null>();
const errors = new Set<string>(Object.values(ErrorType));

function source(field: Field, type: "string" | "scalar"): Source | undefined {
  if (field[0] === 3) return {text: field[1]};
  if (field[0] !== 1) return undefined;
  const value = field[1];
  return type === "string"
    ? typeof value === "string" ? {fixed: value} : undefined
    : value === null || typeof value === "boolean" || typeof value === "string" ? {fixed: value} : undefined;
}

function record(node: NodeShape | undefined, names: readonly string[]): readonly Field[] | undefined {
  if (!node || node.length !== -1 || node.fields.length !== names.length) return undefined;
  const fields: Field[] = [];
  for (const name of names) {
    const found = node.fields.find(([key]) => key === name);
    if (!found) return undefined;
    fields.push(found[1]);
  }
  return fields;
}

function prepare(template: Template): Plan | null {
  const root = template.root;
  if (root[0] !== 4) return null;
  const rootFields = record(template.nodes[root[1]], ["value"]);
  if (!rootFields) return null;
  const value = rootFields[0];
  const scalar = source(value, "scalar");
  if (scalar) return {kind: "scalar", value: scalar};
  if (value[0] !== 4) return null;
  const node = template.nodes[value[1]];
  const numeric = record(node, ["kind", "value"]);
  if (numeric?.[0][0] === 1 && numeric[0][1] === "number" && numeric[1][0] === 2)
    return {kind: "number", value: numeric[1][1]};
  const withMessage = record(node, ["kind", "type", "message"]);
  const withoutMessage = withMessage ? undefined : record(node, ["kind", "type"]);
  const fields = withMessage ?? withoutMessage;
  if (fields?.[0][0] !== 1 || fields[0][1] !== "error") return null;
  const errorType = source(fields[1], "string");
  const message = withMessage ? source(fields[2], "string") : undefined;
  return errorType && (!withMessage || message)
    ? {kind: "error", type: errorType, ...(message ? {message} : {})} : null;
}

function read(source: Source, pack: PackedGraph<unknown>, numberStart: number, textStart: number): unknown {
  if ("fixed" in source) return source.fixed;
  if ("number" in source) return pack.numbers[numberStart + source.number];
  return pack.texts[textStart + source.text];
}

/** Select one calculated scalar without decoding its graph. Unsupported shapes
 * and invalid channel values return undefined so the ordinary field reader
 * remains the authority for those cells. Returned tuples contain no views. */
export function packedScalarFields<Value>(pack: PackedGraph<Value>, slot: number): DocumentValueFields | undefined {
  const template = Array.isArray(pack.templates) ? pack.templates[slot] : pack.templates as Template;
  let plan = plans.get(template);
  if (plan === undefined) {plan = prepare(template); plans.set(template, plan);}
  if (!plan) return undefined;
  const numberStart = pack.starts ? pack.starts[slot * 3] : slot * template.numbers;
  const textStart = pack.starts ? pack.starts[slot * 3 + 1] : slot * template.texts;
  if (plan.kind === "scalar") {
    const value = read(plan.value, pack, numberStart, textStart);
    return value === null || typeof value === "boolean" || typeof value === "string" ? ["scalar", value] : undefined;
  }
  if (plan.kind === "number") {
    const value = pack.numbers[numberStart + plan.value];
    return Number.isFinite(value) ? ["number", value] : undefined;
  }
  const type = read(plan.type, pack, numberStart, textStart);
  const message = plan.message ? read(plan.message, pack, numberStart, textStart) : undefined;
  return typeof type === "string" && errors.has(type) && (!plan.message || typeof message === "string")
    ? ["error", type as ErrorType, message as string | undefined] : undefined;
}
