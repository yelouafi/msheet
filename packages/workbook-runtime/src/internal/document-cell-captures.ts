import {ErrorType} from "@msheet/core/errors";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import type {DocumentValueFields} from "../model/document-value";
import {ownData} from "./owned-data";
import {PackedGraphCodec, type GraphCapture} from "./packed-graph";

// Derive fixed shapes through the existing codec once. Per-cell channels below
// contain only validated scalar fields; no caller object or logical wrapper is
// retained or traversed. The ordinary codec remains the reader for every block.
const formulaTemplate = new PackedGraphCodec<AuthoredCell>().capture(ownData({content: {kind: "formula", formula: "="}})).template;
const resultGraphs = new PackedGraphCodec<CalculatedCell>();
const numberTemplate = resultGraphs.capture(ownData({value: {kind: "number", value: 0}})).template;
const stringTemplate = resultGraphs.capture(ownData({value: ""})).template;
// `type` is a fixed-string graph field, so each validated enum value has its
// own exact shape. Only the optional message occupies a text channel.
const errorTemplates = new Map(Object.values(ErrorType).map(type => [type, {
  absent: resultGraphs.capture(ownData({value: {kind: "error", type}})).template,
  message: resultGraphs.capture(ownData({value: {kind: "error", type, message: ""}})).template,
}]));
const scalarCaptures = new Map<null | boolean, GraphCapture<CalculatedCell>>([
  [null, resultGraphs.capture(ownData({value: null}))],
  [false, resultGraphs.capture(ownData({value: false}))],
  [true, resultGraphs.capture(ownData({value: true}))],
]);
const noNumbers: readonly number[] = [], noTexts: readonly string[] = [];

/** Trusted mechanics: callers must first decode the complete document record. */
export function captureDocumentFormula(formula: string): GraphCapture<AuthoredCell> {
  return {template: formulaTemplate, numbers: noNumbers, texts: [formula]};
}
export function captureDocumentScalar(fields: DocumentValueFields): GraphCapture<CalculatedCell> {
  if (fields[0] === "number") return {template: numberTemplate, numbers: [fields[1]], texts: noTexts};
  if (fields[0] === "error") {
    const templates = errorTemplates.get(fields[1])!;
    return fields[2] === undefined ? {template: templates.absent, numbers: noNumbers, texts: noTexts}
      : {template: templates.message, numbers: noNumbers, texts: [fields[2]]};
  }
  return typeof fields[1] === "string" ? {template: stringTemplate, numbers: noNumbers, texts: [fields[1]]} : scalarCaptures.get(fields[1])!;
}
