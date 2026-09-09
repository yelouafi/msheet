// @vitest-environment jsdom
import {act, cleanup, renderHook} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("The shared editor must not load the legacy store.");});
import {useConditionalFormatRuleForm} from "../use-conditional-format-rule-form";
import {useConditionalFormatRuleEditor} from "../use-conditional-format-rule-editor";
import type {ConditionalFormatSessionBridge} from "../conditional-format-session-bridge";
const service: ConditionalFormatSessionBridge = {
  getPivotScopeReadModel: () => null, formatFormulaReferenceRanges: () => "A1", formatRanges: () => "A1",
  parseRangeText: () => [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
  rulesIntersectRanges: () => true, isFormulaOperandInput: value => value.startsWith("="),
  isValidFormulaOperandInput: () => true, localizeFormulaForUi: value => value, normalizeFormulaInputForUi: value => value,
  createSetReferenceHighlightCommand: source => ({kind: "setReferenceHighlightSource", source}),
  clearReferenceHighlightCommand: {kind: "clearReferenceHighlightSource", sourceKind: "conditionalFormat"},
  dispatchReferenceHighlightCommand: () => true,
  startFormulaReferenceEdit: () => {throw new Error("No reference picking in this test.");},
};
afterEach(cleanup);
function show(add: () => boolean | Promise<boolean>) {
  return renderHook(() => {
    const form = useConditionalFormatRuleForm({allRules: [], conditionalFormatSession: service,
      getCurrentSelectionRangeText: () => "A1", rangeSeparator: ",", pivotScopeOption: null});
    const editor = useConditionalFormatRuleEditor({displayLanguage: "en", ruleForm: form,
      addConditionalFormatRule: add, updateConditionalFormatRule: add, clearReferenceTarget: () => {}, closeRulesMenu: () => {},
      customColorCommands: {createRememberCustomColorCommand: color => ({kind: "rememberCustomColor", color}), dispatchCommand: () => true},
      resolveRuleFamilyOperator: () => null});
    return {form, editor};
  });
}
it("awaits one submission, retains rejected drafts and allows a successful retry", async () => {
  let settle!: (value: boolean) => void;
  const add = vi.fn(() => new Promise<boolean>(resolve => {settle = resolve;})), view = show(add);
  act(() => view.result.current.editor.openNewForm());
  act(() => {view.result.current.editor.submitRule(); view.result.current.editor.submitRule();});
  expect(add).toHaveBeenCalledTimes(1); expect(view.result.current.editor.pending).toBe(true);
  await act(async () => {settle(false);});
  expect(view.result.current.form.formMode).toBe("new"); expect(view.result.current.editor.submitFailed).toBe(true);
  act(() => view.result.current.editor.submitRule());
  await act(async () => {settle(true);});
  expect(view.result.current.form.formMode).toBeNull(); expect(view.result.current.editor.pending).toBe(false);
});
it("does not close a newly opened draft after an earlier submission completes", async () => {
  let settle!: (value: boolean) => void;
  const view = show(() => new Promise<boolean>(resolve => {settle = resolve;}));
  act(() => view.result.current.editor.openNewForm());
  act(() => view.result.current.editor.submitRule());
  act(() => {view.result.current.editor.closeForm(); view.result.current.editor.openNewForm();});
  await act(async () => {settle(true);});
  expect(view.result.current.form.formMode).toBe("new"); expect(view.result.current.editor.submitFailed).toBe(false);
});
it("handles thrown and rejected commands without discarding the draft", async () => {
  const add = vi.fn<() => boolean | Promise<boolean>>().mockImplementationOnce(() => {throw new Error("sync");})
    .mockRejectedValueOnce(new Error("async")), view = show(add);
  act(() => view.result.current.editor.openNewForm());
  act(() => view.result.current.editor.submitRule());
  expect(view.result.current.editor.submitFailed).toBe(true); expect(view.result.current.editor.pending).toBe(false);
  await act(async () => {view.result.current.editor.submitRule();});
  expect(view.result.current.editor.submitFailed).toBe(true); expect(view.result.current.form.formMode).toBe("new");
});
