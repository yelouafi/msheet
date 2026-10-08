import {afterEach,expect,it,vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookFormulaAssistReadModel,type WorkbookSession} from "../runtime";
const sessions:WorkbookSession[]=[];
function setup(){const session=createWorkbookSession({formulaFunctionPacks:[aggregates]},error=>{throw error;});sessions.push(session);return session;}
afterEach(()=>{for(const session of sessions.splice(0))session.dispose();});
function assist(session:WorkbookSession){const read=getWorkbookFormulaAssistReadModel(session.snapshot());expect(read.status).toBe("available");if(read.status!=="available")throw Error("Expected assist");return read;}
it("owns completion selection and rejects nonexistent signature options",()=>{
  const session=setup(),before=session.snapshot();session.beginEdit("=SU");session.setEditSelection(3,3);
  const read=assist(session),suggestions=read.result.autocomplete!.suggestions,index=suggestions.findIndex(item=>item.label==="SUM");expect(index).toBeGreaterThanOrEqual(0);
  expect(session.setFormulaAssistIndex("autocomplete",index)).toBe(true);expect(assist(session).autocompleteIndex).toBe(index);
  expect(session.applyFormulaCompletion(suggestions[index].key)).toBe(true);expect(session.snapshot().editing).toMatchObject({input:"=SUM(",selectionStart:5,selectionEnd:5});
  expect(assist(session)).toMatchObject({autocompleteIndex:-1,signatureOptionIndex:-1,result:{autocomplete:null}});
  const applied=session.snapshot();expect(session.setFormulaAssistIndex("signature",2)).toBe(false);expect(session.snapshot()).toBe(applied);
  session.setEditSelection(1,4);expect(getWorkbookFormulaAssistReadModel(session.snapshot()).status).toBe("inactive");
  session.setEditSelection(5,5);expect(assist(session)).toMatchObject({autocompleteIndex:-1,signatureOptionIndex:-1});
  expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
});
it("cycles, dismisses and applies completion and signature choices from the keyboard",()=>{
  const session=setup();session.beginEdit("=SU");expect(assist(session).result.autocomplete!.suggestions.length).toBeGreaterThan(1);
  expect(session.setFormulaAssistIndex("autocomplete",0)).toBe(true);
  expect(session.handleFormulaAssistKey("ArrowDown")).toBe(true);expect(assist(session).autocompleteIndex).toBe(1);
  expect(session.handleFormulaAssistKey("ArrowUp")).toBe(true);expect(assist(session).autocompleteIndex).toBe(0);
  expect(session.handleFormulaAssistKey("Escape")).toBe(true);expect(assist(session)).toMatchObject({autocompleteIndex:-1,result:{autocomplete:null}});expect(session.snapshot().editing?.input).toBe("=SU");
  session.setEditInput("=S");session.setEditInput("=SU");expect(session.handleFormulaAssistKey("Tab")).toBe(true);expect(session.snapshot().editing).toMatchObject({input:"=SUM(",selectionStart:5,selectionEnd:5});
  session.beginEdit("=SUBTOTAL(");session.setEditSelection(10,10);
  expect(session.handleFormulaAssistKey("ArrowDown")).toBe(true);expect(assist(session)).toMatchObject({autocompleteIndex:-1,signatureOptionIndex:1});
  expect(session.handleFormulaAssistKey("Tab")).toBe(true);expect(session.snapshot().editing?.input).toBe("=SUBTOTAL(2");expect(session.snapshot().history.undoDepth).toBe(0);
});
it("replaces the active SUBTOTAL argument while preserving the rest of the draft",()=>{
  const session=setup();session.beginEdit("=SUBTOTAL(10,A1:A3)");session.setEditSelection(12,12);
  const help=assist(session).result.signature;expect(help).toMatchObject({functionId:"subtotal",activeParameterIndex:0});
  expect(help?.signature.parameters[0].options?.some(option=>option.value==="109")).toBe(true);
  expect(session.applyFormulaSignatureOption("109")).toBe(true);
  expect(session.snapshot().editing).toMatchObject({input:"=SUBTOTAL(109,A1:A3)",selectionStart:13,selectionEnd:13});expect(session.snapshot().history.undoDepth).toBe(0);
});
