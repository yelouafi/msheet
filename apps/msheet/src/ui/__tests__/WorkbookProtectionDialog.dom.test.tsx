// @vitest-environment jsdom
import {act,cleanup,fireEvent,render,waitFor} from "@testing-library/react";
import {afterEach,expect,it,vi} from "vitest";
import {createWorkbookSession,loadWorkbookSession} from "@msheet/session/runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {WorkbookProtectionDialog} from "../WorkbookProtectionDialog";
afterEach(cleanup);
const sheetId="sheet-1",props={displayLanguage:"en"as const,onClose:vi.fn(),returnFocusToGrid:vi.fn()};
it("keeps permission drafts local on cancel and creates exactly one passwordless protection change",async()=>{
 const s=createWorkbookSession({},()=>{});try{
  const before=s.snapshot(),onClose=vi.fn(),focus=vi.fn();let v=render(<WorkbookProtectionDialog session={s} {...props} onClose={onClose} returnFocusToGrid={focus}/>);
  expect(v.getByText(/anyone can deliberately unprotect/)).toBeTruthy();expect(v.queryByLabelText(/Password/)).toBeNull();expect(v.getAllByRole("checkbox")).toHaveLength(12);
  fireEvent.click(v.getByLabelText("Format cells"));fireEvent.click(v.getByRole("button",{name:"Cancel"}));expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);v.unmount();
  v=render(<WorkbookProtectionDialog session={s} {...props}/>);fireEvent.click(v.getByLabelText("Format cells"));fireEvent.click(v.getByLabelText("Use AutoFilter"));fireEvent.click(v.getByRole("button",{name:"Protect sheet"}));
  await waitFor(()=>expect(s.snapshot().workbook.sheet(sheetId).protection?.permissions.formatCells).toBe(true));expect(s.snapshot().workbook.sheet(sheetId).protection?.permissions.autoFilter).toBe(true);expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth+1);expect(s.snapshot().workbook.sheet(sheetId).protection?.verifier).toBeUndefined();
 }finally{s.dispose();}
});
it("shows a mixed selection without guessing a radio state, and only applies the selected lock patch",async()=>{
 const s=createWorkbookSession({},()=>{});try{
  await s.pasteText("10\t=A1*2");s.goTo("A1");await s.formatSelection({locked:false});s.goTo("A1:B1");
  const before=s.snapshot(),v=render(<WorkbookProtectionDialog session={s} mode="cells" {...props}/>);
  expect(v.getByTestId("protection-lock-state").textContent).toContain("Mixed");expect(v.getAllByRole("radio").map(e=>(e as HTMLInputElement).checked)).toEqual([false,false]);expect((v.getByTestId("protection-apply")as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(v.getByLabelText("Unlocked"));fireEvent.click(v.getByRole("button",{name:"Apply cell locking"}));await waitFor(()=>expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth+1));
  expect(s.snapshot().workbook.cell(sheetId,{row:0,col:1})).toMatchObject({input:"=A1*2",format:{locked:false}});
 }finally{s.dispose();}
});
it("opens readable imported verifier status, preserves its complete policy, and disables unprotect and locking",async()=>{
 const s=createWorkbookSession({},()=>{});try{
  const doc=JSON.parse(JSON.stringify(s.snapshot().workbook.document()));doc.sheets[sheetId].protection={permissions:{...defaults,autoFilter:true,formatCells:true},verifier:{kind:"legacy",hash:"ABCD"},editableRanges:[{name:"Inputs",ranges:[{start:{row:0,col:0},end:{row:0,col:0}}],access:{kind:"open"}}]};
  const loaded=loadWorkbookSession(doc,{},()=>{});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  try{
   const before=loaded.session.snapshot(),v=render(<WorkbookProtectionDialog session={loaded.session} {...props}/>);
   expect(v.getByTestId("protection-status").textContent).toContain("Password verification is not supported");expect(v.getByTestId("protection-ranges").textContent).toContain("removes those grants");expect((v.getByTestId("protection-apply")as HTMLButtonElement).disabled).toBe(true);
   expect(v.getAllByRole("checkbox").map(e=>(e as HTMLInputElement).disabled||e.matches(":disabled"))).toEqual(Array(12).fill(true));v.unmount();
   const cells=render(<WorkbookProtectionDialog session={loaded.session} mode="cells" {...props}/>);expect(cells.getByText(/Deliberately unprotect/)).toBeTruthy();expect((cells.getByTestId("protection-apply")as HTMLButtonElement).disabled).toBe(true);
   expect(loaded.session.snapshot().workbook).toBe(before.workbook);expect(loaded.session.snapshot().history).toEqual(before.history);
  }finally{loaded.session.dispose();}
 }finally{s.dispose();}
});
it("retains stale drafts, prevents transfer to another workbook, and contains focus while busy",async()=>{
 const first=createWorkbookSession({},()=>{}),second=createWorkbookSession({},()=>{});let release!:()=>void;
 try{
  const v=render(<WorkbookProtectionDialog session={first} {...props}/>);fireEvent.click(v.getByLabelText("Edit objects and notes"));
  await act(async()=>{await first.pasteText("Changed");});fireEvent.click(v.getByTestId("protection-apply"));await waitFor(()=>expect(v.getByRole("alert").textContent).toContain("Close and reopen"));expect((v.getByLabelText("Edit objects and notes")as HTMLInputElement).checked).toBe(true);
  v.rerender(<WorkbookProtectionDialog session={second} {...props}/>);fireEvent.click(v.getByTestId("protection-apply"));expect(second.snapshot().history.undoDepth).toBe(0);v.unmount();
  const barrier=new Promise<void>(r=>{release=r;});const held={...second,execute:(c:Parameters<typeof second.execute>[0])=>barrier.then(()=>second.execute(c))};const busy=render(<WorkbookProtectionDialog session={held} {...props}/>);
  fireEvent.click(busy.getByTestId("protection-apply"));const dialog=busy.getByRole("dialog");expect((busy.getByTestId("protection-apply")as HTMLButtonElement).disabled).toBe(true);
  expect(fireEvent.keyDown(dialog,{key:"Tab"})).toBe(false);expect(document.activeElement).toBe(dialog);expect(fireEvent.keyDown(dialog,{key:"Tab",shiftKey:true})).toBe(false);expect(document.activeElement).toBe(dialog);
  await act(async()=>{release();await barrier;});await waitFor(()=>expect(second.snapshot().workbook.sheet(sheetId).protection).toBeDefined());
 }finally{release?.();first.dispose();second.dispose();}
});
it("traps normal keyboard navigation and presents localized cancellation without committing",()=>{
 const s=createWorkbookSession({},()=>{});try{
  const close=vi.fn(),v=render(<WorkbookProtectionDialog session={s} {...props} onClose={close} displayLanguage="fr"/>);
  const first=v.getByLabelText("Mettre en forme les cellules"),last=v.getByTestId("protection-apply");last.focus();fireEvent.keyDown(last,{key:"Tab"});expect(document.activeElement).toBe(first);
  first.focus();fireEvent.keyDown(first,{key:"Tab",shiftKey:true});expect(document.activeElement).toBe(last);fireEvent.keyDown(last,{key:"Escape"});expect(close).toHaveBeenCalledOnce();expect(s.snapshot().history.undoDepth).toBe(0);
 }finally{s.dispose();}
});
it.each(["unlocked","mixed"] as const)("wraps reverse Tab at the first radio group after %s entry",async state=>{
 const s=createWorkbookSession({},()=>{});try{
  await s.formatSelection({locked:false});if(state==="mixed")s.goTo("A1:B1");const v=render(<WorkbookProtectionDialog session={s} mode="cells" {...props}/>);
  const unlocked=v.getByLabelText("Unlocked");unlocked.focus();expect(fireEvent.keyDown(unlocked,{key:"Tab",shiftKey:true})).toBe(false);expect(document.activeElement).toBe(state==="mixed"?v.getByRole("button",{name:"Cancel"}):v.getByTestId("protection-apply"));
 }finally{s.dispose();}
});
it("wraps Tab between the enabled buttons while a protected sheet disables its permission checkboxes",async()=>{
 const s=createWorkbookSession({},()=>{});try{
  await s.execute({kind:"sheet.protect",sheetId,definition:{permissions:defaults}});
  const v=render(<WorkbookProtectionDialog session={s} {...props}/>),cancel=v.getByRole("button",{name:"Cancel"}),unprotect=v.getByRole("button",{name:"Unprotect sheet"});
  expect(v.getAllByRole("checkbox").filter(e=>e.matches(":disabled"))).toHaveLength(12);
  cancel.focus();expect(fireEvent.keyDown(cancel,{key:"Tab",shiftKey:true})).toBe(false);expect(document.activeElement).toBe(unprotect);
  expect(fireEvent.keyDown(unprotect,{key:"Tab"})).toBe(false);expect(document.activeElement).toBe(cancel);
 }finally{s.dispose();}
});
it("opens with focus on the primary action, or on Cancel when the primary action is unavailable",async()=>{
 const s=createWorkbookSession({},()=>{});try{
  let v=render(<WorkbookProtectionDialog session={s} {...props}/>);
  await waitFor(()=>expect(document.activeElement).toBe(v.getByRole("button",{name:"Protect sheet"})));v.unmount();
  await s.pasteText("10\t=A1*2");s.goTo("A1");await s.formatSelection({locked:false});s.goTo("A1:B1");
  v=render(<WorkbookProtectionDialog session={s} mode="cells" {...props}/>);
  await waitFor(()=>expect(document.activeElement).toBe(v.getByRole("button",{name:"Cancel"})));v.unmount();
  s.goTo("A1");v=render(<WorkbookProtectionDialog session={s} mode="cells" {...props}/>);
  await waitFor(()=>expect(document.activeElement).toBe(v.getByRole("button",{name:"Apply cell locking"})));
 }finally{s.dispose();}
});
