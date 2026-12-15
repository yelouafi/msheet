// @vitest-environment jsdom
import {act,cleanup,fireEvent,render,waitFor} from "@testing-library/react";
import {afterEach,expect,it,vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookNoteDialog} from "../WorkbookNoteDialog";
afterEach(cleanup);
const point={row:0,col:0},sheetId="sheet-1";
it("saves multiline text as one annotation edit and cancels drafts without content/history changes",async()=>{
  const session=createWorkbookSession({},()=>{}),onClose=vi.fn(),focus=vi.fn();
  try {
    const before=session.snapshot(),view=render(<WorkbookNoteDialog session={session} mode="edit" onClose={onClose} returnFocusToGrid={focus} displayLanguage="en"/>);
    expect(document.activeElement).toBe(view.getByLabelText("Note text"));
    fireEvent.change(view.getByLabelText("Author"),{target:{value:" "}});
    expect((view.getByRole("button",{name:"Save note"}) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.change(view.getByLabelText("Author"),{target:{value:"msheet"}});
    fireEvent.change(view.getByLabelText("Note text"),{target:{value:"First\n<script>literal</script> https://example.com"}});
    fireEvent.click(view.getByRole("button",{name:"Save note"}));
    await waitFor(()=>expect(onClose).toHaveBeenCalledOnce());
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth+1);
    expect(session.snapshot().workbook.cell(sheetId,point)?.note).toEqual({author:"msheet",text:"First\n<script>literal</script> https://example.com"});
    await waitFor(()=>expect(focus).toHaveBeenCalledOnce());view.unmount();
    const saved=session.snapshot();
    const second=render(<WorkbookNoteDialog session={session} mode="edit" onClose={onClose} returnFocusToGrid={focus} displayLanguage="en"/>);
    fireEvent.change(second.getByLabelText("Note text"),{target:{value:"Uncommitted"}});
    fireEvent.keyDown(second.getByLabelText("Note text"),{key:"Escape"});
    expect(session.snapshot().workbook).toBe(saved.workbook);expect(session.snapshot().history).toEqual(saved.history);
  }finally{session.dispose();}
});
it("reads imported text safely, preserves author, traps focus and retains rejected drafts",async()=>{
  const session=createWorkbookSession({},()=>{});
  try {
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,note:{author:"Imported Author",text:"<b>Plain</b>\nhttps://example.com"}}]});
    const onClose=vi.fn(),view=render(<WorkbookNoteDialog session={session} mode="view" onClose={onClose} returnFocusToGrid={()=>{}} displayLanguage="en"/>);
    expect(view.getByTestId("note-text").textContent).toBe("<b>Plain</b>\nhttps://example.com");
    expect(view.container.querySelectorAll("a,b,script")).toHaveLength(0);
    expect((view.getByLabelText("Author")as HTMLInputElement).readOnly).toBe(true);
    const edit=view.getByRole("button",{name:"Edit note"});edit.focus();fireEvent.keyDown(edit,{key:"Tab"});expect(document.activeElement).toBe(view.getByLabelText("Author"));
    fireEvent.click(edit);fireEvent.change(view.getByLabelText("Note text"),{target:{value:"Retained draft"}});
    await act(async()=>{await session.execute({kind:"cells.write",sheetId,writes:[{row:1,col:0,input:"1"}]});});
    fireEvent.click(view.getByRole("button",{name:"Save note"}));
    await waitFor(()=>expect(view.getByRole("alert").textContent).toContain("Close and reopen"));
    expect((view.getByLabelText("Note text")as HTMLTextAreaElement).value).toBe("Retained draft");expect(onClose).not.toHaveBeenCalled();
    expect(session.snapshot().workbook.cell(sheetId,point)?.note?.author).toBe("Imported Author");
    expect(session.snapshot().workbook.cell(sheetId,point)?.note?.text).toBe("<b>Plain</b>\nhttps://example.com");
  }finally{session.dispose();}
});
it("cannot apply an old draft to another session and presents French labels",async()=>{
  const first=createWorkbookSession({},()=>{}),second=createWorkbookSession({},()=>{}),props={mode:"edit"as const,onClose:vi.fn(),returnFocusToGrid:vi.fn(),displayLanguage:"fr"as const};
  try {
    const view=render(<WorkbookNoteDialog session={first} {...props}/>);
    fireEvent.change(view.getByLabelText("Texte de la note"),{target:{value:"Old draft"}});
    view.rerender(<WorkbookNoteDialog session={second} {...props}/>);
    fireEvent.click(view.getByRole("button",{name:"Enregistrer la note"}));
    expect(view.getByRole("alert").textContent).toContain("classeur");
    expect(second.snapshot().history.undoDepth).toBe(0);expect(first.snapshot().history.undoDepth).toBe(0);
  }finally{first.dispose();second.dispose();}
});

it("shows Delete note as a subtle destructive action next to the blue primary",async()=>{
  const session=createWorkbookSession({},()=>{});
  try {
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,note:{author:"Ada",text:"Kept"}}]});
    const view=render(<WorkbookNoteDialog session={session} mode="view" onClose={()=>{}} returnFocusToGrid={()=>{}} displayLanguage="en"/>);
    const remove=view.getByRole("button",{name:"Delete note"}).className.split(" "),edit=view.getByRole("button",{name:"Edit note"}).className.split(" ");
    expect(remove).toEqual(expect.arrayContaining(["text-danger","border-danger"]));expect(remove).not.toContain("bg-danger");
    expect(edit).toContain("bg-accent");
  }finally{session.dispose();}
});

it("identifies an empty note without modifying its stored text",async()=>{
  const session=createWorkbookSession({},()=>{});
  try {
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,note:{author:"Ada",text:""}}]});
    const view=render(<WorkbookNoteDialog session={session} mode="view" onClose={()=>{}} returnFocusToGrid={()=>{}} displayLanguage="fr"/>);
    expect(view.getByTestId("note-text").textContent).toBe("Cette note est vide.");
    expect(session.snapshot().workbook.cell(sheetId,point)?.note?.text).toBe("");
  }finally{session.dispose();}
});

it.each(["edit","view"] as const)("contains keyboard focus while a held note commit disables its %s controls",async mode=>{
  const session=createWorkbookSession({},()=>{}),onClose=vi.fn();
  let release!:()=>void,result:ReturnType<typeof session.execute>|undefined;
  const barrier=new Promise<void>(resolve=>{release=resolve;});
  const held={...session,execute:(command:Parameters<typeof session.execute>[0])=>{result=barrier.then(()=>session.execute(command));return result;}};
  try {
    await session.execute({kind:"cells.annotate",sheetId,writes:[{...point,note:{author:"Ada",text:"Original"}}]});
    const view=render(<WorkbookNoteDialog session={held} mode={mode} onClose={onClose} returnFocusToGrid={()=>{}} displayLanguage="en"/>);
    const label=mode === "view" ? "Delete note" : "Save note";
    fireEvent.click(view.getByRole("button",{name:label}));
    const dialog=view.getByRole("dialog");
    expect((view.getByRole("button",{name:label})as HTMLButtonElement).disabled).toBe(true);
    expect(fireEvent.keyDown(dialog,{key:"Tab"})).toBe(false);
    expect(document.activeElement).toBe(dialog);
    expect(fireEvent.keyDown(dialog,{key:"Tab",shiftKey:true})).toBe(false);
    expect(document.activeElement).toBe(dialog);
    await act(async()=>{release();await result;});expect(onClose).toHaveBeenCalledOnce();
  }finally{release();await result;session.dispose();}
});
