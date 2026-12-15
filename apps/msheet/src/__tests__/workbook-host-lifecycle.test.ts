// @vitest-environment jsdom
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ReactElement} from "react";
import type {Root} from "react-dom/client";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {createPivotComputationWorkerExecutor} from "../workers/pivot-computation-worker-executor";
import {createWorkbookPreparationScheduler} from "../browser-persistence/preparation-scheduler";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

beforeEach(() => {const encoder = new TextEncoder(); vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});});

afterEach(() => {vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

it("routes current host session and interaction subscriber failures to its error reporter", async () => {
  installIndexedDb(); vi.stubGlobal("Worker", undefined);
  const report = vi.spyOn(console, "error").mockImplementation(() => {});
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root;
  const unmount = await mountWorkbookWorkspace(root);
  type Props = {session: WorkbookSession; controller: WorkbookInteractionController};
  const tree = render.mock.calls[0][0] as ReactElement<{children: ReactElement<{children: ReactElement<Props>}>}>;
  const {session, controller} = tree.props.children.props.children.props;
  const sessionError = Error("session observer"), interactionError = Error("interaction observer");
  const stopSession = session.subscribe(() => {throw sessionError;});
  const stopInteraction = controller.subscribe(() => {throw interactionError;});
  try {
    session.select("sheet-1", {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    await controller.dispatch({kind: "keyboardTarget", target: "editor"});
    expect(report).toHaveBeenCalledWith(sessionError);
    expect(report).toHaveBeenCalledWith(interactionError);
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 0});
  } finally {stopSession(); stopInteraction(); unmount();}
});

it("keeps focus outside session publications and exposes current selection and print state immediately", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const controller = new WorkbookInteractionController(session, error => {throw error;});
  const listener = vi.fn(), stop = session.subscribe(listener), before = session.snapshot();
  try {
    await controller.dispatch({kind: "keyboardTarget", target: "editor"});
    expect(listener).not.toHaveBeenCalled(); expect(session.snapshot()).toBe(before);
    await controller.dispatch({kind: "keyboardTarget", target: "grid"});
    for (let row = 1; row <= 4; row++) {
      await controller.dispatch({kind: "navigate", direction: "down"});
      expect(session.snapshot().selection.activeCell).toEqual({row, col: 0});
      expect(listener.mock.calls.at(-1)?.[0]).toBe(session.snapshot());
    }
    expect(session.setPrintScope("selection")).toBe(true);
    expect(listener.mock.calls.at(-1)?.[0].printScope).toBe("selection");
    expect(session.snapshot().workbook).toBe(before.workbook);
  } finally {stop(); controller.dispose(); session.dispose();}
});

it("yields a large current paste to a browser task before atomic publication", async () => {
  vi.useFakeTimers(); let now = 0;
  vi.spyOn(performance, "now").mockImplementation(() => now);
  const session = createWorkbookSession({rows: 20, cols: 10,
    preparationScheduler: createWorkbookPreparationScheduler()}, error => {throw error;});
  const before = session.snapshot().workbook;
  try {
    now = 10;
    const pending = session.pasteText(Array.from({length: 15_001}, () => "Repeated value").join("\n"));
    for (let tick = 0; tick < 20; tick++) await Promise.resolve();
    expect(vi.getTimerCount()).toBeGreaterThan(0);
    expect(session.snapshot().workbook).toBe(before);
    expect(before.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    await vi.runAllTimersAsync();
    expect((await pending).status).toBe("committed");
    const cells = session.snapshot().workbook.document().sheets["sheet-1"].cells;
    expect(cells).toHaveLength(15_001);
    expect(new Set(cells.map(cell => cell.row)).size).toBe(15_001);
    expect(cells.every(cell => cell.col === 0 && cell.row >= 0 && cell.row < 15_001 && cell.data.content.kind === "literal" && cell.data.content.input === "Repeated value")).toBe(true);
  } finally {session.dispose();}
});

it("accepts current text paste when browser worker construction is blocked", async () => {
  vi.stubGlobal("Worker", class {constructor() {throw Error("blocked by browser policy");}});
  const executor = createPivotComputationWorkerExecutor(); executor.prewarm();
  const session = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: executor}, error => {throw error;});
  try {
    expect((await session.pasteText("fallback")).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("fallback");
  } finally {session.dispose(); executor.dispose();}
});


it("reuses a pristine blank twice, but New after a saved edit creates an entry", async () => {
  installIndexedDb();
  const {IndexedDbWorkbookLibrary} = await import("../browser-persistence/workbook-library");
  const {openWorkbookLibraryHost} = await import("../browser-persistence/workbook-library-host");
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 10, cols: 5}, onError: error => {throw error;}});
  try {
    const entry = host.entry, session = host.session, snapshot = session.snapshot();
    await host.create(); await host.create();
    expect(await host.list()).toHaveLength(1); expect(host.entry).toBe(entry);
    expect(host.session).toBe(session); expect(session.snapshot()).toBe(snapshot);
    expect((await session.pasteText("Edited")).status).toBe("committed"); await host.flush();
    expect(host.entry.version).toBe(2);
    await host.create(); expect(await host.list()).toHaveLength(2); expect(host.entry.id).not.toBe(entry.id);
    await host.create(); expect(await host.list()).toHaveLength(2);
  } finally {host.dispose(); await host.flush();}
});

it("forgets pristine knowledge after saveAsNew, another adopt, and reload", async () => {
  installIndexedDb();
  const {IndexedDbWorkbookLibrary} = await import("../browser-persistence/workbook-library");
  const {openWorkbookLibraryHost} = await import("../browser-persistence/workbook-library-host");
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const options = {runtime: {rows: 10, cols: 5}, onError: (error: unknown) => {throw error;}};
  const host = await openWorkbookLibraryHost(repository, options);
  try {
    await host.saveAsNew(); expect(await host.list()).toHaveLength(2);
    await host.create(); expect(await host.list()).toHaveLength(3); const blank = host.entry.id;
    const other = (await host.list()).find(entry => entry.id !== blank)!;
    await host.open(other.id); await host.open(blank); await host.create();
    expect(await host.list()).toHaveLength(4); expect(host.entry.id).not.toBe(blank);
  } finally {host.dispose(); await host.flush();}
  const reopened = await openWorkbookLibraryHost(repository, options);
  try {await reopened.create(); expect(await reopened.list()).toHaveLength(5);}
  finally {reopened.dispose(); await reopened.flush();}
});

it.each(["reloadSaved", "remove"] as const)("New adds an id after %s adopts a blank", async operation => {
  installIndexedDb();
  const {IndexedDbWorkbookLibrary} = await import("../browser-persistence/workbook-library");
  const {openWorkbookLibraryHost} = await import("../browser-persistence/workbook-library-host");
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  const host = await openWorkbookLibraryHost(repository, {runtime: {rows: 10, cols: 5}, onError: error => {throw error;}});
  try {
    const startupId = host.entry.id;
    if (operation === "reloadSaved") await host.reloadSaved(); else await host.remove(startupId);
    const blankId = host.entry.id;
    expect(await host.list()).toHaveLength(1);
    expect(host.session.snapshot().workbook.document().sheets["sheet-1"].cells).toEqual([]);
    await host.create();
    expect(await host.list()).toHaveLength(2); expect(host.entry.id).not.toBe(blankId);
    expect(await repository.active()).toBe(host.entry.id);
  } finally {host.dispose(); await host.flush();}
});
