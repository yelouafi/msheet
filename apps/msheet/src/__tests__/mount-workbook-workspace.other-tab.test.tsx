// @vitest-environment jsdom
// "This workbook is also open in another tab": several mounted workspaces ("tabs") on one IndexedDB library, sharing a
// fake origin lock manager (fake-web-locks.ts).
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ComponentProps, ReactElement} from "react";
import type {Root} from "react-dom/client";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";
import type {WorkbookWorkspace} from "../ui/WorkbookWorkspace";
import {FakeWebLocks} from "./fake-web-locks";
import {IndexedDbWorkbookLibrary} from "../browser-persistence/workbook-library";

type Props = ComponentProps<typeof WorkbookWorkspace>;
const disposers: (() => void)[] = [];
let locks: FakeWebLocks;
beforeEach(() => {
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  vi.stubGlobal("Worker", undefined); installIndexedDb(); locks = new FakeWebLocks();
});
afterEach(() => {for (const dispose of disposers.splice(0)) dispose(); localStorage.clear(); vi.unstubAllGlobals(); vi.restoreAllMocks();});

const lockOf = (id: string) => `msheet-workbook:${id}`;
/** A tab: mounts a workspace on the shared library; `withLocks: false` mounts it with the browser's own `navigator.locks`. */
async function openTab(withLocks = true) {
  const render = vi.fn(), root = {render, unmount: vi.fn()} as unknown as Root, tabLocks = locks.tab();
  const dispose = await mountWorkbookWorkspace(root, withLocks ? {tabLocks} : {});
  disposers.push(dispose);
  const props = () => (render.mock.calls.at(-1)![0] as ReactElement<{children: ReactElement<{children: ReactElement<Props>}>}>).props.children.props.children.props;
  return {props, dispose, tab: tabLocks.id, warning: () => props().otherTabWarning, id: () => props().workbookId!};
}
/** Lets the lock manager answer and the workspace render. */
const settle = async () => {for (let index = 0; index < 20; index++) await Promise.resolve();};
/** Switches the tab to a new copy of its workbook (Make a copy), returning the copy's id. */
async function switchAway(tab: Awaited<ReturnType<typeof openTab>>) {
  const before = tab.id();
  await tab.props().onMakeCopy!();
  await vi.waitFor(() => expect(tab.id()).not.toBe(before));
  await settle();
  return tab.id();
}

it("warns only the second tab that opens a workbook, and lets it take over when the first tab switches away", async () => {
  const a = await openTab(); await settle();
  const w = a.id();
  expect(a.warning()).toBeUndefined(); expect(locks.holder(lockOf(w))).toBe(a.tab);
  const b = await openTab();
  expect(b.id()).toBe(w);
  await vi.waitFor(() => expect(b.warning()).toEqual({id: 1, onDismiss: expect.any(Function)}));
  expect(a.warning()).toBeUndefined();
  const copy = await switchAway(a);
  expect(a.warning()).toBeUndefined();
  await vi.waitFor(() => expect(b.warning()).toBeUndefined());
  expect(locks.holder(lockOf(w))).toBe(b.tab); expect(locks.holder(lockOf(copy))).toBe(a.tab);
  expect(locks.query()).toEqual({held: [lockOf(w), lockOf(copy)].sort(), pending: []});
  // A third tab (starting on the active copy) that opens W now warns.
  const c = await openTab(); await settle();
  expect(c.id()).toBe(copy); expect(c.warning()).toBeDefined();
  await c.props().library!.open(w);
  await vi.waitFor(() => expect(c.id()).toBe(w));
  await vi.waitFor(() => expect(c.warning()).toBeDefined());
  expect(b.warning()).toBeUndefined();
  expect(locks.query()).toEqual({held: [lockOf(w), lockOf(copy)].sort(), pending: [lockOf(w)]});
});

it("keeps a dismissed warning dismissed until the tab opens a workbook again", async () => {
  const a = await openTab(); await settle();
  const w = a.id(), b = await openTab();
  await vi.waitFor(() => expect(b.warning()).toBeDefined());
  b.warning()!.onDismiss();
  expect(b.warning()).toBeUndefined();
  // Later renders (an edit, a language change) do not bring it back.
  expect((await b.props().session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "x"}]})).status).toBe("committed");
  b.props().onDisplayLanguageChange!("fr"); await settle();
  expect(b.warning()).toBeUndefined();
  // Opening another workbook and then W again posts it anew.
  await switchAway(b);
  expect(b.warning()).toBeUndefined();
  await b.props().library!.open(w);
  await vi.waitFor(() => expect(b.id()).toBe(w));
  await vi.waitFor(() => expect(b.warning()).toEqual({id: 2, onDismiss: expect.any(Function)}));
  expect(a.warning()).toBeUndefined(); expect(locks.holder(lockOf(w))).toBe(a.tab);
});

it("posts the warning anew when the tab reloads the saved workbook, keeping the other tab's lock", async () => {
  const a = await openTab(); await settle();
  const w = a.id(), b = await openTab();
  await vi.waitFor(() => expect(b.warning()?.id).toBe(1));
  const session = b.props().session;
  await b.props().library!.reloadSaved();
  await vi.waitFor(() => expect(b.props().session).not.toBe(session));
  await settle();
  expect(b.id()).toBe(w); expect(b.warning()?.id).toBe(2);
  b.warning()!.onDismiss();
  await a.props().library!.reloadSaved(); await settle();
  expect(a.warning()).toBeUndefined(); expect(b.warning()).toBeUndefined();
  expect(locks.holder(lockOf(w))).toBe(a.tab);
  expect(locks.query()).toEqual({held: [lockOf(w)], pending: [lockOf(w)]});
});

it("leaves nothing queued when the second tab switches away first, and a later tab takes over when the first leaves", async () => {
  const a = await openTab(); await settle();
  const w = a.id(), b = await openTab();
  await vi.waitFor(() => expect(b.warning()).toBeDefined());
  const bCopy = await switchAway(b);
  expect(b.warning()).toBeUndefined(); expect(a.warning()).toBeUndefined();
  expect(locks.query()).toEqual({held: [lockOf(w), lockOf(bCopy)].sort(), pending: []});
  expect(locks.holder(lockOf(w))).toBe(a.tab);
  const c = await openTab(); await settle();
  await c.props().library!.open(w);
  await vi.waitFor(() => expect(c.id()).toBe(w));
  await vi.waitFor(() => expect(c.warning()).toBeDefined());
  expect(a.warning()).toBeUndefined();
  const aCopy = await switchAway(a);
  await vi.waitFor(() => expect(c.warning()).toBeUndefined());
  expect(locks.holder(lockOf(w))).toBe(c.tab);
  expect(locks.query()).toEqual({held: [lockOf(w), lockOf(aCopy), lockOf(bCopy)].sort(), pending: []});
});

it("warns a tab restored from the back/forward cache when another tab took its workbook meanwhile, until it is disposed", async () => {
  const a = await openTab(); await settle();
  const w = a.id(), other = locks.tab();
  locks.suspend(a.tab); await settle();
  void other.request(lockOf(w), {}, () => new Promise(() => {}));
  await settle();
  expect(locks.holder(lockOf(w))).toBe(other.id); expect(a.warning()).toBeUndefined();
  const pageShow = () => window.dispatchEvent(Object.assign(new Event("pageshow"), {persisted: true}));
  pageShow();
  await vi.waitFor(() => expect(a.warning()).toEqual({id: 1, onDismiss: expect.any(Function)}));
  expect(locks.query()).toEqual({held: [lockOf(w)], pending: [lockOf(w)]});
  a.dispose(); await settle();
  expect(locks.query()).toEqual({held: [lockOf(w)], pending: []});
  const requests = locks.requests.length;
  pageShow(); await settle();
  expect(locks.requests).toHaveLength(requests);
});

it("gives an imported workbook's lock to the importing tab, and warns another tab that opens its saved copy", async () => {
  const a = await openTab(); await settle();
  const b = await openTab();
  await vi.waitFor(() => expect(b.warning()).toBeDefined());
  const bCopy = await switchAway(b);
  const repository = new IndexedDbWorkbookLibrary(indexedDB), bytes = (await repository.get(bCopy)).document;
  const file = {name: "Plan.msheet", size: 123, lastModified: 456, arrayBuffer: async () => new Uint8Array(bytes).buffer} as File;
  const before = a.id();
  await a.props().onOpenFile!(file, async () => {throw Error("Unexpected match");});
  await vi.waitFor(() => expect(a.id()).not.toBe(before));
  await settle();
  const imported = a.id();
  expect(locks.holder(lockOf(imported))).toBe(a.tab); expect(a.warning()).toBeUndefined();
  expect(locks.query()).toEqual({held: [lockOf(bCopy), lockOf(imported)].sort(), pending: []});
  await b.props().onOpenFile!(file, async prompt => {expect(prompt.entry.id).toBe(imported); return "open";});
  await vi.waitFor(() => expect(b.id()).toBe(imported));
  await vi.waitFor(() => expect(b.warning()).toBeDefined());
  expect(locks.holder(lockOf(imported))).toBe(a.tab);
  expect(locks.query()).toEqual({held: [lockOf(imported)], pending: [lockOf(imported)]});
});

it("releases the held lock and cancels a queued request when tabs are disposed", async () => {
  const a = await openTab(); await settle();
  const w = a.id(), b = await openTab();
  await vi.waitFor(() => expect(b.warning()).toBeDefined());
  expect(locks.query()).toEqual({held: [lockOf(w)], pending: [lockOf(w)]});
  b.dispose(); await settle();
  expect(locks.query()).toEqual({held: [lockOf(w)], pending: []});
  a.dispose(); await settle();
  expect(locks.query()).toEqual({held: [], pending: []});
});

it("uses navigator.locks by default", async () => {
  Object.defineProperty(navigator, "locks", {configurable: true, value: locks.tab()});
  try {
    const a = await openTab(false); await settle();
    const b = await openTab(false);
    await vi.waitFor(() => expect(b.warning()).toBeDefined());
    expect(a.warning()).toBeUndefined();
    expect(locks.query()).toEqual({held: [lockOf(a.id())], pending: [lockOf(a.id())]});
  } finally {delete (navigator as {locks?: unknown}).locks;}
});

it("shows no warning and does not throw without navigator.locks", async () => {
  expect(navigator.locks).toBeUndefined();
  const a = await openTab(false); await settle();
  const b = await openTab(false); await settle();
  expect(b.id()).toBe(a.id());
  expect([a.warning(), b.warning()]).toEqual([undefined, undefined]);
  expect(locks.query()).toEqual({held: [], pending: []});
});
