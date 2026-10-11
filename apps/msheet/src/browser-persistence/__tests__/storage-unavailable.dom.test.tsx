// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import type {ReactElement} from "react";
import type {Root} from "react-dom/client";
import {renderToStaticMarkup} from "react-dom/server";
import {installIndexedDb, storedLibraryContents} from "./indexeddb-test-storage";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {mountWorkbookWorkspace} from "../../mount-workbook-workspace";

afterEach(() => {vi.unstubAllGlobals(); localStorage.clear();});

it.each([
  ["en", "Browser storage unavailable. This app requires IndexedDB."],
  ["fr", "Stockage du navigateur indisponible. Cette application nécessite IndexedDB."],
])("shows the storage-unavailable error in %s and creates no workbook without IndexedDB", async (language, message) => {
  vi.stubGlobal("indexedDB", undefined);
  vi.stubGlobal("Worker", undefined);
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
  const rendered: ReactElement<{children: ReactElement<{role: string}>}>[] = [];
  const root = {render: (tree: ReactElement<{children: ReactElement<{role: string}>}>) => {rendered.push(tree);}, unmount: () => {}} as unknown as Root;
  const dispose = await mountWorkbookWorkspace(root);
  try {
    expect(rendered).toHaveLength(1);
    expect(rendered[0].props.children.props.role).toBe("alert");
    const html = renderToStaticMarkup(rendered[0]);
    expect(html).toContain('role="alert"');
    expect(html).toContain(message);
    expect(html).not.toContain('data-testid="workbook-workspace"');
    expect(html).not.toContain('data-testid="workbook-grid"');
    expect(localStorage.length).toBe(1);
    expect(localStorage.getItem("msheet-workbook-library")).toBeNull();
  } finally {dispose();}
});

it("reports a startup catalog failure without creating a workbook or changing any stored data", async () => {
  const factory = installIndexedDb();
  vi.stubGlobal("Worker", undefined);
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  const report = vi.spyOn(console, "error").mockImplementation(() => {});
  const repository = new IndexedDbWorkbookLibrary(factory);
  const record = await repository.create(new Uint8Array([0x1f, 0x8b, 0xff, 0x00]), "Keep");
  await repository.setActive(record.entry.id);
  const malformed = {...record.entry, version: 0};
  const before = await storedLibraryContents(factory, malformed);
  expect(before).toEqual({metadata: [malformed], documents: [new Uint8Array([0x1f, 0x8b, 0xff, 0x00])], preferences: [record.entry.id]});
  const rendered: ReactElement<{children: ReactElement<{role: string}>}>[] = [];
  const root = {render: (tree: ReactElement<{children: ReactElement<{role: string}>}>) => {rendered.push(tree);}, unmount: () => {}} as unknown as Root;
  let dispose: (() => void) | undefined;
  try {
    dispose = await mountWorkbookWorkspace(root);
    expect(await storedLibraryContents(factory)).toEqual(before);
    expect(rendered).toHaveLength(1);
    expect(rendered[0].props.children.props.role).toBe("alert");
    const html = renderToStaticMarkup(rendered[0]);
    expect(html).toContain("Browser storage unavailable. This app requires IndexedDB.");
    expect(html).not.toContain('data-testid="workbook-workspace"');
    expect(html).not.toContain('data-testid="workbook-grid"');
    expect(report.mock.calls.map(args => (args[0] as Error).message)).toEqual(["Invalid workbook library metadata."]);
  } finally {dispose?.(); report.mockRestore();}
});
