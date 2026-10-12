// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {Children, isValidElement, type ReactElement, type ReactNode} from "react";
import type {Root} from "react-dom/client";
import {renderToStaticMarkup} from "react-dom/server";
import {installIndexedDb, storedLibraryContents} from "./indexeddb-test-storage";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {mountWorkbookWorkspace} from "../../mount-workbook-workspace";

afterEach(() => {vi.unstubAllGlobals(); localStorage.clear();});

function reloadFrom(tree: ReactElement<{children?: ReactNode}>) {
  let button: ReactElement<{onClick(): void}> | undefined;
  const visit = (element: ReactElement<{children?: ReactNode}>) => {
    if (element.type === "button") button = element as ReactElement<{onClick(): void}>;
    Children.forEach(element.props.children, child => {if (isValidElement<{children?: ReactNode}>(child)) visit(child);});
  };
  visit(tree);
  const browser = window, navigation: string[] = [];
  vi.stubGlobal("window", {location: {reload: () => {navigation.push("reload");}}});
  try {button!.props.onClick();} finally {vi.stubGlobal("window", browser);}
  expect(navigation).toEqual(["reload"]);
}

it.each([
  ["en", "Browser storage unavailable", "Your browser’s storage is unavailable, so msheet can’t open or save workbooks. Allow site data (it may be blocked in private browsing) and reload.", "Reload"],
  ["fr", "Stockage du navigateur indisponible", "Le stockage du navigateur est indisponible : msheet ne peut ni ouvrir ni enregistrer de classeurs. Autorisez les données de site (elles peuvent être bloquées en navigation privée), puis rechargez la page.", "Recharger"],
])("shows the storage-unavailable error in %s and creates no workbook without IndexedDB", async (language, heading, message, reload) => {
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
    const screen = document.createElement("div"); screen.innerHTML = html;
    expect(screen.querySelector("h1")?.textContent).toBe(heading);
    expect(screen.querySelectorAll("button")).toHaveLength(1);
    expect(screen.querySelector("button")?.textContent).toBe(reload);
    reloadFrom(rendered[0]);
    expect(html).not.toContain('data-testid="workbook-workspace"');
    expect(html).not.toContain('data-testid="workbook-grid"');
    expect(localStorage.length).toBe(1);
    expect(localStorage.getItem("msheet-workbook-library")).toBeNull();
  } finally {dispose();}
});

it.each([
  ["en", "Saved workbooks unavailable", "Saved workbooks could not be read from browser storage. Reload to try again.", "Reload"],
  ["fr", "Classeurs enregistrés indisponibles", "Les classeurs enregistrés n’ont pas pu être lus depuis le stockage du navigateur. Rechargez la page pour réessayer.", "Recharger"],
])("reports a startup catalog failure in %s without creating a workbook or changing any stored data", async (language, heading, message, reload) => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: language}));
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
    expect(html).toContain(message);
    const screen = document.createElement("div"); screen.innerHTML = html;
    expect(screen.querySelector("h1")?.textContent).toBe(heading);
    expect(screen.querySelectorAll("button")).toHaveLength(1);
    expect(screen.querySelector("button")?.textContent).toBe(reload);
    reloadFrom(rendered[0]);
    expect(html).not.toContain("IndexedDB");
    expect(html).not.toContain("private browsing");
    expect(html).not.toContain("navigation privée");
    expect(html).not.toContain('data-testid="workbook-workspace"');
    expect(html).not.toContain('data-testid="workbook-grid"');
    expect(report.mock.calls.map(args => (args[0] as Error).message)).toEqual(["Invalid workbook library metadata."]);
  } finally {dispose?.(); report.mockRestore();}
});
