// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {waitFor, fireEvent} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import {installIndexedDb} from "../browser-persistence/__tests__/indexeddb-test-storage";
import {activeStoredWorkbook} from "./workbook-library-test-storage";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

let openFile: (file: File) => Promise<void>;
vi.mock("../ui/WorkbookWorkspace", () => ({WorkbookWorkspace(props: {onOpenFile(file: File): Promise<void>}) {
  openFile = props.onOpenFile;
  return <input aria-label="Cell edit" />;
}}));
let dispose: (() => void) | undefined;
afterEach(() => {dispose?.(); dispose = undefined; document.body.replaceChildren(); localStorage.clear(); vi.unstubAllGlobals();});

it("commits the inert DOM lock before file reading begins and keeps Cancel outside it", async () => {
  installIndexedDb(); vi.stubGlobal("Worker", undefined);
  const encoder = new TextEncoder();
  vi.stubGlobal("TextEncoder", class {encode(value?: string) {return new Uint8Array(encoder.encode(value));}});
  localStorage.setItem("msheet-ui-settings", JSON.stringify({displayLanguage: "en"}));
  const container = document.createElement("div"); document.body.append(container);
  dispose = await mountWorkbookWorkspace(createRoot(container));
  await waitFor(() => expect(container.querySelector("input")).not.toBeNull());
  const before = await activeStoredWorkbook();
  let release!: (buffer: ArrayBuffer) => void;
  let readLock: {inert: boolean} | null = null;
  const pending = openFile({name: "Large.msheet", size: before.document.length, arrayBuffer: () => {
    const root = container.querySelector('[data-testid="workbook-workspace-root"]')!;
    readLock = {inert: root.hasAttribute("inert")};
    return new Promise<ArrayBuffer>(resolve => {release = resolve;});
  }} as File);
  try {
    await waitFor(() => expect(readLock).not.toBeNull());
    expect(readLock).toEqual({inert: true});
    await waitFor(() => expect(container.querySelector('[data-testid="workbook-open-progress"]')).not.toBeNull());
    const root = container.querySelector('[data-testid="workbook-workspace-root"]')!, notice = container.querySelector('[data-testid="workbook-open-progress"]')!;
    expect(root.contains(notice)).toBe(false); expect(container.querySelectorAll("button")).toHaveLength(1);
    fireEvent.click(container.querySelector("button")!);
    await pending;
    await waitFor(() => expect(root.hasAttribute("inert")).toBe(false));
    expect(container.querySelector('[data-testid="workbook-open-progress"]')).toBeNull();
    expect(await activeStoredWorkbook()).toEqual(before);
  } finally {release(new Uint8Array(before.document).buffer); await pending;}
});
