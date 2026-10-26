// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {InspectorRailView} from "../InspectorRailView";

beforeEach(() => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {
    readonly pointerId: number;
    constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}
  });
  window.localStorage.clear();
});
afterEach(() => {cleanup(); vi.unstubAllGlobals(); window.localStorage.clear();});

function setup() {
  const view = render(<InspectorRailView kind="chart" collapsed={false} displayLanguage="en" onCollapsedChange={() => {}}><aside>panel</aside></InspectorRailView>);
  const rail = view.getByTestId("inspector-rail"), handle = view.getByRole("separator", {name: "Resize inspector"});
  const drag = (pointerId: number) => {
    fireEvent.pointerDown(handle, {button: 0, pointerId, clientX: 1000});
    fireEvent.pointerMove(handle, {pointerId, clientX: 900});
    expect(rail.style.width).toBe("460px");
  };
  return {rail, handle, drag};
}

it("resizes by dragging and keeps the width once when lost capture follows pointerup", () => {
  const f = setup();
  expect(f.rail.style.width).toBe("360px");
  f.drag(1);
  fireEvent.pointerUp(f.handle, {pointerId: 1, clientX: 900});
  fireEvent.lostPointerCapture(f.handle, {pointerId: 1});
  expect(f.rail.style.width).toBe("460px");
  expect(window.localStorage.getItem("msheet-inspector-width")).toBe("460");
  expect(f.handle.getAttribute("aria-valuenow")).toBe("460");
});

it("restores the starting width on Escape or lost capture mid-drag, without persisting", () => {
  for (const cancel of [(handle: HTMLElement) => fireEvent.keyDown(handle, {key: "Escape"}),
    (handle: HTMLElement) => fireEvent.lostPointerCapture(handle, {pointerId: 1})]) {
    const f = setup();
    f.drag(1);
    cancel(f.handle);
    expect(f.rail.style.width).toBe("360px");
    fireEvent.pointerMove(f.handle, {pointerId: 1, clientX: 800});
    fireEvent.pointerUp(f.handle, {pointerId: 1, clientX: 800});
    expect(f.rail.style.width).toBe("360px");
    expect(window.localStorage.getItem("msheet-inspector-width")).toBeNull();
    cleanup();
  }
});

it("keeps a width the user never set within 40% of the window, and a set width as chosen", () => {
  let f = setup();
  expect([f.rail.style.width, f.rail.style.maxWidth]).toEqual(["360px", "40vw"]);
  f.drag(1); fireEvent.pointerUp(f.handle, {pointerId: 1, clientX: 900});
  expect([f.rail.style.width, f.rail.style.maxWidth]).toEqual(["460px", ""]);
  cleanup();
  f = setup();
  expect([f.rail.style.width, f.rail.style.maxWidth]).toEqual(["460px", ""]);
});
