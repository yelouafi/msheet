// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {usePointerGesture, type PointerGestureOptions} from "../kit/use-pointer-gesture";

beforeEach(() => vi.stubGlobal("PointerEvent", class extends MouseEvent {
  readonly pointerId: number;
  constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}
}));
afterEach(() => {cleanup(); vi.unstubAllGlobals();});

function setup(options?: PointerGestureOptions) {
  const log: string[] = [], captured = new Set<number>();
  function Probe() {
    const gesture = usePointerGesture({
      onMove: event => log.push(`move ${event.pointerId} ${event.clientX}`),
      onEnd: event => log.push(`end ${event.pointerId} ${event.clientX}`),
      onCancel: () => log.push("cancel"),
    }, options);
    return <div data-testid="target" onPointerDown={event => log.push(gesture.begin(event) ? `begin ${event.pointerId}` : `refused ${event.pointerId}`)} />;
  }
  const view = render(<Probe />), target = view.getByTestId("target");
  Object.assign(target, {
    setPointerCapture: (id: number) => {captured.add(id);},
    hasPointerCapture: (id: number) => captured.has(id),
    releasePointerCapture: (id: number) => {captured.delete(id);},
  });
  return {log, captured, view, target};
}

it("captures the pointer, follows only that pointer, and ends once even when lost capture follows pointerup", () => {
  const f = setup();
  fireEvent.pointerDown(f.target, {pointerId: 1, clientX: 10});
  expect([...f.captured]).toEqual([1]);
  fireEvent.pointerDown(f.target, {pointerId: 2, clientX: 10});
  fireEvent.pointerMove(window, {pointerId: 2, clientX: 99});
  fireEvent.pointerUp(window, {pointerId: 2, clientX: 99});
  fireEvent.pointerMove(document.body, {pointerId: 1, clientX: 30});
  fireEvent.pointerUp(document.body, {pointerId: 1, clientX: 40});
  expect([...f.captured]).toEqual([]);
  fireEvent.lostPointerCapture(f.target, {pointerId: 1});
  fireEvent.keyDown(window, {key: "Escape"});
  fireEvent.pointerMove(window, {pointerId: 1, clientX: 50});
  expect(f.log).toEqual(["begin 1", "refused 2", "move 1 30", "end 1 40"]);
});

it("sees the end of a gesture whose element stops propagation", () => {
  const f = setup();
  const stop = (event: Event) => event.stopPropagation();
  f.target.addEventListener("pointerup", stop);
  fireEvent.pointerDown(f.target, {pointerId: 1, clientX: 10});
  fireEvent.pointerUp(f.target, {pointerId: 1, clientX: 20});
  expect(f.log).toEqual(["begin 1", "end 1 20"]);
});

it("cancels on Escape, pointercancel, lost capture, window blur and unmount, never ending afterwards", () => {
  const cancellations: [string, (f: ReturnType<typeof setup>) => void][] = [
    ["Escape", () => fireEvent.keyDown(window, {key: "Escape"})],
    ["pointercancel", () => fireEvent.pointerCancel(window, {pointerId: 1})],
    ["lostpointercapture", f => fireEvent.lostPointerCapture(f.target, {pointerId: 1})],
    ["blur", () => fireEvent.blur(window)],
    ["unmount", f => f.view.unmount()],
  ];
  expect(cancellations).toHaveLength(5);
  for (const [, cancel] of cancellations) {
    const f = setup();
    fireEvent.pointerDown(f.target, {pointerId: 1, clientX: 10});
    cancel(f);
    expect([...f.captured]).toEqual([]);
    fireEvent.pointerUp(window, {pointerId: 1, clientX: 20});
    expect(f.log).toEqual(["begin 1", "cancel"]);
    cleanup();
  }
});

it("prevents Escape's default and stops it only when asked", () => {
  const seen: boolean[] = [];
  const listener = (event: KeyboardEvent) => seen.push(event.defaultPrevented);
  window.addEventListener("keydown", listener);
  try {
    for (const options of [{}, {stopEscapePropagation: true}]) {
      const f = setup(options);
      fireEvent.pointerDown(f.target, {pointerId: 1, clientX: 10});
      fireEvent.keyDown(document.body, {key: "Escape"});
      expect(f.log).toEqual(["begin 1", "cancel"]);
      fireEvent.keyDown(document.body, {key: "Escape"});
      cleanup();
    }
  } finally {window.removeEventListener("keydown", listener);}
  // Passing: cancelled (prevented), idle (not prevented). Stopping: cancelled (never seen), idle (not prevented).
  expect(seen).toEqual([true, false, false]);
});
