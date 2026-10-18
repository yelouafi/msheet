import {expect, test} from "bun:test";
import {cellAddress, interactionTarget, observeSelectionOnFrame} from "./selection-frame-probe";

test("waits past an incorrect intermediate label for the exact target frame", async () => {
  const callbacks: Array<() => void> = [];
  let time = 100, nameBox = "A1";
  const observation = observeSelectionOnFrame({beforeNameBox: "A1", expectedSelection: {row: 2, col: 2},
    dispatchAt: 100, now: () => time, readNameBox: () => nameBox,
    requestFrame: callback => {callbacks.push(callback);}});
  time = 116; nameBox = "B2"; callbacks.shift()!();
  expect(callbacks).toHaveLength(1);
  time = 132; nameBox = "C3"; callbacks.shift()!();
  expect(await observation).toEqual({selectionMatched: true, expectedNameBox: "C3", observedNameBox: "C3",
    selectionObservedOnFrameMs: 32});
});

test("rejects an already-selected target before scheduling an observation frame", () => {
  const callbacks: Array<() => void> = [];
  expect(() => observeSelectionOnFrame({beforeNameBox: "C3", expectedSelection: {row: 2, col: 2},
    dispatchAt: 100, now: () => 100, readNameBox: () => "C3",
    requestFrame: callback => {callbacks.push(callback);}})).toThrow("already selected");
  expect(callbacks).toHaveLength(0);
});

test("a stalled selection keeps the dispatch-to-frame duration and reports a mismatch", async () => {
  const callbacks: Array<() => void> = [];
  let time = 100, nameBox = "A1";
  const observation = observeSelectionOnFrame({beforeNameBox: "A1", expectedSelection: {row: 2, col: 2},
    dispatchAt: 100, now: () => time, readNameBox: () => nameBox,
    requestFrame: callback => {callbacks.push(callback);}});
  time = 116; nameBox = "B2"; callbacks.shift()!();
  time = 1_101; callbacks.shift()!();
  expect(await observation).toEqual({selectionMatched: false, expectedNameBox: "C3", observedNameBox: "B2",
    selectionObservedOnFrameMs: 1_001});
});

test("times out when no animation frame arrives", async () => {
  const callbacks: Array<() => void> = [];
  const dispatchAt = performance.now();
  const observation = observeSelectionOnFrame({beforeNameBox: "A1", expectedSelection: {row: 2, col: 2},
    dispatchAt, now: () => performance.now(), readNameBox: () => "A1",
    requestFrame: callback => {callbacks.push(callback);}, timeoutMs: 10});
  const result = await observation;
  expect(result.selectionMatched).toBe(false);
  expect(result.expectedNameBox).toBe("C3");
  expect(result.observedNameBox).toBe("A1");
  expect(result.selectionObservedOnFrameMs).toBeGreaterThan(0);
  expect(callbacks).toHaveLength(1);
  callbacks.shift()!();
  expect(callbacks).toHaveLength(0);
});

test("does not count a target label seen only by the timeout timer", async () => {
  const callbacks: Array<() => void> = [];
  let nameBox = "A1";
  const observation = observeSelectionOnFrame({beforeNameBox: "A1", expectedSelection: {row: 2, col: 2},
    dispatchAt: performance.now(), now: () => performance.now(), readNameBox: () => nameBox,
    requestFrame: callback => {callbacks.push(callback);}, timeoutMs: 10});
  nameBox = "C3";
  const result = await observation;
  expect(result).toMatchObject({selectionMatched: false, expectedNameBox: "C3", observedNameBox: "C3"});
  expect(callbacks).toHaveLength(1);
});

test("targets are derived from the dispatched navigation", () => {
  expect(interactionTarget("C3", "keyboard", 2)).toEqual({row: 3, col: 2});
  expect(interactionTarget("E5", "keyboard", 4)).toEqual({row: 5, col: 4});
  expect(interactionTarget("A1", "pointer", 1)).toEqual({row: 2, col: 2});
  expect(interactionTarget("C4", "pointer", 3)).toEqual({row: 4, col: 4});
  expect(cellAddress({row: 0, col: 26})).toBe("AA1");
});
