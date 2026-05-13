// @vitest-environment jsdom

import { describe, expect, it } from "vitest";
import {
  getGridRootElementProps,
} from "../grid-dom-bridge";

describe("grid DOM bridge", () => {
  it("creates root element host props without interaction listeners", () => {
    const gridRef = {
      current: document.createElement("div"),
    };
    const props = getGridRootElementProps({
      gridRef,
      host: {
        className: "grid-root",
        style: {
          flex: "1 1 0%",
          minWidth: "0",
          outline: "none",
          overflow: "hidden",
          position: "relative",
          userSelect: "none",
        },
        tabIndex: 0,
        testId: "grid-root",
      },
    });

    expect(props).toEqual({
      "data-testid": "grid-root",
      className: "grid-root",
      ref: gridRef,
      style: {
        flex: "1 1 0%",
        minWidth: "0",
        outline: "none",
        overflow: "hidden",
        position: "relative",
        userSelect: "none",
      },
      tabIndex: 0,
    });
    expect("onKeyDown" in props).toBe(false);
    expect("onWheel" in props).toBe(false);
  });

});
