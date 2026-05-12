import { describe, expect, it } from "vitest";
import {
  createGridRootScrollContentSize,
  createGridRootScrollModel,
  resolveGridRootScrollBy,
  resolveGridRootScrollTo,
} from "../grid-root-scroll-model";

describe("grid root scroll model", () => {
  it("creates content size from chrome, layout, and frozen panes", () => {
    expect(createGridRootScrollContentSize({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      freeze: {
        height: 48,
        width: 100,
      },
      layout: {
        height: 240,
        width: 500,
      },
    })).toEqual({
      height: 312,
      width: 650,
    });
  });

  it("creates max scroll bounds from content and viewport size", () => {
    expect(createGridRootScrollModel({
      contentSize: {
        height: 312,
        width: 650,
      },
      viewportSize: {
        height: 180,
        width: 320,
      },
    })).toEqual({
      contentHeight: 312,
      contentWidth: 650,
      maxScrollLeft: 330,
      maxScrollTop: 132,
      viewportHeight: 180,
      viewportWidth: 320,
    });
  });

  it("clamps scroll-to intents into the valid scroll range", () => {
    const model = createGridRootScrollModel({
      contentSize: {
        height: 312,
        width: 650,
      },
      viewportSize: {
        height: 180,
        width: 320,
      },
    });

    expect(resolveGridRootScrollTo(model, {
      scrollLeft: 999,
      scrollTop: -10,
    })).toEqual({
      scrollLeft: 330,
      scrollTop: 0,
    });
  });

  it("clamps scroll-by intents into the valid scroll range", () => {
    const model = createGridRootScrollModel({
      contentSize: {
        height: 312,
        width: 650,
      },
      viewportSize: {
        height: 180,
        width: 320,
      },
    });

    expect(resolveGridRootScrollBy(
      model,
      {
        scrollLeft: 300,
        scrollTop: 120,
      },
      {
        deltaLeft: 80,
        deltaTop: -200,
      },
    )).toEqual({
      scrollLeft: 330,
      scrollTop: 0,
    });
  });
});
