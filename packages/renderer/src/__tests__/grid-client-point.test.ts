import { describe, expect, it } from "vitest";
import {
  createGridVirtualScrollPointHost,
  getGridClientPoint,
  getGridViewportScrollSnapshot,
} from "../grid-client-point";

describe("grid client point", () => {
  it("creates a point host from a client rect host and virtual viewport", () => {
    const host = createGridVirtualScrollPointHost(
      {
        getBoundingClientRect: () => ({
          left: 12,
          top: 24,
        }),
      },
      {
        scrollLeft: 100,
        scrollTop: 200,
      },
    );

    expect(host).not.toBeNull();
    expect(host ? getGridClientPoint(host, 20, 40) : null).toEqual({
      x: 8,
      y: 16,
    });
    expect(host ? getGridViewportScrollSnapshot(host) : null).toEqual({
      scrollLeft: 100,
      scrollTop: 200,
    });
  });

  it("returns null when the rect host is unavailable", () => {
    expect(createGridVirtualScrollPointHost(null, {
      scrollLeft: 0,
      scrollTop: 0,
    })).toBeNull();
  });
});
