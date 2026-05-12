import { describe, expect, it } from "vitest";
import {
  createGridRootScrollCommand,
  isGridRootApplyScrollCommand,
  isSameGridRootScroll,
} from "../grid-root-scroll-command";

describe("grid root scroll command", () => {
  it("creates no command when scroll is unchanged", () => {
    expect(createGridRootScrollCommand({
      currentScroll: {
        scrollLeft: 12,
        scrollTop: 24,
      },
      nextScroll: {
        scrollLeft: 12,
        scrollTop: 24,
      },
    })).toEqual({
      type: "none",
    });
  });

  it("creates an apply command when scroll changes", () => {
    const command = createGridRootScrollCommand({
      currentScroll: {
        scrollLeft: 12,
        scrollTop: 24,
      },
      nextScroll: {
        scrollLeft: 48,
        scrollTop: 96,
      },
    });

    expect(command).toEqual({
      scroll: {
        scrollLeft: 48,
        scrollTop: 96,
      },
      type: "apply-scroll",
    });
    expect(isGridRootApplyScrollCommand(command)).toBe(true);
  });

  it("compares scroll snapshots", () => {
    expect(isSameGridRootScroll(
      {
        scrollLeft: 12,
        scrollTop: 24,
      },
      {
        scrollLeft: 12,
        scrollTop: 24,
      },
    )).toBe(true);
    expect(isSameGridRootScroll(
      {
        scrollLeft: 12,
        scrollTop: 24,
      },
      {
        scrollLeft: 13,
        scrollTop: 24,
      },
    )).toBe(false);
  });
});
