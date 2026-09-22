import { describe, expect, it, vi } from "vitest";
import {
  isSafeHyperlinkUrl,
  openSafeHyperlinkUrl,
} from "../hyperlink-browser";

describe("hyperlink host safety", () => {
  it("allows only explicit supported protocols", () => {
    expect(isSafeHyperlinkUrl("https://example.com/path")).toBe(true);
    expect(isSafeHyperlinkUrl("http://example.com")).toBe(true);
    expect(isSafeHyperlinkUrl("mailto:help@example.com")).toBe(true);
    expect(isSafeHyperlinkUrl("javascript:alert(1)")).toBe(false);
    expect(isSafeHyperlinkUrl("data:text/html,hello")).toBe(false);
    expect(isSafeHyperlinkUrl("https://example.com\njavascript:alert(1)")).toBe(false);
  });

  it("opens a safe target in an isolated tab and never calls the host for unsafe input", () => {
    const opened = { opener: {} } as Window;
    const openWindow = vi.fn(() => opened);
    expect(openSafeHyperlinkUrl("https://example.com", openWindow)).toBe(true);
    expect(openWindow).toHaveBeenCalledWith(
      "https://example.com",
      "_blank",
      "noopener,noreferrer",
    );
    expect(opened.opener).toBeNull();

    openWindow.mockClear();
    expect(openSafeHyperlinkUrl("file:///etc/passwd", openWindow)).toBe(false);
    expect(openWindow).not.toHaveBeenCalled();
  });
});
