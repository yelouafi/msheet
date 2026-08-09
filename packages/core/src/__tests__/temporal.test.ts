import { describe, expect, it } from "vitest";

import {
  buildDateSerial,
  formatTemporalInput,
  parseTemporalInput,
} from "../temporal";

describe("parseTemporalInput", () => {
  it("parses the supported date, time, and date-time shapes", () => {
    expect(parseTemporalInput("2026-08-07", "en-US")).toMatchObject({ kind: "date" });
    expect(parseTemporalInput("8/7/2026", "en-US")).toMatchObject({ kind: "date" });
    expect(parseTemporalInput("22-MAY-2011", "en-US")).toMatchObject({ kind: "date" });
    expect(parseTemporalInput("13:45:10", "en-US")).toMatchObject({ kind: "time" });
    expect(parseTemporalInput("2026-08-07 13:45", "en-US")).toMatchObject({
      kind: "date-time",
    });
  });

  it("rejects ordinary prose and long date-like text", () => {
    expect(parseTemporalInput("Article 12", "en-US")).toBeNull();
    expect(parseTemporalInput("Published in bulletin 12.34", "en-US")).toBeNull();
    expect(parseTemporalInput(`2026-08-07 ${"notes ".repeat(20)}`, "en-US")).toBeNull();
  });

  it("reparses localized dates whose separators contain bidi controls", () => {
    const serialNumber = buildDateSerial(2026, 8, 1);
    const formatted = formatTemporalInput(serialNumber, "date", "ar-EG", "dmy");
    expect(parseTemporalInput(formatted, "ar-EG", "dmy")).toEqual({
      kind: "date",
      serialNumber,
    });
  });
});
