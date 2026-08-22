import { describe, expect, it } from "vitest";
import { errorCodeToMessageKey } from "../FindDialog";

describe("FindDialog mutation errors", () => {
  it("uses the localized write-rejected fallback for spill-child replacements", () => {
    expect(errorCodeToMessageKey("spillChildDestination"))
      .toBe("find.writeRejected");
  });
});
