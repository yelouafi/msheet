import {expect, it} from "vitest";
import {workbookSaveStateText} from "../WorkbookIdentityHeader";
import {getUiStrings} from "../ui-messages";

const en = getUiStrings("en").t, fr = getUiStrings("fr").t;
const linked = {name: "Plan.msheet", upToDate: true}, behind = {name: "Plan.msheet", upToDate: false};

it("says the browser copy failed or is saving, linked or not", () => {
  expect(workbookSaveStateText("error", null, en).text).toBe("Save failed");
  expect(workbookSaveStateText("error", linked, en).text).toBe("Save failed");
  expect(workbookSaveStateText("saving", null, en).text).toBe("Saving…");
  expect(workbookSaveStateText("saving", behind, en).text).toBe("Saving…");
});

it("names the linked file when it holds the saved version, and says when it does not yet", () => {
  expect(workbookSaveStateText("saved", linked, en).text).toBe("Saved to Plan.msheet");
  expect(workbookSaveStateText("saved", behind, en, "⌘S")).toEqual({text: "Not saved to Plan.msheet yet",
    detail: "Saved in this browser. Press ⌘S to save to Plan.msheet."});
  expect(workbookSaveStateText("saved", linked, fr).text).toBe("Enregistré dans Plan.msheet");
  expect(workbookSaveStateText("saved", behind, fr, "Ctrl+S")).toEqual({text: "Pas encore enregistré dans Plan.msheet",
    detail: "Enregistré dans ce navigateur. Appuyez sur Ctrl+S pour enregistrer dans Plan.msheet."});
  expect(workbookSaveStateText("saved", linked, en).detail).toBe(
    "This workbook is stored in this browser and linked to Plan.msheet on disk. Save writes the file; autosave only updates this browser.");
});

it("says saved only in this browser without a linked file", () => {
  expect(workbookSaveStateText("saved", null, en)).toEqual({text: "Saved in this browser",
    detail: "This workbook is stored in this browser on this device. Use File > Save as… to keep a file on disk."});
  expect(workbookSaveStateText("saved", undefined, fr).text).toBe("Enregistré dans ce navigateur");
});
