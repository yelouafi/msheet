import {expect, test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {openWorkbookBrowser} from "./workbook-browser";

test("nested IF recalculates the active branch in the browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    const ui = await openWorkbookBrowser(view, origin);
    await ui.goTo("A1");
    await ui.paste("TRUE\t7\t7\t=IF(A1,IF(B1>0,B1,C1),C1)");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 7});
    await ui.goTo("A1"); await ui.paste("FALSE");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 7});
    await ui.goTo("B1"); await ui.paste("8");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 7});
    await ui.goTo("C1"); await ui.paste("9");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 9});
  } catch (error) {await captureFailure(view, "webview-if-compiler-failure"); throw error;}
}, 25_000);
