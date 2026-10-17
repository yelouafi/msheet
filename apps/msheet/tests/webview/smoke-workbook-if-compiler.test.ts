import {expect, test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {openWorkbookBrowser} from "./workbook-browser";

test("mixed eager and lazy compiled calls recalculate active branches in the browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    const ui = await openWorkbookBrowser(view, origin);
    await ui.goTo("A1");
    await ui.paste('TRUE\t7\t7\t=IF(A1,IF(B1>0,B1,C1),C1)\t=ABS(IF(A1,-B1,C1))\t=ROUND(ABS(B1)+0.49)\t=IF(A1,ROUND(B1),ABS(C1))\t=SQRT(B1^2)\t=MOD(-B1,C1)\t=LEN("😀"&B1)\t=ISNUMBER(IF(A1,1/0,B1))\t=IF(A1,SUM(B1:C1),LEN(B1))');
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 4))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 5))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 6))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 7))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 8))?.value).toEqual({kind: "number", value: 0});
    expect((await ui.cell(0, 9))?.value).toEqual({kind: "number", value: 2});
    expect((await ui.cell(0, 10))?.value).toBe(false);
    expect((await ui.cell(0, 11))?.value).toEqual({kind: "number", value: 14});
    await ui.goTo("A1"); await ui.paste("FALSE");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 4))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 10))?.value).toBe(true);
    expect((await ui.cell(0, 11))?.value).toEqual({kind: "number", value: 1});
    await ui.goTo("B1"); await ui.paste("8");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 7});
    expect((await ui.cell(0, 5))?.value).toEqual({kind: "number", value: 8});
    await ui.goTo("C1"); await ui.paste("9");
    expect((await ui.cell(0, 3))?.value).toEqual({kind: "number", value: 9});
    expect((await ui.cell(0, 4))?.value).toEqual({kind: "number", value: 9});
    expect((await ui.cell(0, 6))?.value).toEqual({kind: "number", value: 9});
  } catch (error) {await captureFailure(view, "webview-if-compiler-failure"); throw error;}
}, 25_000);
