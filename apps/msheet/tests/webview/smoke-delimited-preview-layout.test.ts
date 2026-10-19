import {test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exerciseDelimitedPreviewLayout} from "./workbook-delimited-preview-layout-behavior";

for (const width of [1440, 900]) test(`CSV preview contains scrolling and supports native controls at ${width}x900`, async () => {
  const {server, origin} = await startCompiledWorkbookServer();
  try {
    await using view = new Bun.WebView({width, height: 900,
      backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    await exerciseDelimitedPreviewLayout(view, origin, width);
  } finally {server.stop(true);}
}, 60000);
