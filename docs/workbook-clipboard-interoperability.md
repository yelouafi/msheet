# Clipboard interoperability evidence

Current verification is reconciled in `workbook-transfer-audit-1079.json`.
Earlier failed native/WebKit attempts remain diagnostic history; later passes
below supersede their verification status.

The replacement emits authenticated in-process capture markers, versioned native
range documents, a compatible legacy payload when representable, and plain TSV.
The native and compatibility payloads from the new producer are bound to their
companion text. Changed text invalidates both, so stale rich data cannot override
the text the destination actually received. An unsupported native envelope can
fall back to a valid compatibility flavor before falling back to text.

| Path | Current evidence |
| --- | --- |
| Replacement to independent replacement page | Actual macOS clipboard transfer through native copy/paste preserves translated formulas, bold formatting and border contributions. |
| Replacement to the explicit legacy fixture | Actual clipboard transfer through the legacy grid preserves formulas. Producer/consumer tests cover styles, borders, notes, hyperlinks, formula-based conditional formatting and validation, column widths, selected blanks and disjoint gaps. |
| Legacy app to replacement | Actual clipboard transfer and producer-fixture tests preserve rich cells. Foreign cuts are detached copies and never acquire source-deletion authority. |
| Context-menu paste | The actual WebKit async clipboard path exposed only text in the reproduced case, changing a formula to its calculated value. Native paste is now preferred and the rich system-clipboard regression passes. Async fallback, refusal and stale-destination cases have DOM tests. |
| Replacement to ordinary textarea | Actual native paste receives the expected TSV, including calculated formula values. |
| External plain text to replacement | Verified through the real system clipboard in isolated visible Chrome, including the compiled app, calculated formula value, autosave, exact undo/redo and reload. `.tmp/current-system-clipboard-external.log` records 12 passing assertions and verified clipboard restoration. The earlier WebKit timeout remains a failed diagnostic attempt. |

The legacy compatibility flavor preserves supported single-expression rules.
Runtime-owned rule projection reanchors their formulas before the adapter makes
coordinates relative. Disjoint fragments retain one rule population and original
priority. It also canonicalizes formula-looking non-text literals and supplies
the legacy text/boolean source tags, preventing their accidental recalculation.
Legacy consumers may add an apostrophe to a formula-looking text literal; its
value remains text. Captured errors and Paste Special values retain their types.

The older protocol cannot represent retained rule formula programs or multi-area
hyperlinks. The exporter omits the entire legacy flavor for those captures; the
native rich flavor remains available, and old consumers receive plain text.
This is a compatibility limitation, not a lossless reverse-format guarantee.

The integration work also fixed two boundary defects: JSON-omitted optional
border sides were rejected by the legacy transfer validator, and omitted optional
rule arrays were rejected by the runtime's range-document decoder. Focused tests
cover both valid omissions and malformed inputs.

Run the real rich-clipboard test with `npm run test:webview:clipboard`. It uses
Bun.WebView with separate ephemeral pages and a temporary compiled AppKit helper.
The helper saves every original clipboard flavor, verifies restoration, and
avoids overwriting a newer unrelated clipboard. It prints no original clipboard
data. Browser operations and helper processes have bounded waits, and a failed
restoration retains the recovery file rather than deleting it.

With the Mac unlocked, `MSHEET_SYSTEM_CLIPBOARD_EXTERNAL=1 npm run test:webview:clipboard`
also runs the external-text case, which defaults to isolated visible Chrome.
The rich path defaults to WebKit. The compiled-app rich pass is recorded in
`.tmp/current-system-clipboard-rich-same-origin.log` (7 assertions); prior host
exits remain failed attempts. These results establish the tested macOS/WebKit
and macOS/Chrome paths, without claiming Firefox or other-platform coverage.
