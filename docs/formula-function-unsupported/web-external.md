# WEB — Web / External / Google-Specific (Unsupported)

Forward-looking specification for a batch of 17 web-, external-service-, and
Google-Workspace-specific functions that are **not implemented today** in the
msheet formula engine. This document is intended to seed future conformity-harness
cases once implementation (or mocking) infrastructure is in place. Every section
is authored from vendor documentation only; no msheet-internal engine references.

> **Roadmap status — IMPORTANT.**
> The overwhelming majority of functions in this batch depend on live network
> I/O, an external Google service (Translate, Finance, Drive, Gemini), or a host
> rendering surface (rich-cell images, sparkline glyphs, clickable hyperlinks).
> They are therefore **NOT harness-feasible in the standard headless engine**
> without one of: (a) a runtime-injected fetcher / service layer, (b) a mocked
> external-call boundary, or (c) a thick host adapter that produces stable
> fixtures. Only two functions in this batch — **ENCODEURL** and **ISURL** —
> are pure syntactic transforms and therefore testable against the usual
> headless harness with no extra plumbing. `HYPERLINK` is partially testable
> for its scalar return-value semantics (friendly-name / link-location string),
> although the rendered click target is a host concern.

## Summary

| Function | Vendor Baseline | Requires External I/O / Host | One-line Summary | Primary Source |
| --- | --- | --- | --- | --- |
| AI | Google (2025, beta / Workspace Experiments) | Yes (Gemini service) | Generate text with Gemini from an inline prompt and optional range context. | support.google.com/docs/answer/15820999 |
| DETECTLANGUAGE | Google | Yes (Translate service) | Return ISO 639-1 language code for text or single-column range. | support.google.com/docs/answer/3093278 |
| ENCODEURL | Excel (Windows/Office desktop, not Excel-on-web/Mac) | No (pure transform) | Percent-encode non-alphanumeric characters in a URL string. | support.microsoft.com/en-us/office/encodeurl-function-07c7fb90-7c60-4bff-8687-fac50fe33d0e |
| FILTERXML | Excel (Windows desktop only; not web/Mac) | Pure on in-memory string, but typically composed with WEBSERVICE | Run an XPath query against an XML string and return the matched node(s). | support.microsoft.com/en-us/office/filterxml-function-4df72efc-11ec-4951-86f5-c1374812f5b7 |
| GOOGLEFINANCE | Google | Yes (Finance service) | Return current or historical securities data for a ticker. | support.google.com/docs/answer/3093281 |
| GOOGLETRANSLATE | Google | Yes (Translate service) | Translate text between two languages using Google Translate. | support.google.com/docs/answer/3093331 |
| HYPERLINK | Mixed (Excel + Google; host-rendered) | Host (click target); value is plain string | Return `friendly_name` (or `link_location`) as the cell value; host renders a clickable link. | support.microsoft.com/en-us/office/hyperlink-function-333c7ce6-c5ae-4164-9c47-7de9b76f577f / support.google.com/docs/answer/3093313 |
| IMAGE | Mixed (Google-native; Excel 365 has a distinct IMAGE) | Yes (image fetch + host renderer) | Render an image from a URL inside a cell. Signatures differ by vendor. | support.microsoft.com/en-us/office/image-function-7e112975-5e52-4f2a-b9da-1d913d51f5d5 / support.google.com/docs/answer/3093333 |
| IMPORTDATA | Google | Yes (HTTP fetch) | Import remote CSV or TSV and spill into a range. | support.google.com/docs/answer/3093335 |
| IMPORTFEED | Google | Yes (HTTP fetch) | Import RSS/ATOM feed entries or metadata. | support.google.com/docs/answer/3093337 |
| IMPORTHTML | Google | Yes (HTTP fetch) | Extract the Nth `<table>` or `<ul>/<ol>` from a web page. | support.google.com/docs/answer/3093339 |
| IMPORTRANGE | Google | Yes (cross-spreadsheet fetch + permission handshake) | Import a range from another Google Sheets file. | support.google.com/docs/answer/3093340 |
| IMPORTXML | Google | Yes (HTTP fetch) | Run an XPath query against a URL-fetched XML/HTML document. | support.google.com/docs/answer/3093342 |
| ISURL | Google | No (pure classifier against known-URL rules) | Return TRUE if value looks like a recognised URL. | support.google.com/docs/answer/3256501 |
| QUERY | Google | Mostly pure over a range; evaluates Google Visualization API query language | Run SQL-like query (SELECT / WHERE / GROUP BY / ORDER BY / PIVOT) against a range. | support.google.com/docs/answer/3093343 |
| SPARKLINE | Google | Host (renders an in-cell chart glyph) | Render a miniature line/bar/column/winloss chart inside a single cell. | support.google.com/docs/answer/3093289 |
| WEBSERVICE | Excel (Windows desktop only; absent from Excel-on-web/Mac) | Yes (HTTP GET) | GET a URL and return the response body as a string. | support.microsoft.com/en-us/office/webservice-function-0546a35a-ecc6-4739-aed7-c0b7ce1562c4 |

---

## AI

### Vendor baseline
Google baseline — **beta**, surfaced through Workspace Experiments / Gemini-in-Workspace
rollouts in 2025.

### Signature
`AI(prompt, [range])` (the alias `GEMINI(prompt, [range])` resolves to the same function).

- `prompt` (required) — string describing the desired output.
- `range` (optional) — a range whose values are attached as context for the prompt.

### Semantics
Invokes the Gemini generation service. Returns text produced by the model. Since
October 2025 the function is additionally grounded in Google Search results for
up-to-date answers. Supported tasks include text generation, summarisation,
classification, sentiment analysis, data extraction, translation, and (per
vendor docs) emitting Python snippets for advanced workflows.

### Edge cases & errors
- Rate-limited: "short term and long term generation limits" apply; long-term
  cap enforces a 24-hour cooldown.
- Max 350 cells containing AI functions may be generated simultaneously.
- Cannot be embedded inside other formulas (no `IF(..., AI(...), ...)`).
- Does not see the rest of the spreadsheet nor Drive files unless explicitly
  included via the `range` argument.
- Returns text only — no numeric coercion guarantees, no array/spill contract.
- Error text `AI function not available` when user is outside the trusted-tester
  group, admin policy blocks the feature, or the account language is not
  supported.
- No undo/redo for AI-generated cell contents.

### Host-coupling / harness-feasibility note
**Not harness-feasible.** Requires a live Gemini endpoint. Non-determinism of
model output rules out fixed-expected-value testing; only a mocked service layer
with canned responses could anchor regression cases.

### Array / spill behavior
Docs describe scalar text output per cell. No spill contract.

### Sources
- https://support.google.com/docs/answer/15820999
- https://support.google.com/docs/answer/15877199
- https://workspaceupdates.googleblog.com/2025/10/enhanced-ai-function-sheets-google-search.html

### Candidate harness cases
Not harness-feasible without a service mock. Argument-validation candidate:
- `=AI()` → error (missing required `prompt`).

---

## DETECTLANGUAGE

### Vendor baseline
Google baseline.

### Signature
`DETECTLANGUAGE(text_or_range)` — single argument; range must be a single column.

### Semantics
Returns the ISO 639-1 language code for the given text. When a range is
supplied the first non-empty cell's text is evaluated (per vendor docs:
"If the range specified contains multiple languages, the first text found will
be evaluated").

### Edge cases & errors
- Multi-column range argument is rejected by vendor docs.
- Empty input behaviour / ambiguous text behaviour unspecified in public docs.

### Host-coupling / harness-feasibility note
**Not harness-feasible** without mocking Google's language-detection service.

### Array / spill behavior
Scalar string output.

### Sources
- https://support.google.com/docs/answer/3093278

### Candidate harness cases
Argument-validation only:
- `=DETECTLANGUAGE(A1:B1)` → error (multi-column range).

---

## ENCODEURL

### Vendor baseline
Excel (Microsoft 365, Excel 2016+ on Windows desktop). **Not available** in
Excel for the web or Excel for Mac — on Mac the function appears in the gallery
but relies on Windows OS features and will not return a result.

### Signature
`ENCODEURL(text)` — single required string argument.

### Semantics
Returns a URL-encoded string: non-alphanumeric characters are replaced with `%`
followed by a two-digit hexadecimal code. Follows the Windows URL-encoding
conventions: spaces encode as `%20`, slashes as `%2F`, colons as `%3A`, etc.

### Edge cases & errors
- Docs do not enumerate specific error conditions beyond platform unavailability.
- Long inputs are limited only by the 32,767-character cell-text limit.
- Typically composed with `WEBSERVICE` (e.g.
  `=WEBSERVICE("…?symbol=" & ENCODEURL(C2))`).

### Host-coupling / harness-feasibility note
**Pure syntactic transform — HARNESS-FEASIBLE.** No network or host concerns.
Implementation is a direct percent-encoder.

### Array / spill behavior
Scalar string output. Broadcast behaviour across a range is inherited from the
normal Excel scalar-over-array lifting contract.

### Sources
- https://support.microsoft.com/en-us/office/encodeurl-function-07c7fb90-7c60-4bff-8687-fac50fe33d0e

### Candidate harness cases
- `=ENCODEURL("http://contoso.sharepoint.com/Finance/Profit and Loss Statement.xlsx")`
  → `"http%3A%2F%2Fcontoso.sharepoint.com%2FFinance%2FProfit%20and%20Loss%20Statement.xlsx"`
- `=ENCODEURL("a b+c")` → `"a%20b%2Bc"`
- `=ENCODEURL("")` → `""`

---

## FILTERXML

### Vendor baseline
Excel (Microsoft 365, Excel 2016+ on Windows desktop). **Not available** in
Excel for the web or Excel for Mac (same Windows-features dependency as
`ENCODEURL`).

### Signature
`FILTERXML(xml, xpath)`

- `xml` — string in valid XML format.
- `xpath` — string in standard XPath format.

### Semantics
Runs the XPath expression against the XML string and returns the matched
node(s). In dynamic-array Excel the result spills across cells; in legacy Excel
the caller enters it via `Ctrl+Shift+Enter`.

### Edge cases & errors
- `#VALUE!` when `xml` is not valid XML.
- `#VALUE!` when `xml` contains a namespace whose prefix is not valid.
- Returns an empty/`#N/A`-style result when the XPath matches nothing (docs
  imply but do not fully specify).
- Commonly composed with `WEBSERVICE` + `ENCODEURL`, but `FILTERXML` itself
  does not perform network I/O — it operates on the in-memory `xml` string.

### Host-coupling / harness-feasibility note
**Partially harness-feasible.** The function itself is a pure XPath evaluator
over a string, so it is testable in a headless engine if an XPath engine
(browser `DOMParser` or a compatible library) is available. Argument-validation
(invalid XML → `#VALUE!`) is trivially testable. Typical usage, however,
composes with `WEBSERVICE`, which is Windows-only — so realistic end-to-end
cases still require external I/O.

### Array / spill behavior
Array-native: multiple XPath matches spill down a column.

### Sources
- https://support.microsoft.com/en-us/office/filterxml-function-4df72efc-11ec-4951-86f5-c1374812f5b7

### Candidate harness cases
(If/when an XPath evaluator is shipped.)
- `=FILTERXML("<a><b>x</b></a>", "//b")` → `"x"`
- `=FILTERXML("not xml", "//b")` → `#VALUE!`

---

## GOOGLEFINANCE

### Vendor baseline
Google baseline.

### Signature
`GOOGLEFINANCE(ticker, [attribute], [start_date], [end_date|num_days], [interval])`

- `ticker` (required) — `"EXCHANGE:SYMBOL"` (e.g. `"NASDAQ:GOOG"`).
- `attribute` (optional) — defaults to `"price"`. Real-time set includes
  `price`, `priceopen`, `high`, `low`, `volume`, `marketcap`, `tradetime`,
  `datadelay`, `volumeavg`, `pe`, `eps`, `high52`, `low52`, `change`,
  `beta`, `changepct`, `closeyest`, `shares`, `currency`.
- `start_date`, `end_date|num_days`, `interval` — presence of any of these
  switches the call to historical mode; supported historical attributes are
  `open`, `close`, `high`, `low`, `volume`, `all`. Interval is `"DAILY"` /
  `"WEEKLY"` or `1` / `7`.

### Semantics
Real-time quotes or historical time-series. Real-time mode returns a scalar;
historical mode returns a 2-D table with headers (even when only one day is
requested).

### Edge cases & errors
- Real-time prices are delayed up to 20 minutes.
- `#N/A` when the Sheets API / Apps Script tries to read historical data (the
  historical path is not exposed programmatically).
- Date arguments are interpreted as noon UTC; exchanges closing earlier may
  show a one-day shift.
- Some attributes unavailable for mutual funds, indices, or non-US exchanges.
- Professional financial use is restricted per vendor ToS.

### Host-coupling / harness-feasibility note
**Not harness-feasible.** Requires Google's Finance data service.

### Array / spill behavior
- Real-time: scalar.
- Historical: 2-D spill (header row + N data rows, M columns depending on
  `attribute`).

### Sources
- https://support.google.com/docs/answer/3093281

### Candidate harness cases
Not feasible without a service mock. Argument-validation:
- `=GOOGLEFINANCE()` → error (missing required ticker).

---

## GOOGLETRANSLATE

### Vendor baseline
Google baseline.

### Signature
`GOOGLETRANSLATE(text, [source_language, target_language])`

- `text` (required).
- `source_language` (optional) — ISO 639-1 code or `"auto"` (default).
- `target_language` (optional) — ISO 639-1 code; defaults to the spreadsheet's
  system language.

### Semantics
Calls Google Translate and returns the translated string.

### Edge cases & errors
- When `source_language` is omitted, `target_language` must also be omitted.
- Invalid language codes: behaviour unspecified in public docs (in practice
  surfaces as `#VALUE!`).
- Untranslatable or empty input: unspecified in public docs.

### Host-coupling / harness-feasibility note
**Not harness-feasible** without mocking the Translate service. Output is
service-version-dependent and can change over time even for identical inputs.

### Array / spill behavior
Scalar string per call. Broadcasting across a range follows standard scalar-
over-array lifting.

### Sources
- https://support.google.com/docs/answer/3093331

### Candidate harness cases
Argument-validation only:
- `=GOOGLETRANSLATE("Hello", "en")` → error (target_language missing while
  source_language was specified).

---

## HYPERLINK

### Vendor baseline
Mixed (both Excel and Google). UI-rendering behaviour differs between vendors.

### Signature
- Excel: `HYPERLINK(link_location, [friendly_name])`
- Google: `HYPERLINK(url, [link_label])`

Both signatures take one required target string and one optional display string.

### Semantics
Creates a clickable link in the cell. The **formula value** is a plain string:
`friendly_name` if supplied, otherwise `link_location` / `url`. Rendering the
link as a clickable element is a host concern.

Excel accepts a wide range of `link_location` forms:
- Web URLs (`http://…`)
- `mailto:` addresses
- Local paths / UNC paths (`D:\folder\file.xlsx`, `\\SERVER\SHARE\file.xlsx`)
- In-workbook references (`Sheet1!A10`, named ranges, Word bookmarks)

Excel-for-the-web restricts support to web URLs only.

Google accepts: `http://`, `https://`, `mailto:`, `aim:`, `ftp://`, `gopher://`,
`telnet://`, `news://`. If no protocol is specified, `http://` is prepended.
Unsupported protocols render as plain text.

### Edge cases & errors
- Excel: if `friendly_name` evaluates to an error, the error value is the cell
  result.
- Google: an empty-string label (`""`) displays a blank cell while the link
  stays clickable; an error URL propagates the error.
- Google: quotes around literal arguments are required — omission is an error.

### Host-coupling / harness-feasibility note
**Partially harness-feasible.** The computed cell value (the plain string
returned by the formula engine) is a deterministic function of arguments and
can be asserted in headless tests. Anything concerning the cell being
*clickable* is a host/UI concern and not testable in the engine.

### Array / spill behavior
Scalar per call.

### Sources
- https://support.microsoft.com/en-us/office/hyperlink-function-333c7ce6-c5ae-4164-9c47-7de9b76f577f
- https://support.google.com/docs/answer/3093313

### Candidate harness cases
- `=HYPERLINK("https://example.com", "Example")` → cell value `"Example"`.
- `=HYPERLINK("https://example.com")` → cell value `"https://example.com"`.
- `=HYPERLINK("https://example.com", NA())` → `#N/A` (error propagation in
  `friendly_name`).

---

## IMAGE

### Vendor baseline
**Mixed** — both vendors ship an `IMAGE` function, but signatures and mode
semantics differ. Both depend on the host renderer.

### Signature
- **Google** (original, 2015): `IMAGE(url, [mode], [height], [width])`
  - `mode` default `1`:
    - `1` — fit to cell, preserve aspect ratio (default).
    - `2` — stretch/compress to fill cell, ignore aspect ratio.
    - `3` — original size (may crop).
    - `4` — custom; `height` and `width` (pixels) then apply.
  - `height` / `width` only meaningful when `mode = 4`.
- **Excel 365** (rolled out 2022+): `IMAGE(source, [alt_text], [sizing], [height], [width])`
  - `sizing`:
    - `0` — fit cell, preserve aspect ratio.
    - `1` — fill cell, ignore aspect ratio.
    - `2` — original size.
    - `3` — custom (height / width required).
  - `height` / `width` in pixels, only when `sizing = 3`.
  - Only `https` URLs are accepted for `source`.
  - Supported formats: BMP, JPG/JPEG, GIF, TIFF, PNG, ICO, WEBP (WEBP is
    unsupported on Excel-on-web / Android).

### Semantics
Fetch an image from a URL, render it inside the cell. The formula cell itself
holds a rich-image value, not a pure scalar.

### Edge cases & errors
- Google:
  - URLs hosted on `drive.google.com` are disallowed.
  - SVG is unsupported.
  - The URL argument cannot call volatile functions (`NOW`, `RAND`, `RANDBETWEEN`).
- Excel 365:
  - `#VALUE!` for unsupported image formats, non-string arguments, `sizing`
    outside `0–3`, `sizing = 3` without valid `height`/`width`, or passing
    `height`/`width` with `sizing` in `0–2`.
  - `#CONNECT!` for network / server failures.
  - `#BLOCKED!` when security settings block the fetch.
  - Authenticated URLs and redirected URLs are blocked.
  - URLs over 255 characters should be moved into a cell and referenced.

### Host-coupling / harness-feasibility note
**Not harness-feasible** in the standard headless engine: requires an image
fetch and a host-side rich-cell renderer. The engine's only plausible contract
is that the cell value is a typed image reference — which only becomes testable
with a host adapter.

### Array / spill behavior
Scalar rich-cell value per call.

### Sources
- https://support.google.com/docs/answer/3093333
- https://support.microsoft.com/en-us/office/image-function-7e112975-5e52-4f2a-b9da-1d913d51f5d5

### Candidate harness cases
Argument-validation only (Excel 365 semantics):
- `=IMAGE("https://example.com/x.png", "alt", 5)` → `#VALUE!` (sizing out of range).

---

## IMPORTDATA

### Vendor baseline
Google baseline.

### Signature
`IMPORTDATA(url)` — single required URL argument.

### Semantics
Fetches the URL, parses the body as CSV or TSV (auto-detected by delimiter),
and spills the table into the anchor cell.

### Edge cases & errors
- URL must include a protocol (`http://` / `https://`).
- Ambiguous delimiter or non-CSV/TSV content: unspecified.
- Large-file behaviour is governed by Google's per-function quota (not
  enumerated in public docs).

### Host-coupling / harness-feasibility note
**Not harness-feasible** without a network mock.

### Array / spill behavior
Array-native: spills a 2-D table.

### Sources
- https://support.google.com/docs/answer/3093335

### Candidate harness cases
Argument-validation only:
- `=IMPORTDATA()` → error (missing URL).

---

## IMPORTFEED

### Vendor baseline
Google baseline.

### Signature
`IMPORTFEED(url, [query], [headers], [num_items])`

- `url` (required).
- `query` (optional, default `"items"`) — one of `"feed"`, `"feed <title|description|author|url>"`,
  `"items"`, `"items <title|summary|url|created>"`.
- `headers` (optional, default `FALSE`).
- `num_items` (optional; default = all items in the feed).

### Semantics
Parses an RSS or ATOM feed and returns either feed metadata or a table of items.

### Edge cases & errors
- Malformed feed: unspecified in vendor docs (surfaces as `#N/A` in practice).
- Behaviour for private / auth-requiring feeds: not guaranteed.

### Host-coupling / harness-feasibility note
**Not harness-feasible** without a network mock.

### Array / spill behavior
Array-native: spills metadata row or multi-row/column item table.

### Sources
- https://support.google.com/docs/answer/3093337

### Candidate harness cases
Argument-validation only:
- `=IMPORTFEED("https://example.com/feed", "items bogus")` → `#VALUE!`
  (invalid query subtype).

---

## IMPORTHTML

### Vendor baseline
Google baseline.

### Signature
`IMPORTHTML(url, query, index)`

- `url` (required).
- `query` (required) — `"table"` or `"list"`.
- `index` (required, 1-based) — which table or list on the page to extract.
  Indexes are maintained separately per query type.

### Semantics
Fetches the HTML page and extracts the Nth `<table>` (when `query = "table"`)
or Nth `<ul>` / `<ol>` (when `query = "list"`) into a spilled range.

### Edge cases & errors
- Invalid `query` (anything other than `"table"` / `"list"`): surfaces as
  `#VALUE!`.
- `index` out of range: surfaces as `#N/A`.

### Host-coupling / harness-feasibility note
**Not harness-feasible** without a network mock.

### Array / spill behavior
Array-native: spills a 2-D table (for `"table"`) or column (for `"list"`).

### Sources
- https://support.google.com/docs/answer/3093339

### Candidate harness cases
Argument-validation only:
- `=IMPORTHTML("https://example.com", "grid", 1)` → `#VALUE!` (invalid query).

---

## IMPORTRANGE

### Vendor baseline
Google baseline.

### Signature
`IMPORTRANGE(spreadsheet_url, range_string)`

- `spreadsheet_url` — URL (or file-ID URL) of another Google Sheets file.
- `range_string` — `"[sheet_name!]range"` (e.g. `"Sheet1!A2:B6"`). Sheet name
  is optional; defaults to the first sheet.

### Semantics
Imports a rectangular range from another Google Sheets document. Live:
edits to the source propagate to destinations that currently hold the cache.

### Edge cases & errors
- First use from a given source prompts a permission handshake:
  - Cell shows `#REF!` with an "Allow Access" button when the caller owns (or
    can request) access.
  - When caller does not own the source, the owner must share access first.
- Once access is granted, any editor on the destination can use the function.
- `#ERROR!` when the destination references volatile functions (`NOW`, `RAND`,
  `RANDBETWEEN`) in the source range.
- `"Loading…"` state when too many IMPORTRANGE calls throttle the request
  pipeline.
- 10 MB cap on data returned per request.
- Refresh cadence: every hour while the destination sheet is open.

### Host-coupling / harness-feasibility note
**Not harness-feasible.** Requires a second spreadsheet context, a permission
model, and a hosted fetcher.

### Array / spill behavior
Array-native: 2-D spill sized to the referenced range.

### Sources
- https://support.google.com/docs/answer/3093340

### Candidate harness cases
Argument-validation only:
- `=IMPORTRANGE("not a url", "A1")` → `#REF!` / `#VALUE!` (permission / URL
  parse error).

---

## IMPORTXML

### Vendor baseline
Google baseline.

### Signature
`IMPORTXML(url, xpath_query, [locale])`

- `url` — page URL (must include protocol).
- `xpath_query` — XPath expression.
- `locale` (optional) — BCP-47 language/region tag used for parsing numeric
  and date literals in the response; defaults to the document locale.

### Semantics
Fetches and parses XML-like structured data (XML, HTML, CSV, TSV, RSS/ATOM)
from the URL and evaluates the XPath expression against it.

### Edge cases & errors
- Bad XPath: unspecified in vendor docs (surfaces as `#N/A` / `#ERROR!`).
- Malformed content: vendor docs defer to a best-effort parser; failure
  surfaces as `#N/A`.

### Host-coupling / harness-feasibility note
**Not harness-feasible** without a network mock. (The pure XPath-over-string
primitive is testable in isolation; see `FILTERXML`.)

### Array / spill behavior
Array-native: one match per spilled row.

### Sources
- https://support.google.com/docs/answer/3093342

### Candidate harness cases
Argument-validation only:
- `=IMPORTXML("https://example.com")` → error (missing required `xpath_query`).

---

## ISURL

### Vendor baseline
Google baseline.

### Signature
`ISURL(value)` — single argument.

### Semantics
Returns `TRUE` if the argument parses as a URL that Google Sheets would auto-
hyperlink, otherwise `FALSE`. Protocol is not strictly required — bare domains
like `"google.com"` and `"www.google.com"` are recognised. Recognised protocols
per Google docs: `ftp`, `http`, `https`, `gopher`, `mailto`, `news`, `telnet`,
`aim`. URLs with unlisted top-level domains may return `FALSE` even if
technically valid.

### Edge cases & errors
- Non-string argument: coerced to string per the usual rules.
- Empty string: returns `FALSE`.
- Leading/trailing whitespace: vendor docs do not specify; test the behaviour
  against reference.

### Host-coupling / harness-feasibility note
**Pure classifier — HARNESS-FEASIBLE.** Implementation is a syntactic check
against the Google-docs-defined protocol list plus TLD heuristics. No network
calls. Reference behaviour can be captured with fixture comparisons against
known outputs from Google Sheets.

### Array / spill behavior
Scalar boolean per call.

### Sources
- https://support.google.com/docs/answer/3256501

### Candidate harness cases
- `=ISURL("http://www.google.com")` → `TRUE`
- `=ISURL("www.google.com")` → `TRUE`
- `=ISURL("google.com")` → `TRUE`
- `=ISURL("hello world")` → `FALSE`
- `=ISURL("mailto:foo@example.com")` → `TRUE`
- `=ISURL("")` → `FALSE`

---

## QUERY

### Vendor baseline
Google baseline.

### Signature
`QUERY(data, query, [headers])`

- `data` — range to query. Columns are typed by majority cell type; minority
  types become null.
- `query` — string in the **Google Visualization API query language**.
- `headers` (optional) — integer count of header rows. If omitted or `-1`,
  Sheets auto-detects.

### Semantics
Evaluates a SQL-like query against the supplied range. The Google Visualization
API query language supports:
- `SELECT` (columns, constants, scalar functions)
- `WHERE` (comparison / LIKE / matches operators)
- `GROUP BY` with aggregations (`sum`, `avg`, `count`, `max`, `min`)
- `PIVOT` (turn column values into new columns)
- `ORDER BY` (`asc` / `desc`)
- `LIMIT` / `OFFSET`
- `LABEL` (rename output column headers)
- `FORMAT` (format output)
- `OPTIONS` (e.g. `no_values`)

Column references use `A`, `B`, `C`, … when `data` has letter-addressed columns
(a direct range reference like `A2:D100`), or `Col1`, `Col2`, … when `data` is
an expression that doesn't preserve column letters (e.g. an array literal or
the output of another function).

### Edge cases & errors
- `#VALUE!` on query-language parse errors.
- Type-coerced columns: cells whose type is in the minority for the column
  become null in the query's view.
- `data` expressions that do not expose letter columns force the use of
  `ColN` notation.
- The `PIVOT` clause removes `SELECT` aggregates that are already implicit in
  pivot grouping.

### Host-coupling / harness-feasibility note
**Largely pure** — no network I/O — but the query language is a non-trivial
parser+planner+evaluator. If/when the engine ships a Google-Viz-QL compiler
this function becomes harness-feasible for the query language subset supported.
Until then, only argument-validation is testable.

### Array / spill behavior
Array-native: spills a rectangular result with optional header row (determined
by `SELECT` projection and `GROUP BY` / `PIVOT` shape).

### Sources
- https://support.google.com/docs/answer/3093343
- https://developers.google.com/chart/interactive/docs/querylanguage

### Candidate harness cases
Argument-validation only (until a query-language evaluator exists):
- `=QUERY(A1:B3, "select bogus syntax")` → `#VALUE!`.

---

## SPARKLINE

### Vendor baseline
Google baseline.

### Signature
`SPARKLINE(data, [options])`

- `data` — range or array of numeric values.
- `options` — optional key/value map (either a two-column range or an inline
  `{}` array literal with `"option","value"` pairs).

### Semantics
Renders a miniature chart inside a single cell. The formula cell holds a
rich-chart value rather than a scalar. The `charttype` option selects:
- `"line"` (default) — line graph.
- `"bar"` — horizontal stacked bar.
- `"column"` — column chart.
- `"winloss"` — column chart for binary +/- outcomes.

Per-chart-type options (per vendor docs):
- Line: `xmin`, `xmax`, `ymin`, `ymax`, `color`, `empty`, `nan`, `rtl`,
  `linewidth`.
- Column / winloss: `color`, `lowcolor`, `highcolor`, `firstcolor`, `lastcolor`,
  `negcolor`, `empty`, `nan`, `axis`, `axiscolor`, `ymin`, `ymax`, `rtl`.
- Bar: `max`, `color1`, `color2`, `empty`, `nan`, `rtl`.

Cross-cutting: `empty` ∈ {`"zero"`, `"ignore"`}; `nan` ∈ {`"convert"`,
`"ignore"`}; colours accept CSS names or hex.

### Edge cases & errors
- Non-numeric entries fall through `nan` handling (`convert` vs `ignore`).
- Empty cells are handled by the `empty` option.
- Invalid `charttype` value: surfaces as `#N/A` / `#VALUE!` (not fully
  specified in vendor docs).

### Host-coupling / harness-feasibility note
**Not harness-feasible.** Output is a rendered glyph — purely a host concern.

### Array / spill behavior
Scalar rich-cell value.

### Sources
- https://support.google.com/docs/answer/3093289

### Candidate harness cases
Not feasible beyond arg-count validation.

---

## WEBSERVICE

### Vendor baseline
Excel **Windows desktop only**. Appears in Excel-for-Mac's function gallery
but does not execute. **Not available** in Excel-on-the-web. Microsoft's later
web-functions guidance describes WEBSERVICE as still present in desktop Excel
2016 / 2019 / 2021 / 2024 / Microsoft 365 but increasingly disfavoured in
favour of Power Query for web data.

### Signature
`WEBSERVICE(url)` — single URL string argument.

### Semantics
Performs an HTTP(S) GET against `url` and returns the response body as a
string.

### Edge cases & errors
- `#VALUE!` when the fetch fails to retrieve data.
- `#VALUE!` when the response exceeds the 32,767-character cell limit.
- `#VALUE!` when `url` exceeds 2,048 characters (GET request limit).
- `#VALUE!` for unsupported protocols (`ftp://`, `file://`, etc. — only
  `http`/`https` are accepted).
- Typical composition: pre-encode URLs with `ENCODEURL`, then pass the
  response body into `FILTERXML`.

### Host-coupling / harness-feasibility note
**Not harness-feasible.** Requires a live HTTP client; output is
non-deterministic.

### Array / spill behavior
Scalar string result.

### Sources
- https://support.microsoft.com/en-us/office/webservice-function-0546a35a-ecc6-4739-aed7-c0b7ce1562c4
- https://support.microsoft.com/en-us/office/web-functions-reference-2b2fb1f0-5107-4020-a563-7dd9cfae2343

### Candidate harness cases
Argument-validation only:
- `=WEBSERVICE("ftp://example.com")` → `#VALUE!` (unsupported protocol).
- `=WEBSERVICE(REPT("x", 3000))` → `#VALUE!` (URL exceeds 2048 chars).

---

## Cross-cutting notes

- **Harness-feasible today:** `ENCODEURL`, `ISURL` — both are pure syntactic
  transforms.
- **Partially harness-feasible:**
  - `HYPERLINK` — the scalar cell value (friendly name or link location) is
    deterministic.
  - `FILTERXML` — pure XPath-over-string when an XPath engine is shipped.
  - `QUERY` — pure over its `data` argument if a Google-Viz-QL evaluator is
    shipped.
- **Not harness-feasible without a runtime layer or service mock:** everything
  else in this batch — `AI`, `DETECTLANGUAGE`, `GOOGLEFINANCE`,
  `GOOGLETRANSLATE`, `IMAGE` (both vendors), `IMPORTDATA`, `IMPORTFEED`,
  `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `SPARKLINE`, `WEBSERVICE`.
- **Platform gotchas worth encoding in the gap report:** `ENCODEURL`,
  `FILTERXML`, `WEBSERVICE` are all Excel-Windows-desktop-only and missing
  from Excel-on-the-web; `IMAGE` has diverging Excel and Google signatures;
  `HYPERLINK`'s rendering semantics differ between Excel, Excel-on-web, and
  Google.
