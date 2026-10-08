# LibreOffice XLSX fixture provenance

These binary workbooks are a pinned subset of LibreOffice Calc's mature XLSX
regression corpus. Tests never download fixtures at runtime.

- Upstream repository: <https://github.com/LibreOffice/core>
- Pinned revision: `365de006d14c50ea7de82330f780d58c10518718`
- Upstream directory: `sc/qa/unit/data/xlsx/`
- Upstream license notices: <https://github.com/LibreOffice/core/blob/365de006d14c50ea7de82330f780d58c10518718/COPYING>

Vendored files:

- `cell-value.xlsx`
- `preserve-whitespace.xlsx`
- `cell-borders.xlsx`
- `autofilter.xlsx`
- `colorscale.xlsx`
- `freezePaneStartCell.xlsx`
- `page_scale.xlsx`
- `totalsRowFunction.xlsx`
- `hidden_sheets.xlsx`
- `named-ranges-global.xlsx`
- `data_validation_test.xlsx`
- `TableStyleTest.xlsx`
- `hyperlink.xlsx`
- `tdf165180_date1904.xlsx`

`packages/xlsx/external-tests/xlsx-corpus-manifest.ts` records the SHA-256
digest, format-native expectation, known-gap ratchet, and upstream LibreOffice
assertion location for every file.
When updating the corpus, pin a new full revision, review the upstream license
notices, update all changed digests, and explain every expectation change.
