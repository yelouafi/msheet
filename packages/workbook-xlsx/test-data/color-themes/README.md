These independent reference workbooks were supplied for the approved color-theme contract.

- `custom-source.xlsx` was authored from raw OOXML independently of msheet, then opened in Excel 16.114. It contains a non-Office complete palette, all 12 numeric color slots, paired theme/RGB font/fill/border controls on two sheets, font0 theme1, and 10+20=30 numeric controls.
- `font-filter-reference.xlsx` was authored independently and saved in Excel 16.114 after selecting Automatic font color. A2 inherits font0 theme1, A3 explicitly uses theme1, A4 uses RGB404040. Only row4 is hidden. The criterion has cellColor=0 and its DXF uses fill.fgColor auto=1.
- `palette-filter-reference.xlsx` was saved by Excel 16.114 with a fixed RGB156082 fill criterion after changing accent1 to4472c4. Excel retained stale visible A2 until Reapply. msheet intentionally settles this criterion immediately on import.

The independent source fixtures establish source meanings. Pivot role/refresh
and fresh Pivot no-repair acceptance remain separate from the theme/table checks below.

`fixed-table-excel-resaved.xlsx` is an actual Excel 16.114 UI resave of the
headless msheet table-only companion `fixed-table-only-source.xlsx` (2026-10-21).
The source opened without repair. The operator selected Colors → Office
2013–2022 and clicked Save; G2 changed from pink to blue while fixed teal/white
headers, emphasized columns and bands stayed fixed. Excel retained all ten
nonempty RGB role definitions and all four table flags, omitted empty second
stripes/default stripe sizes, and quantized G2's theme4 tint to
0.499984740745262. Its font0 remains theme1. This is a headless companion control,
not checkpoint D's fresh production export/Excel/reimport acceptance.

`excel-palette-resaved.xlsx` is the unchanged actual Excel 16.114 resave of the
corrected production-browser `final-for-excel-D.xlsx` export (2026-10-21), after
native/XLSX reopening and continued authoring in msheet. The fresh export opened
without repair. The operator selected Colors → Office 2013–2022, clicked the
actual Save button, observed Saved to My Mac, then closed the workbook. SHA-256:
`04d23255f97dd8bd4b22a056c9857427f27d327f371ffcc114c40246a636cd9c`.

Excel changed the palette and retained all 24 original plain/tinted dk1 versus
explicit RGB font/fill/border controls across both sheets, including the literal
half-tint serialization `0.499984740745262`. The first sheet also retains the
new F3/G3 font and F5/G5 fill pairs, all four linked F7 and explicit RGB G7
borders, the fixed table, F10=13/H10=33 and F9=10/G9=20/H9=30. The owning adapter
regression covers palette/history, continued numeric edits and native/XLSX reopen.
The production browser continuation reads this durable fixture at widths 1280
and 900:

```sh
bun test apps/msheet/tests/webview/color-theme-excel-continuation.test.ts
```

Run against the current compiled production app; this theme/table acceptance
makes no Pivot cache, refresh or external-application lossless-resave claim.
