# Excel-authored Pivot type oracle

`excel-authored-type-matrix.xlsx` was authored from a fresh workbook in desktop
Excel 16.114 (freshBook147), using UI entry in A1:L3, Insert PivotTable on a new
worksheet, and checking Integer. Decimal B2 was corrected from text `1.5` to
`=3/2`, followed by Refresh All and Save. This is not an msheet export, repair,
or import/resave. SHA-256:
`fc52ff05c8a34f696e178e597c97c13f8406b66e71cf74e9e18246415373be51`.

`pivot-cache-type-metadata.test.ts` pins all twelve field names, the literal type
attribute maps, and both actual inline cache records (n/s/d/b/e/m). The public
readXlsx/writeXlsx regression also rewrites all twelve type maps
while retaining the two literal inline records and empty dictionaries. Separate
fully shared and partially shared cases pin dictionary counts and record indexes;
type flags describe the union of dictionary and actual record values. Derived
non-database fields do not consume a record column. Optional extrema and
`longText` are outside this repair; Excel date extrema have normalization
differences. The original minimal diagnostic needed no extrema to open and
refresh without repair. Empty-cache exports have headless coverage but have not
been verified in desktop Excel.

Boolean and error values belong to the string class for containsString and
containsMixedTypes; blanks also make containsSemiMixedTypes true. See the
[Office sharedItems rules](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e6bf5edd-aa4c-40b5-8f43-b3da6b664823),
notes e and g–j. Number/boolean, decimal/error and boolean/error/text tests apply
those published rules in addition to the independently authored matrix.

The four `excel-authored-*subtotals*.xlsx` files were independently authored in
desktop Excel 16.114 from a fresh workbook after the type matrix (not repaired or
resaved msheet exports). Source A1:D3: Region, City, Sales, Units; East, A, 10, 1;
West, B, 20, 2. Insert PivotTable on a new sheet and check all four fields. Save
with subtotals enabled, then Design → Subtotals → Don't Show Subtotals and save
as disabled. Move City from Rows to Report Filter, save as page; move City from
Filters to Column Labels, save as column. `pivot-subtotal-items.test.ts` pins
each SHA-256 and the exact pivotFields XML. Enabled row fields have a final
default item; disabled row, column and page fields have only x=0 and x=1.
Enabled page/column writer coverage applies the same subtotal consistency rule;
those enabled placements are not independent Excel probes.
