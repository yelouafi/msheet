# Imported insertion fixture

`reigate-assets.xlsx` is the untouched Reigate & Banstead public asset register,
from https://www.reigate-banstead.gov.uk/download/downloads/id/7119/asset_register_dataset.xlsx.
Copied byte-for-byte from the original real-workbook pilot download; no import
padding or workbook repair was applied.

SHA-256: `b86560a2d97a2999bb1b6be83e50848bc7440b41de21bcf0e280d23bc220dde1`.

The primary sheet, `Asset Register Dataset November`, has 483 rows, 21 populated
columns (26 after default import sizing), 8,562 populated cells, and 474 unique
asset IDs in column B. A483 is `Returned 474 rows (from 1 to 474) of 556 rows.`
All 474 IDs belong to the preservation oracle, including IDs outside the A0 prefix.
