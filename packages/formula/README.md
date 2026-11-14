# Formula formatting semantics

Temporal input kind follows the value-selected compiled display-format section.
Elapsed sections (`[h]`, `[m]`, `[s]`, including repeated-width fields) with only
elapsed and clock fields infer `time`. A duration section containing calendar
parts infers no temporal kind: mixing elapsed and calendar meaning has no safe
editor interpretation. This does not alter display rendering.

The shared inference helpers accept `{elapsed: "number"}` for consumers whose
semantic domain treats elapsed values as numbers; the default is `time`.
Pivots use that option by owner decision (2026-11-14). Ordinary clock formats
still infer time, and section selection still depends on the numeric value.

| Consumer | Elapsed-format policy |
| --- | --- |
| Runtime editor, Find Formulas, session formula bar | Time; negative values keep numeric editor text, and rounded times of at least one day upgrade to date-time. Existing regional spelling and serial epoch remain unchanged. |
| Runtime autofill lanes | Clock and elapsed seeds share the time kind and form arithmetic series without changing serial values. |
| Session filter menu | Number, as before: time kinds map to numeric filters. |
| Toolbar Series defaults, runtime calendar Fill Series | Number default; calendar series still exclude time. |
| XLSX autofilter date-column detection | Unchanged: only date kind qualifies. |
| XLSX cell import | Temporal time source with ISO input; elapsed serials receive no 1904 calendar offset. |
| Pivot source classification and grouped member layout | Explicit numeric elapsed policy; Values/Sum, numeric grouping, recommendations and grouped presentation retain their numeric behavior. |

Validation and Text to Columns do not call format-kind inference directly.
Their existing editor-text paths for source-less numeric cells inherit the
format-aware editor rule; typed sources retain their source-input policy.
TEXT/formula evaluation renders formats and does not use input-kind inference.
