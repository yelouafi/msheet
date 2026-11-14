# Formula language and cell entry

## Automatic duration formats

Excel-probed entry shapes select `[h]:mm:ss` for extended hours and `mm:ss.0`
for fractional seconds. Existing built-in time-family codes keep time-shaped
input, including durations and fractions. Date and percent families remain
sticky within their own families. Overflow has its own `general` shape and
clears the number format on General and replaceable date, time, percent,
scientific and fraction families. The scientific-overflow replacement is
inferred from the family rule. Custom codes, including `[h]:mm`, `0.00`,
`yyyy-mm-dd` and `mmss.0`, remain literal and sticky.

Overflow becomes a numeric source with zero authored decimal places and no
percent flag; committed input uses the canonical localized number. Runtime
format settlement stores an explicit empty mask when clearing an inherited
axis format. Durations and fractions remain temporal sources. Their committed
literal uses elapsed hours and millisecond seconds so reparsing does not drop
days or discard millisecond fractions; zero fractional spellings retain `.0` (localized).
Fractional entry rounds half up to milliseconds, including carry. Excel probes
on 2026-11-14 confirm that date plus fraction keeps an existing `h:mm` format
and replaces `m/d/yy` with `mm:ss.0`.
The editor's whole-second spelling and elapsed-kind inference are separate
policies; this entry policy does not change them.
