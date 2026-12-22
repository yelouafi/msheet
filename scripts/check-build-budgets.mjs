import { readdir, readFile, stat } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { gzipSync } from "node:zlib";

const ASSET_DIRECTORY = path.resolve("apps/msheet/dist/assets");

// Bundle budget policy: these ceilings change only in a commit whose message
// justifies the increase and states the measured before/after. Agents must not
// raise a ceiling on their own initiative; stop and ask the owner instead.
// Earlier per-feature raises: `git log -p scripts/check-build-budgets.mjs`.
// Owner decision, 2026-10-12 (docs/roadmap.md M2): replace the 960,000-byte
// total JS gzip ceiling with before-grid-usable gzip <= 820,000 bytes and
// all emitted JS gzip <= 1,050,000 bytes, including workers. Formula packs
// are needed before the grid is usable; keeping them lazy is not a goal.
// Owner decision, 2026-10-15: accept construction's bundle increase and finish
// program consumption. Combined measured raw JS: 3,703,438 -> 3,716,208 B.
// Set only total raw JS to 3,720,000 B; the owner specified no numeric ceiling.
// Owner decision, 2026-10-15: merge slice 4 after its acceptance findings.
// Measured raw JS: 3,718,902 -> 3,725,290 B (+6,388 B). Set only total raw JS
// to 3,730,000 B to cover the approved build; other ceilings stay unchanged.
// Owner decision, 2026-10-15: promote shared native authored pages. Measured raw
// JS: 3,726,204 -> 3,735,614 B (+9,410 B). Raise only total raw JS to the
// explicitly approved 3,740,000 B; other ceilings stay unchanged.
// Owner decision, 2026-10-16: merge direct numeric dependency construction.
// Measured raw JS: 3,738,903 -> 3,741,057 B (+2,154 B). Raise only total raw
// JS to the explicitly approved 3,742,000 B; other ceilings stay unchanged.
// Owner decision, 2026-10-19: ship the CSV/TSV import-control slice. Recorded
// baseline -> reviewed build: 3,741,810 -> 3,750,328 B (+8,518 B). Raise only
// total raw JS to the approved 3,751,000 B; other ceilings stay unchanged.
// Owner decision, 2026-10-19: ship interpreter LET with lexical/callable scope
// and Excel-compatible XLSX local parameters. Measured raw JS: 3,750,328 ->
// 3,755,294 B (+4,966 B). Raise only total raw JS to the explicitly approved
// 3,756,000 B; other ceilings and performance thresholds stay unchanged.
// Owner decision, 2026-10-19: ship calculated HYPERLINK navigation through the
// existing link UI/boundary. Measured raw JS: 3,755,294 -> 3,759,992 B (+4,698 B).
// Raise only total raw JS to the explicitly approved 3,761,000 B; other ceilings
// and performance thresholds stay unchanged.
// Owner decision, 2026-10-20: ship atomic whole-axis insertion growth and
// worksheet-bound reference projection. Measured raw JS: 3,760,856 -> 3,761,411 B
// (+555 B). Raise only total raw JS by the approved minimum 411 B to 3,761,411 B;
// all other ceilings and performance thresholds stay unchanged.
// Owner decision, 2026-10-20: ship bounded partial cuts inside worksheet filters.
// Measured raw JS: 3,761,373 -> 3,763,240 B (+1,867 B). Raise only total raw JS
// by the approved minimum 1,829 B, from 3,761,411 to 3,763,240 B; all other
// ceilings and performance thresholds stay unchanged.
// Owner decision, 2026-10-20: ship live dynamic spill references. Measured raw
// JS: 3,763,240 -> 3,767,413 B (+4,173 B). Raise only total raw JS by the
// explicitly approved 4,173 B; all other ceilings and performance thresholds
// stay unchanged.
// Owner decision, 2026-10-20: ship bounded explicit implicit intersection (@).
// Measured raw JS: 3,767,413 -> 3,768,506 B (+1,093 B). Raise only total raw
// JS by the explicitly approved 1,093 B; all other ceilings stay unchanged.
// Owner decision, 2026-10-20: ship selected reference reads for explicit @.
// Measured raw JS: 3,768,506 -> 3,770,515 B (+2,009 B). Raise only total raw
// JS by the explicitly approved 2,009 B; all other ceilings stay unchanged.
// Owner decision, 2026-10-20: ship bounded Excel-edited legacy cell semantics.
// Measured raw JS: 3,770,515 -> 3,774,227 B (+3,712 B). Raise only total raw
// JS by the explicitly approved 3,712 B; all other ceilings stay unchanged.
// Owner decision, 2026-10-20: ship local workbook working-position restoration.
// Measured raw JS: 3,774,227 -> 3,779,104 B (+4,877 B). Raise only total raw
// JS by the explicitly approved 4,877 B; all other ceilings stay unchanged.
// Owner decision, 2026-10-20: ship ordinary cell-note authoring and viewing.
// Measured raw JS: 3,779,104 -> 3,789,363 B (+10,259 B). Raise only total raw
// JS by the explicitly approved 10,259 B; all other ceilings stay unchanged.
// Owner decision, 2026-10-20: ship passwordless worksheet-protection authoring.
// Measured raw JS: 3,789,363 -> 3,804,510 B (+15,147 B). Raise only total raw
// JS by the explicitly approved 15,147 B; all other ceilings stay unchanged.
// Owner decision, 2026-10-27: close the UI shell cleanup (docs/roadmap.md
// "UI shell cleanup", 2026-10-21 to 2026-10-27). Its temporary allowance is
// removed and the owner approved the final numbers as the new base. Raise
// only the four exceeded ceilings to exactly the measured values:
// - before-grid gzip: 823,786 -> 837,139 B (+13,353);
// - largest JS raw: 1,510,233 -> 1,536,053 B (+25,820);
// - largest JS gzip: 403,113 -> 411,619 B (+8,506);
// - total raw JS: 3,843,487 -> 3,847,217 B (+3,730).
// Total JS gzip and largest CSS stayed under their ceilings and are unchanged.
// Owner decision, 2026-10-28: ship real-Excel open compatibility (relationship
// and forbidden-character tolerance, per-sheet PivotTable names) and the
// once-per-snapshot format reader that removes multi-second render freezes.
// Raise only the four exceeded ceilings to exactly the measured values:
// - largest JS raw: 1,536,053 -> 1,537,530 B (+1,477);
// - largest JS gzip: 411,619 -> 412,886 B (+1,267);
// - total raw JS: 3,847,217 -> 3,852,672 B (+5,455);
// - before-grid gzip: 837,139 -> 838,518 B (+1,379).
// Owner decision, 2026-10-28 (second): ship ST_Xstring escaping, XLSX opens
// that adopt the import's prepared state, and the locked open with progress and
// Cancel (kit Spinner and Scrim). Raise only the four exceeded ceilings to
// exactly the measured values:
// - largest JS raw: 1,537,530 -> 1,537,844 B (+314);
// - largest JS gzip: 412,886 -> 412,895 B (+9);
// - total raw JS: 3,852,672 -> 3,868,074 B (+15,402);
// - before-grid gzip: 838,518 -> 839,915 B (+1,397).
// Owner decision, 2026-11-02: ship whole-column/row references (4c2ea5a5 plus
// slices C0, C, D, E: Excel blank semantics, lookup fast paths, whole rows and
// whole-axis cut/paste, whole-column conditional formats and validation). Raise
// only the four exceeded ceilings to exactly the measured values:
// - largest JS raw: 1,537,844 -> 1,547,138 B (+9,294);
// - largest JS gzip: 412,895 -> 415,824 B (+2,929);
// - total raw JS: 3,868,074 -> 3,880,566 B (+12,492);
// - before-grid gzip: 839,915 -> 843,604 B (+3,689).
// Owner decision, 2026-11-02: ship lazy whole-column operators and conditional
// SUMPRODUCT (10b5224d). Raise only the four exceeded ceilings to exactly the
// measured values:
// - largest JS raw: 1,547,138 -> 1,547,220 B (+82);
// - largest JS gzip: 415,824 -> 415,831 B (+7);
// - total raw JS: 3,880,566 -> 3,883,015 B (+2,449);
// - before-grid gzip: 843,604 -> 844,420 B (+816).
// Owner decision, 2026-11-02: ship line-keyed pie/doughnut category styles
// (capped approval, all within the caps). Raise only the four exceeded ceilings
// to exactly the measured values:
// - largest JS raw: 1,547,220 -> 1,553,729 B (+6,509);
// - largest JS gzip: 415,831 -> 417,729 B (+1,898);
// - total raw JS: 3,883,015 -> 3,891,202 B (+8,187);
// - before-grid gzip: 844,420 -> 846,386 B (+1,966).
// Owner decision, 2026-11-02: load rarely used dialogs and print preview lazily (kit lazy surfaces, one chunk after
// the grid is usable) and keep the eager app UI in one `workspace-ui` chunk. Total raw JS is capped at +8,000 B; set
// both changed ceilings to exactly the measured values:
// - before-grid gzip: 846,386 -> 830,618 B (-15,768), lowered;
// - total raw JS: 3,891,202 -> 3,897,522 B (+6,320), raised within the cap.
// Total JS gzip (1,045,338 B), the largest JS asset and the largest CSS stayed under their ceilings and are unchanged.
// Owner decision, 2026-11-03: also load the inspector panels (conditional formatting, chart editor, PivotTable fields,
// table design, slicer) from the lazy surface chunk. Total raw JS is capped at +10,000 B over 3,891,202 B
// (ceiling at most 3,901,202 B); set both changed ceilings to exactly the measured values:
// - before-grid gzip: 830,618 -> 790,328 B (-40,290), lowered;
// - total raw JS: 3,897,522 -> 3,900,152 B (+2,630; +8,950 over 3,891,202), within the cap.
// Total JS gzip (1,045,904 B), the largest JS asset and the largest CSS stayed under their ceilings and are unchanged.
// Owner decision, 2026-11-03: ship the conditional-formatting command-time capture and the lazy-surface loading
// polish (Cancel, delayed backdrop, full-screen print loading, focus after Retry). Raise the four exceeded ceilings
// to exactly the measured values (total raw becomes +12,508 over 3,891,202, beyond the earlier +10,000 cap):
// - largest JS raw: 1,553,729 -> 1,553,893 B (+164);
// - largest JS gzip: 417,729 -> 417,773 B (+44);
// - total raw JS: 3,900,152 -> 3,903,710 B (+3,558);
// - before-grid gzip: 790,328 -> 791,190 B (+862; still -55,196 below 846,386).
// Owner decision, 2026-11-05: ship the locale milestone's shared formula value parser (L2b1). Raise only the two
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,903,710 -> 3,908,897 B (+5,187);
// - before-grid gzip: 791,190 -> 792,280 B (+1,090).
// Owner decision, 2026-11-05: ship the locale milestone's formula date/time grammar (L2b2). Raise only the two
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,908,897 -> 3,911,566 B (+2,669, including the review's date-time split fix);
// - before-grid gzip: 792,280 -> 793,149 B (+869).
// Owner decision, 2026-11-05: ship the locale milestone's FIXED/DOLLAR workbook settings and 15-digit rounding
// (L3b1). Raise only the two exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,911,566 -> 3,912,184 B (+618);
// - before-grid gzip: 793,149 -> 793,436 B (+287).
// Owner decision, 2026-11-05: ship the locale milestone's regional TEXT formats, General and fractional seconds
// (L3b2). Raise only the three exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,912,184 -> 3,915,420 B (+3,236, including the review's elapsed-unit and bare-separator fixes);
// - before-grid gzip: 793,436 -> 794,828 B (+1,392);
// - total gzip: 1,050,000 -> 1,051,316 B (+1,316).
// Owner decision, 2026-11-05: ship the locale milestone's shared number-format renderer breadth (L3b3: literals
// between digit placeholders, engineering exponents, repeated percent, fraction spacing). Raise only the three
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,915,420 -> 3,916,474 B (+1,054, including the review's engineering zero-padding fix);
// - before-grid gzip: 794,828 -> 795,128 B (+300);
// - total gzip: 1,051,316 -> 1,051,618 B (+302).
// Owner decision, 2026-11-06: ship the locale milestone's XLSX import regional settings, regional-settings hint and
// shared regional validator (L4a). Raise only the three exceeded ceilings to exactly the measured values; all other
// ceilings stay unchanged:
// - total raw JS: 3,916,474 -> 3,917,649 B (+1,175);
// - before-grid gzip: 795,128 -> 795,150 B (+22);
// - total gzip: 1,051,618 -> 1,052,014 B (+396).
// Owner decision, 2026-11-06: ship the locale milestone's app default regional settings for new and imported
// workbooks (L4b1). Raise only the three exceeded ceilings to exactly the measured values; all other ceilings stay
// unchanged:
// - total raw JS: 3,917,649 -> 3,918,745 B (+1,096, including the unsupported-browser-language guard);
// - before-grid gzip: 795,150 -> 795,615 B (+465);
// - total gzip: 1,052,014 -> 1,052,443 B (+429).
// Owner decision, 2026-11-06: ship the Settings dialog checkbox that saves the default regional settings for new
// and imported workbooks (L4b2). Raise only the three exceeded ceilings to exactly the measured values; all other
// ceilings stay unchanged:
// - total raw JS: 3,918,745 -> 3,919,520 B (+775);
// - before-grid gzip: 795,615 -> 795,701 B (+86);
// - total gzip: 1,052,443 -> 1,052,642 B (+199).
// Owner decision, 2026-11-06: ship gridlines hidden under overflowing text on the canvas (Milestone B, B0). Raise
// only the three exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,919,520 -> 3,920,967 B (+1,447);
// - before-grid gzip: 795,701 -> 796,187 B (+486);
// - total gzip: 1,052,642 -> 1,053,131 B (+489).
// Owner decision, 2026-11-06: ship centre across selection in the model, XLSX and session (Milestone B, B1a). Raise
// only the three exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,920,967 -> 3,921,681 B (+714);
// - before-grid gzip: 796,187 -> 796,349 B (+162);
// - total gzip: 1,053,131 -> 1,053,427 B (+296).
// Owner decision, 2026-11-06: ship centre-across-selection runs on the canvas (Milestone B, B1b). Raise only the
// three exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 3,921,681 -> 3,925,160 B (+3,479);
// - before-grid gzip: 796,349 -> 797,460 B (+1,111);
// - total gzip: 1,053,427 -> 1,054,535 B (+1,108).
// Owner decision, 2026-11-06: ship printed gridlines hidden under overflowing text, with the print text measurement
// port (Milestone B, B1c1). Raise only the three exceeded ceilings to exactly the measured values; all other ceilings
// stay unchanged:
// - total raw JS: 3,925,160 -> 3,927,385 B (+2,225);
// - before-grid gzip: 797,460 -> 798,242 B (+782);
// - total gzip: 1,054,535 -> 1,055,394 B (+859).
// Owner decision, 2026-11-06: ship sheet-level print overflow with bounded print context and the Excel right-aligned
// blocked-text rule (Milestone B, B1c2a). Raise only the three exceeded ceilings to exactly the measured values; all
// other ceilings stay unchanged:
// - total raw JS: 3,927,385 -> 3,930,940 B (+3,555);
// - before-grid gzip: 798,242 -> 799,279 B (+1,037);
// - total gzip: 1,055,394 -> 1,056,497 B (+1,103).
// Owner decision, 2026-11-06: ship printed centre-across-selection runs (Milestone B, B1c2b). Raise only the four
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,553,893 -> 1,554,123 B (+230);
// - total raw JS: 3,930,940 -> 3,933,242 B (+2,302);
// - before-grid gzip: 799,279 -> 800,172 B (+893);
// - total gzip: 1,056,497 -> 1,057,397 B (+900).
// Owner decision, 2026-11-06: ship row and column formats, model/runtime/native/structural half (RC-S1a). Raise
// only the five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,554,123 -> 1,556,709 B (+2,586);
// - largest JS gzip: 417,773 -> 418,516 B (+743);
// - total raw JS: 3,933,242 -> 3,935,828 B (+2,586);
// - before-grid gzip: 800,172 -> 800,920 B (+748);
// - total gzip: 1,057,397 -> 1,058,146 B (+749).
// Owner decision, 2026-11-07: ship XLSX import/export of row and column styles (RC-S1b). Raise only the five
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,556,709 -> 1,556,736 B (+27);
// - largest JS gzip: 418,516 -> 418,530 B (+14);
// - total raw JS: 3,935,828 -> 3,942,118 B (+6,290);
// - before-grid gzip: 800,920 -> 800,925 B (+5);
// - total gzip: 1,058,146 -> 1,060,095 B (+1,949).
// Owner decision, 2026-11-07: ship explicit-default formats and authored-format reads/writes (RC-S2a). Raise only the
// five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,556,736 -> 1,557,650 B (+914);
// - largest JS gzip: 418,530 -> 418,739 B (+209);
// - total raw JS: 3,942,118 -> 3,942,758 B (+640);
// - before-grid gzip: 800,925 -> 801,131 B (+206);
// - total gzip: 1,060,095 -> 1,060,230 B (+135).
// Owner decision, 2026-11-07: ship R1-based input, Excel text-format input, protection and measurement (RC-S2b).
// Raise only the five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,557,650 -> 1,560,012 B (+2,362);
// - largest JS gzip: 418,739 -> 419,424 B (+685);
// - total raw JS: 3,942,758 -> 3,945,131 B (+2,373);
// - before-grid gzip: 801,131 -> 801,825 B (+694);
// - total gzip: 1,060,230 -> 1,060,921 B (+691).
// Owner decision, 2026-11-07: ship transfers carrying row/column formats (RC-S2c). Raise only the five exceeded
// ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,560,012 -> 1,567,818 B (+7,806);
// - largest JS gzip: 419,424 -> 421,874 B (+2,450);
// - total raw JS: 3,945,131 -> 3,952,937 B (+7,806);
// - before-grid gzip: 801,825 -> 804,274 B (+2,449);
// - total gzip: 1,060,921 -> 1,063,377 B (+2,456).
// Owner decision, 2026-11-07: ship Excel-matching transfers on protected sheets (PROT-COPY). Raise only the five
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,567,818 -> 1,569,976 B (+2,158);
// - largest JS gzip: 421,874 -> 422,340 B (+466);
// - total raw JS: 3,952,937 -> 3,955,095 B (+2,158);
// - before-grid gzip: 804,274 -> 804,749 B (+475);
// - total gzip: 1,063,377 -> 1,063,849 B (+472).
// Owner decision, 2026-11-07: ship printed row/column fill runs (RC-S3b). Raise only the five exceeded
// ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,569,976 -> 1,572,446 B (+2,470);
// - largest JS gzip: 422,340 -> 423,182 B (+842);
// - total raw JS: 3,955,095 -> 3,958,162 B (+3,067);
// - before-grid gzip: 804,749 -> 805,694 B (+945);
// - total gzip: 1,063,849 -> 1,064,824 B (+975).
// Owner decision, 2026-11-07: ship whole-row/column Clear Formats and explicit-default rows (RC-S4a). Raise only
// the five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,572,446 -> 1,575,900 B (+3,454);
// - largest JS gzip: 423,182 -> 424,020 B (+838);
// - total raw JS: 3,958,162 -> 3,961,588 B (+3,426);
// - before-grid gzip: 805,694 -> 806,587 B (+893);
// - total gzip: 1,064,824 -> 1,065,747 B (+923).
// Owner decision, 2026-11-07: ship whole-row/column/sheet Format with Excel's saved scheme (RC-S4b). Raise only
// the five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,575,900 -> 1,580,351 B (+4,451);
// - largest JS gzip: 424,020 -> 425,413 B (+1,393);
// - total raw JS: 3,961,588 -> 3,966,039 B (+4,451);
// - before-grid gzip: 806,587 -> 807,985 B (+1,398);
// - total gzip: 1,065,747 -> 1,067,148 B (+1,401).
// Owner decision, 2026-11-07: whole-column Clear writes explicit defaults beyond the grid (RC-S4d). Raise only the
// five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,580,351 -> 1,581,059 B (+708);
// - largest JS gzip: 425,413 -> 425,686 B (+273);
// - total raw JS: 3,966,039 -> 3,966,747 B (+708);
// - before-grid gzip: 807,985 -> 808,254 B (+269);
// - total gzip: 1,067,148 -> 1,067,413 B (+265).
// Owner decision, 2026-11-07: inserted rows/columns copy every cell format from p-1 (RC-S5a). Raise only the five
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,581,059 -> 1,581,757 B (+698);
// - largest JS gzip: 425,686 -> 425,912 B (+226);
// - total raw JS: 3,966,747 -> 3,967,445 B (+698);
// - before-grid gzip: 808,254 -> 808,487 B (+233);
// - total gzip: 1,067,413 -> 1,067,651 B (+238).
// Owner decision, 2026-11-08: whole-row/column/sheet copy and paste carry axis runs (RC-S4c1). Raise only the five
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,581,757 -> 1,588,062 B (+6,305);
// - largest JS gzip: 425,912 -> 427,813 B (+1,901);
// - total raw JS: 3,967,445 -> 3,973,726 B (+6,281);
// - before-grid gzip: 808,487 -> 810,358 B (+1,871);
// - total gzip: 1,067,651 -> 1,069,542 B (+1,891).
// Owner decision, 2026-11-08: whole-row/column/sheet intent comes from the gesture, not the grid span (RC-S4g1).
// Raise only the five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,588,062 -> 1,588,189 B (+127);
// - largest JS gzip: 427,813 -> 428,154 B (+341);
// - total raw JS: 3,973,726 -> 3,973,853 B (+127);
// - before-grid gzip: 810,358 -> 810,697 B (+339);
// - total gzip: 1,069,542 -> 1,069,879 B (+337).
// Owner decision, 2026-11-08: keyboard gestures for whole-row/column/sheet intent (Ctrl/Cmd+A, Ctrl+Space,
// Shift+Space, whole Shift+Arrow) (RC-S4g2). Raise only the five exceeded ceilings to exactly the measured values;
// all other ceilings stay unchanged:
// - largest raw JS: 1,588,189 -> 1,591,272 B (+3,083);
// - largest JS gzip: 428,154 -> 428,831 B (+677);
// - total raw JS: 3,973,853 -> 3,976,936 B (+3,083);
// - before-grid gzip: 810,697 -> 811,375 B (+678);
// - total gzip: 1,069,879 -> 1,070,568 B (+689).
// Owner decision, 2026-11-09: whole-row/column/sheet cut moves axis runs (RC-S4c2). Raise only the five
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,591,272 -> 1,593,637 B (+2,365);
// - largest JS gzip: 428,831 -> 429,628 B (+797);
// - total raw JS: 3,976,936 -> 3,979,301 B (+2,365);
// - before-grid gzip: 811,375 -> 812,164 B (+789);
// - total gzip: 1,070,568 -> 1,071,345 B (+777).
// Owner decision, 2026-11-09: formula-mode whole references from whole selections (RC-S4r1). Raise only the five
// exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,593,637 -> 1,594,226 B (+589);
// - largest JS gzip: 429,628 -> 429,723 B (+95);
// - total raw JS: 3,979,301 -> 3,979,890 B (+589);
// - before-grid gzip: 812,164 -> 812,268 B (+104);
// - total gzip: 1,071,345 -> 1,071,452 B (+107).
// Owner decision, 2026-11-09: whole-axis names, Go To and wholeAxisUnsupported rejection in range fields (RC-S4r2).
// Raise only the five exceeded ceilings to exactly the measured values; all other ceilings stay unchanged:
// - largest raw JS: 1,594,226 -> 1,596,705 B (+2,479);
// - largest JS gzip: 429,723 -> 430,671 B (+948);
// - total raw JS: 3,979,890 -> 3,983,756 B (+3,866);
// - before-grid gzip: 812,268 -> 813,279 B (+1,011);
// - total gzip: 1,071,452 -> 1,072,719 B (+1,267).
// Owner decision, 2026-11-10: whole and beyond-grid CF/DV coverage in the runtime model (RC-S4r3a1).
// - largest JS: 1,596,705 -> 1,599,130 B (+2,425).
// - largest gzip: 430,671 -> 431,592 B (+921).
// - total JS: 3,983,756 -> 3,986,505 B (+2,749).
// - before-grid gzip: 813,279 -> 814,326 B (+1,047).
// - total gzip: 1,072,719 -> 1,073,777 B (+1,058).
// Owner decision, 2026-11-10: canonical rule formula bindings and rule formula runs (RC-S4r3a2a).
// - largest JS: 1,599,130 -> 1,604,588 B (+5,458).
// - largest gzip: 431,592 -> 433,059 B (+1,467).
// - total JS: 3,986,505 -> 3,992,361 B (+5,856).
// - before-grid gzip: 814,326 -> 815,789 B (+1,463).
// - total gzip: 1,073,777 -> 1,075,403 B (+1,626).
// Owner decision, 2026-11-10: move/cut over whole formula CF/DV rules and XLSX bounding-box rule anchors (RC-S4r3a2b).
// - largest JS: 1,604,588 -> 1,608,354 B (+3,766).
// - largest gzip: 433,059 -> 434,107 B (+1,048).
// - total JS: 3,992,361 -> 3,997,384 B (+5,023).
// - before-grid gzip: 815,789 -> 816,844 B (+1,055).
// - total gzip: 1,075,403 -> 1,076,888 B (+1,485).
// Owner decision, 2026-11-10: cell shifts with whole formula CF/DV rules (RC-S4r3a2c).
// - largest JS: 1,608,354 -> 1,609,273 B (+919).
// - largest gzip: 434,107 -> 434,476 B (+369).
// - total JS: 3,997,384 -> 3,998,303 B (+919).
// - before-grid gzip: 816,844 -> 817,204 B (+360).
// - total gzip: 1,076,888 -> 1,077,244 B (+356).
// Owner decision, 2026-11-10: XLSX whole CF/DV ranges and export by rule formula runs (RC-S4r3b).
// - largest gzip: 434,476 -> 434,624 B (+148).
// - total JS: 3,998,303 -> 3,999,166 B (+863).
// - before-grid gzip: 817,204 -> 817,359 B (+155).
// - total gzip: 1,077,244 -> 1,077,868 B (+624).
// Owner decision, 2026-11-10: CF/DV authoring of whole ranges (RC-S4r3c).
// - largest JS: 1,609,273 -> 1,609,812 B (+539).
// - largest gzip: 434,624 -> 434,909 B (+285).
// - total JS: 3,999,166 -> 3,999,843 B (+677).
// - before-grid gzip: 817,359 -> 817,622 B (+263).
// - total gzip: 1,077,868 -> 1,078,138 B (+270).
// Owner decision, 2026-11-10: whole-row/column DV list sources (RC-S4r3d1).
// - largest JS: 1,609,812 -> 1,610,753 B (+941).
// - largest gzip: 434,909 -> 435,281 B (+372).
// - total JS: 3,999,843 -> 4,001,608 B (+1,765).
// - before-grid gzip: 817,622 -> 817,987 B (+365).
// - total gzip: 1,078,138 -> 1,078,751 B (+613).
// Owner decision, 2026-11-10: whole header picks for DV list sources (RC-S4r3d2).
// - largest JS: 1,610,753 -> 1,610,918 B (+165).
// - largest gzip: 435,281 -> 435,335 B (+54).
// - total JS: 4,001,608 -> 4,001,861 B (+253).
// - before-grid gzip: 817,987 -> 818,058 B (+71).
// - total gzip: 1,078,751 -> 1,078,856 B (+105).
// Owner decision, 2026-11-10: whole-column hyperlinks and frozen panes on XLSX import (RC-G1).
// - total JS: 4,001,861 -> 4,002,310 B (+449).
// - total gzip: 1,078,856 -> 1,079,008 B (+152).
//
// Owner decision, 2026-11-11: whole-row/column print areas (RC-G2).
// - largest JS: 1,610,918 -> 1,612,510 B (+1,592).
// - largest JS gzip: 435,335 -> 435,790 B (+455).
// - total JS: 4,002,310 -> 4,004,471 B (+2,161).
// - before-grid-usable gzip: 818,058 -> 818,511 B (+453).
// - total gzip: 1,079,008 -> 1,079,623 B (+615).
//
// Owner decision, 2026-11-11: whole-axis copy/cut carry widths, heights and hidden state (RC-S4c3a).
// - largest JS: 1,612,510 -> 1,617,126 B (+4,616).
// - largest JS gzip: 435,790 -> 437,452 B (+1,662).
// - total JS: 4,004,471 -> 4,009,087 B (+4,616).
// - before-grid-usable gzip: 818,511 -> 820,167 B (+1,656).
// - total gzip: 1,079,623 -> 1,081,277 B (+1,654).
// Owner decision, 2026-11-11: whole-axis copy/cut carry outline groups (RC-S4c3o).
// - largest JS: 1,617,126 -> 1,622,807 B (+5,681).
// - largest JS gzip: 437,452 -> 439,087 B (+1,635).
// - total JS: 4,009,087 -> 4,014,768 B (+5,681).
// - before-grid-usable gzip: 820,167 -> 821,802 B (+1,635).
// - total gzip: 1,081,277 -> 1,082,909 B (+1,632).
// Owner decision, 2026-11-11: filtered-sheet copy takes visible cells only (RC-FC1).
// - largest JS: 1,622,807 -> 1,627,998 B (+5,191).
// - largest JS gzip: 439,087 -> 440,581 B (+1,494).
// - total JS: 4,014,768 -> 4,019,959 B (+5,191).
// - before-grid-usable gzip: 821,802 -> 823,298 B (+1,496).
// - total gzip: 1,082,909 -> 1,084,407 B (+1,498).
// Owner decision, 2026-11-12: format-aware editor text for pasted values (PSV-b).
// - before-grid-usable gzip: 823,298 -> 823,322 B (+24).
// Owner decision, 2026-11-12: filtered-sheet copies carry data validation and conditional formats (RC-FC2).
// - largest JS: 1,627,998 -> 1,630,354 B (+2,356).
// - largest JS gzip: 440,581 -> 441,427 B (+846).
// - total JS: 4,019,959 -> 4,022,398 B (+2,439).
// - before-grid-usable gzip: 823,322 -> 824,180 B (+858).
// - total gzip: 1,084,407 -> 1,085,248 B (+841).
// Owner decision, 2026-11-12: portable clipboard documents carry whole-axis outline groups (RC-S4c3o-2).
// - largest JS: 1,630,354 -> 1,631,704 B (+1,350).
// - largest JS gzip: 441,427 -> 441,785 B (+358).
// - total JS: 4,022,398 -> 4,023,748 B (+1,350).
// - before-grid-usable gzip: 824,180 -> 824,532 B (+352).
// - total gzip: 1,085,248 -> 1,085,594 B (+346).
// Owner decision, 2026-11-13: Paste Special from whole-row/column/sheet captures transfers axis metadata and
// clears the remaining lanes (RC-S4c3b).
// - largest JS: 1,631,704 -> 1,638,148 B (+6,444).
// - largest gzip: 441,785 -> 443,315 B (+1,530).
// - total JS: 4,023,748 -> 4,030,192 B (+6,444).
// - before-grid gzip: 824,532 -> 826,071 B (+1,539).
// - total gzip: 1,085,594 -> 1,087,138 B (+1,544).
// Owner decision, 2026-11-13: automatic row height and row auto-fit wrap a centre-across owner at its run width
// (B1d); residual merge/dense sizing costs documented in docs/performance.md.
// - largest JS: 1,638,148 -> 1,639,719 B (+1,571).
// - largest gzip: 443,315 -> 443,704 B (+389).
// - total JS: 4,030,192 -> 4,032,989 B (+2,797).
// - before-grid gzip: 826,071 -> 826,911 B (+840).
// - total gzip: 1,087,138 -> 1,087,962 B (+824).
// Owner decision, 2026-11-13: typed numbers edit by their current number format; exact percent parsing (PSV-c).
// - largest JS: 1,639,719 -> 1,639,966 B (+247).
// - largest gzip: 443,704 -> 443,762 B (+58).
// - total JS: 4,032,989 -> 4,033,269 B (+280).
// - before-grid gzip: 826,911 -> 826,985 B (+74).
// - total gzip: 1,087,962 -> 1,088,034 B (+72).
// Owner decision, 2026-11-13: regional built-in short date (14) and date-time (22) formats (TD-a).
// - largest JS: 1,639,966 -> 1,640,371 B (+405).
// - largest gzip: 443,762 -> 443,880 B (+118).
// - total JS: 4,033,269 -> 4,033,779 B (+510).
// - before-grid gzip: 826,985 -> 827,100 B (+115).
// - total gzip: 1,088,034 -> 1,088,193 B (+159).
// Owner decision, 2026-11-14: typed dates and times get Excel's automatic number format; sticky formats (TD-b1).
// - largest JS: 1,640,371 -> 1,640,900 B (+529).
// - largest gzip: 443,880 -> 444,117 B (+237).
// - total JS: 4,033,779 -> 4,034,376 B (+597).
// - before-grid gzip: 827,100 -> 827,410 B (+310).
// - total gzip: 1,088,193 -> 1,088,446 B (+253).
// Owner decision, 2026-11-14: the temporal kind comes from the display format, not CellSource temporal (TD-b2).
// - largest gzip: 444,117 -> 444,126 B (+9).
// - before-grid gzip: 827,410 -> 827,425 B (+15).
// Owner decision, 2026-11-14: centre-across run reads use lean layout facts and a per-snapshot merge index (B1d-perf).
// - largest JS: 1,640,900 -> 1,642,619 B (+1,719).
// - largest gzip: 444,126 -> 444,578 B (+452).
// - total JS: 4,034,376 -> 4,036,001 B (+1,625).
// - before-grid gzip: 827,425 -> 827,936 B (+511).
// - total gzip: 1,088,446 -> 1,088,887 B (+441).
// Owner decision, 2026-11-14: pivot output cells edit and find by their effective pivot format; Replace skips pivot output (PVF).
// - largest JS: 1,642,619 -> 1,642,671 B (+52).
// - largest gzip: 444,578 -> 444,617 B (+39).
// - total JS: 4,036,001 -> 4,036,053 B (+52).
// - before-grid gzip: 827,936 -> 827,965 B (+29).
// - total gzip: 1,088,887 -> 1,088,911 B (+24).
// Owner decision, 2026-11-14: typed durations, fractional seconds and overflow times follow Excel's entry grammar (DUR-b).
// - largest JS: 1,642,671 -> 1,642,994 B (+323).
// - largest gzip: 444,617 -> 444,627 B (+10).
// - total JS: 4,036,053 -> 4,037,862 B (+1,809).
// - before-grid gzip: 827,965 -> 828,467 B (+502).
// - total gzip: 1,088,911 -> 1,089,404 B (+493).
// Owner decision, 2026-11-14: elapsed-time formats edit as times while pivots keep them as numbers (DUR-a).
// - largest JS: 1,642,994 -> 1,643,061 B (+67).
// - largest gzip: 444,627 -> 444,648 B (+21).
// - total JS: 4,037,862 -> 4,037,929 B (+67).
// - before-grid gzip: 828,467 -> 828,477 B (+10).
// - total gzip: 1,089,404 -> 1,089,416 B (+12).
// Owner decision, 2026-11-15: serials 0–60 follow Excel's 1900 calendar (EPOCH-a).
// - largest JS: 1,643,061 -> 1,643,808 B (+747).
// - largest gzip: 444,648 -> 445,126 B (+478).
// - total JS: 4,037,929 -> 4,040,877 B (+2,948).
// - before-grid gzip: 828,477 -> 829,388 B (+911).
// - total gzip: 1,089,416 -> 1,090,777 B (+1,361).
// Owner decision, 2026-11-15: date arithmetic and financial functions use Excel's 1900 calendar (EPOCH-b).
// - largest JS: 1,643,808 -> 1,643,864 B (+56).
// - largest gzip: 445,126 -> 445,202 B (+76).
// Owner decision, 2026-11-15: ACCRINT follows Excel's accrual algorithm (ACCRINT-XL).
// - before-grid gzip: 829,388 -> 829,429 B (+41).
// - total gzip: 1,090,777 -> 1,090,877 B (+100).
// Owner decision, 2026-11-16: odd-coupon functions follow Excel (ODD-XL).
// - before-grid gzip: 829,429 -> 829,492 B (+63).
// - total gzip: 1,090,877 -> 1,090,937 B (+60).
// Owner decision, 2026-11-16: single Replace skips pivot output; pivot text edits plain (PIVR).
// - largest JS: 1,643,864 -> 1,644,631 B (+767).
// - largest JS gzip: 445,202 -> 445,482 B (+280).
// - total JS: 4,040,877 -> 4,040,989 B (+112).
// - before-grid gzip: 829,492 -> 829,781 B (+289).
// - total gzip: 1,090,937 -> 1,091,236 B (+299).
// Owner decision, 2026-11-16: single Replace skips locked cells on protected sheets (LOCKR).
// - largest JS: 1,644,631 -> 1,645,658 B (+1,027).
// - largest JS gzip: 445,482 -> 445,762 B (+280).
// - total JS: 4,040,989 -> 4,042,253 B (+1,264).
// - before-grid gzip: 829,781 -> 830,118 B (+337).
// - total gzip: 1,091,236 -> 1,091,573 B (+337).
// Owner decision, 2026-11-17: data-validation list sources `$`-aware in the validation editor (DVL-S1b).
// - total gzip: 1,091,573 -> 1,091,631 B (+58).
// Owner decision, 2026-11-17: XLSX keeps relative data-validation list sources; sheet qualifiers quoted only when needed (DVL-S2).
// - total gzip: 1,091,631 -> 1,091,739 B (+108).
// Owner decision, 2026-12-13: filter.reapply and Excel's incremental new-column criterion rule (SNAPFILTER-S1b-b).
// - largest JS: 1,645,658 -> 1,647,405 B (+1,747).
// - total JS: 4,042,253 -> 4,044,208 B (+1,955).
// - total gzip: 1,091,739 -> 1,091,910 B (+171).
// Owner decision, 2026-12-13: SUBTOTAL 1-11 skips every hidden row on a sheet in filter mode (SUBTOTAL-FM).
// - largest JS: 1,647,405 -> 1,648,243 B (+838).
// - largest JS gzip: 445,762 -> 446,029 B (+267).
// - total JS: 4,044,208 -> 4,045,313 B (+1,105).
// - before-grid gzip: 830,118 -> 830,233 B (+115).
// - total gzip: 1,091,910 -> 1,092,348 B (+438).
// Owner decision, 2026-12-14: XLSX filter columns msheet cannot represent or verify are dropped with a diagnostic (SNAPFILTER-S2).
// - largest JS: 1,648,243 -> 1,648,279 B (+36).
// - largest JS gzip: 446,029 -> 446,048 B (+19).
// - total JS: 4,045,313 -> 4,049,877 B (+4,564).
// - before-grid gzip: 830,233 -> 830,261 B (+28).
// - total gzip: 1,092,348 -> 1,094,164 B (+1,816).
// Owner decision, 2026-12-14: date-group filter model, matching and menu (DATEGROUP-a).
// - largest JS: 1,648,279 -> 1,650,194 B (+1,915).
// - largest JS gzip: 446,048 -> 446,821 B (+773).
// - total JS: 4,049,877 -> 4,051,973 B (+2,096).
// - before-grid gzip: 830,261 -> 831,031 B (+770).
// - total gzip: 1,094,164 -> 1,094,989 B (+825).
// Owner decision, 2026-12-14: Excel date-group filters in XLSX import/export (DATEGROUP-b).
// - largest JS: 1,650,194 -> 1,650,265 B (+71).
// - largest JS gzip: 446,821 -> 446,825 B (+4).
// - total JS: 4,051,973 -> 4,054,407 B (+2,434).
// - total gzip: 1,094,989 -> 1,095,847 B (+858).
// Owner decision, 2026-12-14: date cells match only date groups; exact menu groups (DATEGROUP-c).
// - largest JS: 1,650,265 -> 1,651,505 B (+1,240).
// - largest JS gzip: 446,825 -> 447,287 B (+462).
// - total JS: 4,054,407 -> 4,055,659 B (+1,252).
// - before-grid gzip: 831,031 -> 831,490 B (+459).
// - total gzip: 1,095,847 -> 1,096,352 B (+505).
// Owner decision, 2026-12-14: Reapply filter in the Data menu, context menu and command finder (SNAPFILTER-S3).
// - largest JS: 1,651,505 -> 1,653,352 B (+1,847).
// - largest JS gzip: 447,287 -> 447,894 B (+607).
// - total JS: 4,055,659 -> 4,058,342 B (+2,683).
// - before-grid gzip: 831,490 -> 832,349 B (+859).
// - total gzip: 1,096,352 -> 1,097,209 B (+857).
// Owner decision, 2026-12-14: cell context menu grouped into submenus (CTXMENU).
// - largest JS: 1,653,352 -> 1,653,754 B (+402).
// - largest JS gzip: 447,894 -> 448,001 B (+107).
// - total JS: 4,058,342 -> 4,060,490 B (+2,148).
// - before-grid gzip: 832,349 -> 832,898 B (+549).
// - total gzip: 1,097,209 -> 1,097,755 B (+546).
// Owner decision, 2026-12-15: submenu hover-intent delay and Fill disabled reasons (HOVERFILL).
// - largest JS: 1,653,754 -> 1,653,946 B (+192).
// - largest JS gzip: 448,001 -> 448,071 B (+70).
// - total JS: 4,060,490 -> 4,063,417 B (+2,927).
// - before-grid gzip: 832,898 -> 833,730 B (+832).
// - total gzip: 1,097,755 -> 1,098,583 B (+828).
// Owner decision, 2026-12-15: Edit > Fill > Series disabled reason (FILLSERIES-REASON).
// - largest JS: 1,653,946 -> 1,654,114 B (+168).
// - largest JS gzip: 448,071 -> 448,145 B (+74).
// - total JS: 4,063,417 -> 4,063,646 B (+229).
// - before-grid gzip: 833,730 -> 833,830 B (+100).
// - total gzip: 1,098,583 -> 1,098,686 B (+103).
// Owner decision, 2026-12-15: ship the open/save UX milestone (OPENSAVE: Save shortcut, File menu and Save as,
// reopen chooser, drag-and-drop open, Workbooks table, second-tab warning, Open recent). Capped approval of at most
// +45 kB total raw JS, +11 kB before-grid gzip and +15 kB total gzip. Raise only the three exceeded ceilings to
// exactly the measured values; all other ceilings stay unchanged:
// - total raw JS: 4,063,646 -> 4,106,246 B (+42,600);
// - before-grid gzip: 833,830 -> 844,238 B (+10,408);
// - total gzip: 1,098,686 -> 1,112,217 B (+13,531).
// Owner decision, 2026-12-15: ship open/save part 2 (OPENSAVE-E/F: Save to a linked .msheet disk file, version
// history). Raise only the three exceeded ceilings to exactly the measured values the owner approved; all other
// ceilings stay unchanged:
// - total raw JS: 4,106,246 -> 4,142,723 B (+36,477);
// - before-grid gzip: 844,238 -> 852,786 B (+8,548);
// - total gzip: 1,112,217 -> 1,122,379 B (+10,162).
// Owner decision, 2026-12-15: ship Excel `*x` repeat fill in number formats (ACCTFILL: accounting formats, leaders,
// grid + print). Raise the five exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,654,114 -> 1,656,118 B (+2,004);
// - largest JS gzip: 448,145 -> 448,863 B (+718);
// - total raw JS: 4,142,723 -> 4,148,666 B (+5,943);
// - before-grid gzip: 852,786 -> 854,593 B (+1,807);
// - total gzip: 1,122,379 -> 1,124,259 B (+1,880).
// Owner decision, 2026-12-16: ship token-preserving Increase/Decrease Decimal (ACCTSTEP: accounting formats keep
// `*x`, `_x`, escapes; zero dash `?` count tracks decimals). Raise the five exceeded ceilings to exactly the
// measured values the owner approved:
// - largest raw JS: 1,656,118 -> 1,656,959 B (+841);
// - largest JS gzip: 448,863 -> 449,077 B (+214);
// - total raw JS: 4,148,666 -> 4,149,507 B (+841);
// - before-grid gzip: 854,593 -> 854,807 B (+214);
// - total gzip: 1,124,259 -> 1,124,475 B (+216).
// Owner decision, 2026-12-16: ship Excel near-zero cancellation at a formula's outermost + / - (NZ-1). Raise the five
// exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,656,959 -> 1,657,124 B (+165);
// - largest JS gzip: 449,077 -> 449,543 B (+466);
// - total raw JS: 4,149,507 -> 4,150,310 B (+803);
// - before-grid gzip: 854,807 -> 855,600 B (+793);
// - total gzip: 1,124,475 -> 1,125,246 B (+771).
// Owner decision, 2026-12-16: ship SUM / SUBTOTAL / AGGREGATE last-step near-zero cancellation (NZ-2). Raise the one
// exceeded ceiling to exactly the measured value the owner approved:
// - total raw JS: 4,150,310 -> 4,150,537 B (+227).
// Owner decision, 2026-12-16: ship per-sheet zoom stored in the document with XLSX import/export (SHEETZOOM S1a).
// Raise the two exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,657,124 -> 1,657,412 B (+288);
// - total raw JS: 4,150,537 -> 4,151,893 B (+1,356).
// Owner decision, 2026-12-17: ship sheet.setZoom as a history-transparent commit with the shared session panel
// command queue (SHEETZOOM S1b). Raise the five exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,657,412 -> 1,660,891 B (+3,479);
// - largest JS gzip: 449,543 -> 450,213 B (+670);
// - total raw JS: 4,151,893 -> 4,154,891 B (+2,998);
// - before-grid gzip: 855,600 -> 856,315 B (+715);
// - total gzip: 1,125,246 -> 1,126,118 B (+872).
// Owner decision, 2026-12-17: ship the per-sheet zoom UI (SHEETZOOM S2): the grid follows the sheet's stored zoom,
// 10-400% slider, scroll anchoring and presentation-only cache sharing. Raise the five exceeded ceilings to exactly
// the measured values the owner approved:
// - largest raw JS: 1,660,891 -> 1,662,391 B (+1,500);
// - largest JS gzip: 450,213 -> 450,640 B (+427);
// - total raw JS: 4,154,891 -> 4,157,406 B (+2,515);
// - before-grid gzip: 856,315 -> 857,080 B (+765);
// - total gzip: 1,126,118 -> 1,126,882 B (+764).
// Owner decision, 2026-12-17: ship rich cell text storage (RICHTEXT RT-1a): text runs inside literal content,
// native save and clipboard carry. Raise the five exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,662,391 -> 1,664,251 B (+1,860);
// - largest JS gzip: 450,640 -> 451,173 B (+533);
// - total raw JS: 4,157,406 -> 4,159,266 B (+1,860);
// - before-grid gzip: 857,080 -> 857,610 B (+530);
// - total gzip: 1,126,882 -> 1,127,404 B (+522).
// Owner decision, 2026-12-18: ship rich cell text command semantics (RICHTEXT RT-1b): whole-cell formatting
// overrides run attributes, rewrites promote the first run's font, Paste Formats freezes fonted runs and Fill Series
// keeps runs. Raise the five exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,664,251 -> 1,668,383 B (+4,132);
// - largest JS gzip: 451,173 -> 452,612 B (+1,439);
// - total raw JS: 4,159,266 -> 4,163,398 B (+4,132);
// - before-grid gzip: 857,610 -> 859,047 B (+1,437);
// - total gzip: 1,127,404 -> 1,128,844 B (+1,440).
// Owner decision, 2026-12-18: ship rich cell text XLSX import and export (RICHTEXT RT-2): shared and inline string
// runs are read and completed against Excel's run-position rules, written with complete rPr after the first formatted
// run, and deduped by text plus runs. Raise the four exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,668,383 -> 1,668,392 B (+9);
// - largest JS gzip: 452,612 -> 452,617 B (+5);
// - total raw JS: 4,163,398 -> 4,169,539 B (+6,141);
// - total gzip: 1,128,844 -> 1,130,982 B (+2,138).
// Owner decision, 2026-12-18: ship rich cell text drawing in the grid (RICHTEXT RT-3a): per-run fonts, colours,
// decorations and superscript/subscript, laid out across runs for overflow, alignment and wrapping. Raise the five
// exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,668,392 -> 1,669,355 B (+963);
// - largest JS gzip: 452,617 -> 453,001 B (+384);
// - total raw JS: 4,169,539 -> 4,173,979 B (+4,440);
// - before-grid gzip: 859,047 -> 860,562 B (+1,515);
// - total gzip: 1,130,982 -> 1,132,501 B (+1,519).
// Owner decision, 2026-12-18: ship automatic row height and header auto-fit for rich cell text (RICHTEXT RT-3b1):
// the non-blank scan finds rich literals, one shared rich line-height rule, DOM measurement spans per run. Raise the
// five exceeded ceilings to exactly the measured values the owner approved:
// - largest raw JS: 1,669,355 -> 1,669,683 B (+328);
// - largest JS gzip: 453,001 -> 453,099 B (+98);
// - total raw JS: 4,173,979 -> 4,175,526 B (+1,547);
// - before-grid gzip: 860,562 -> 861,106 B (+544);
// - total gzip: 1,132,501 -> 1,133,050 B (+549).
// Owner decision, 2026-12-18: ship rich cell text in print and print preview (RICHTEXT RT-3b2): the print read model
// carries resolved runs and the display colour, the print view model builds per-run segments through the shared grid
// merge helper, and the preview renders one styled span per run. Raise the five exceeded ceilings to exactly the
// measured values the owner approved:
// - largest raw JS: 1,669,683 -> 1,669,779 B (+96);
// - largest JS gzip: 453,099 -> 453,122 B (+23);
// - total raw JS: 4,175,526 -> 4,176,587 B (+1,061);
// - before-grid gzip: 861,106 -> 861,366 B (+260);
// - total gzip: 1,133,050 -> 1,133,379 B (+329).
// Owner decision, 2026-12-18: ship print line height that follows the grid line rule (PLH): print text uses the grid
// line height for plain, rich, repeat-fill and merged text, scale-aware text padding, and script runs shifted without
// growing the line box. Raise the three exceeded ceilings to exactly the measured values the owner approved:
// - total raw JS: 4,176,587 -> 4,177,111 B (+524);
// - before-grid gzip: 861,366 -> 861,400 B (+34);
// - total gzip: 1,133,379 -> 1,133,469 B (+90).
// Owner decision, 2026-12-20: ship print wrap width that follows the grid (PWW): print text uses the grid's
// shared indent rule, reserves the grid's icon-set slot, breaks long unbroken words inside the cell, and keeps
// overflow gridlines and icon clipping in step. Raise the three exceeded ceilings to exactly the measured values the
// owner approved:
// - total raw JS: 4,177,111 -> 4,177,503 B (+392);
// - before-grid gzip: 861,400 -> 861,508 B (+108);
// - total gzip: 1,133,469 -> 1,133,589 B (+120).
// Owner decision, 2026-12-20: ship right-aligned indent that follows Excel (RAI): one shared indent-side rule for grid,
// print, automatic row height and column auto-fit (authored right indents from the right edge; General numbers and
// centre stay unindented), plus print fixes for right-indented and numeric merges split across pages. Raise the three
// exceeded ceilings to exactly the measured values the owner approved:
// - total raw JS: 4,177,503 -> 4,179,072 B (+1,569);
// - before-grid gzip: 861,508 -> 861,985 B (+477);
// - total gzip: 1,133,589 -> 1,134,069 B (+480).
// Owner decision, 2026-12-21/22: ship the compact top chrome (merged title + menu row, Hide menus toggle with its
// persisted preference, hidden-state save warning, plus the Codex-challenge focus/anchor fixes). Raise the three
// exceeded ceilings to exactly the measured values the owner approved:
// - total raw JS: 4,179,072 -> 4,182,015 B (+2,943);
// - before-grid gzip: 861,985 -> 862,826 B (+841);
// - total gzip: 1,134,069 -> 1,134,910 B (+841).
// Owner decision, 2026-12-22: ship compact top chrome S2 (narrow-width menu overflow: rightmost-first fold into
// a More menu, viewport-clamped scrolling menus, save state shrinking before the name). Raise the three exceeded
// ceilings to exactly the measured values the owner approved:
// - total raw JS: 4,182,015 -> 4,186,193 B (+4,178);
// - before-grid gzip: 862,826 -> 864,176 B (+1,350);
// - total gzip: 1,134,910 -> 1,136,261 B (+1,351).
// Owner decision, 2026-12-22: ship the formatting toolbar overlap fix (TBOVL: last collapse level for
// Bold/Italic, font size and number format; separators travel with their group). Raise the three exceeded
// ceilings to exactly the measured values the owner approved:
// - total raw JS: 4,186,193 -> 4,186,590 B (+397);
// - before-grid gzip: 864,176 -> 864,264 B (+88);
// - total gzip: 1,136,261 -> 1,136,348 B (+87).
const BUDGETS = Object.freeze({
  largestJavaScriptBytes: 1_669_779,
  largestJavaScriptGzipBytes: 453_122,
  totalJavaScriptBytes: 4_186_590,
  beforeGridUsableJavaScriptGzipBytes: 864_264,
  totalJavaScriptGzipBytes: 1_136_348,
  largestCssBytes: 60_083,
});

function formatBytes(bytes) {
  return `${(bytes / 1_000).toFixed(1)} kB`;
}

async function collectAssets(extension) {
  let names;
  try {
    names = await readdir(ASSET_DIRECTORY, {recursive: true});
  } catch (error) {
    if (error && typeof error === "object" && error.code === "ENOENT") {
      throw new Error(
        "Missing apps/msheet/dist/assets. Run the production build before checking bundle budgets.",
      );
    }
    throw error;
  }

  return Promise.all(names
    .filter((name) => name.endsWith(extension))
    .sort()
    .map(async (name) => {
      const filePath = path.join(ASSET_DIRECTORY, name);
      const [fileStats, contents] = await Promise.all([
        stat(filePath),
        readFile(filePath),
      ]);
      return {
        name,
        bytes: fileStats.size,
        gzipBytes: gzipSync(contents).byteLength,
      };
    }));
}

function sum(items, key) {
  return items.reduce((total, item) => total + item[key], 0);
}

function largest(items, key) {
  return items.reduce((current, item) => (
    !current || item[key] > current[key] ? item : current
  ), undefined);
}

// Vite's imports describe the static graph used for entry modulepreloads too.
// Follow static imports only, then explicitly include the workspace mount.
export function beforeGridUsableFiles(manifest) {
  const entries = Object.keys(manifest).filter(key => manifest[key].isEntry);
  if (entries.length === 0) throw new Error("The Vite manifest contains no entry chunk.");
  const visited = new Set(), files = new Set();
  function visit(key) {
    if (visited.has(key)) return;
    const chunk = manifest[key];
    if (!chunk) throw new Error(`Missing manifest chunk: ${key}`);
    visited.add(key);
    if (chunk.file.endsWith(".js")) files.add(chunk.file);
    for (const dependency of chunk.imports ?? []) visit(dependency);
  }
  for (const entry of entries) visit(entry);
  visit("src/mount-workbook-workspace.tsx");
  return [...files].sort();
}

const LAZY_SURFACE_BARREL = "apps/msheet/src/ui/workspace-lazy-surfaces.ts";
// Lazily loaded chunks the app imports again under a new URL after a failed load (src/ui/lazy-chunk.ts).
const RETRIED_LAZY_CHUNKS = [LAZY_SURFACE_BARREL, "apps/msheet/src/ui/WorkbookDataValidationPanel.tsx", "apps/msheet/src/ui/WorkbookNamedRangePanel.tsx"];
const EAGER_ROOTS = ["apps/msheet/src/main.tsx", "apps/msheet/src/mount-workbook-workspace.tsx"];

// The lazy workspace surfaces must stay out of the before-grid set. A module the surface barrel reaches through static
// imports, and that no eager module reaches, must not sit in a before-grid chunk; every module the barrel re-exports
// from must be one of them (an eager import of a surface would pull it back). The exception is a module another
// retried lazy chunk also reaches: those load with the eager UI (apps/msheet/vite.config.ts, `workspace-ui`), so a
// retried chunk depends only on loaded chunks. Uses the inventory's full module graph.
export function lazySurfaceLeaks(manifest, inventory) {
  const imports = new Map(inventory.modules.map(module => [module.id, module.imports]));
  const find = suffix => {
    const ids = [...imports.keys()].filter(id => id.endsWith(`/${suffix}`));
    if (ids.length !== 1) throw new Error(`Expected one ${suffix} module in the inventory, found ${ids.length}.`);
    return ids[0];
  };
  const reach = starts => {
    const seen = new Set(), pending = [...starts];
    while (pending.length) {
      const id = pending.pop();
      if (seen.has(id)) continue;
      seen.add(id);
      for (const dependency of imports.get(id) ?? []) pending.push(dependency);
    }
    return seen;
  };
  const eager = reach(EAGER_ROOTS.map(find)), barrel = find(LAZY_SURFACE_BARREL);
  const otherLazy = reach(RETRIED_LAZY_CHUNKS.filter(source => source !== LAZY_SURFACE_BARREL)
    .flatMap(source => [...imports.keys()].filter(id => id.endsWith(`/${source}`))));
  const exclusive = [...reach([barrel])].filter(id => !eager.has(id));
  const eagerSurfaces = (imports.get(barrel) ?? []).filter(id => eager.has(id));
  const chunkOf = new Map(inventory.chunks.flatMap(chunk => chunk.modules.map(module => [module.id, chunk.fileName])));
  const beforeGrid = new Set(beforeGridUsableFiles(manifest));
  // A retry imports a lazy chunk under a new URL; its static dependencies keep theirs, so each must be a chunk the
  // workspace already loaded (a failed lazy-only dependency would stay failed in WebKit).
  const retried = RETRIED_LAZY_CHUNKS.filter(source => source === LAZY_SURFACE_BARREL || manifest[source.replace(/^apps\/msheet\//, "")])
    .map(source => {
      const chunk = manifest[source.replace(/^apps\/msheet\//, "")];
      if (!chunk) throw new Error(`Missing manifest chunk: ${source}`);
      return chunk;
    });
  return {
    // The barrel itself renders no code: count the modules behind it.
    exclusiveModules: exclusive.filter(id => id !== barrel).length,
    eagerSurfaces,
    leaks: exclusive.filter(id => beforeGrid.has(chunkOf.get(id)) && !otherLazy.has(id)).map(id => `${id} (${chunkOf.get(id)})`),
    lazyDependencies: [...new Set(retried.flatMap(chunk => (chunk.imports ?? []).map(key => manifest[key]?.file ?? key)))].filter(file => !beforeGrid.has(file)),
  };
}

/** The budget failures for a {@link lazySurfaceLeaks} result: none when the lazy surfaces stay out of the before-grid set. */
export function lazySurfaceFailures({exclusiveModules, eagerSurfaces, leaks, lazyDependencies}) {
  return [
    ...lazyDependencies.map(file => `A retried lazy chunk depends on a chunk that is not loaded before the grid (a retry cannot refetch it): ${file}`),
    ...exclusiveModules === 0 ? ["Lazy workspace surfaces: the barrel reaches no lazy-only module."] : [],
    ...eagerSurfaces.map(id => `Lazy workspace surface imported eagerly: ${id}`),
    ...leaks.map(leak => `Lazy workspace surface module ships before the grid is usable: ${leak}`),
  ];
}

export function measureJavaScript(manifest, javascript) {
  const assets = new Map(javascript.map(asset => [`assets/${asset.name}`, asset]));
  const beforeGrid = beforeGridUsableFiles(manifest).map(file => {
    const asset = assets.get(file);
    if (!asset) throw new Error(`Missing JavaScript asset: ${file}`);
    return asset;
  });
  return {
    javascriptBytes: sum(javascript, "bytes"),
    javascriptGzipBytes: sum(javascript, "gzipBytes"),
    beforeGridUsableGzipBytes: sum(beforeGrid, "gzipBytes"),
  };
}

async function main() {
  const [javascript, css, manifest, inventory] = await Promise.all([
    collectAssets(".js"),
    collectAssets(".css"),
    readFile(path.resolve("apps/msheet/dist/.vite/manifest.json"), "utf8").then(JSON.parse),
    readFile(path.resolve("apps/msheet/dist/runtime-module-inventory.json"), "utf8").then(JSON.parse),
  ]);

  if (javascript.length === 0) {
    throw new Error("The production build contains no JavaScript assets.");
  }

  const largestJavaScript = largest(javascript, "bytes");
  const largestGzippedJavaScript = largest(javascript, "gzipBytes");
  const largestCss = largest(css, "bytes");
  const totals = measureJavaScript(manifest, javascript);

  const failures = [];
  function enforce(label, actual, budget) {
    if (actual > budget) {
      failures.push(`${label}: ${formatBytes(actual)} exceeds ${formatBytes(budget)}`);
    }
  }

  enforce(
    `Largest JavaScript asset (${largestJavaScript.name})`,
    largestJavaScript.bytes,
    BUDGETS.largestJavaScriptBytes,
  );
  enforce(
    `Largest gzipped JavaScript asset (${largestGzippedJavaScript.name})`,
    largestGzippedJavaScript.gzipBytes,
    BUDGETS.largestJavaScriptGzipBytes,
  );
  enforce(
    "Total JavaScript",
    totals.javascriptBytes,
    BUDGETS.totalJavaScriptBytes,
  );
  enforce(
    "Before-grid-usable gzipped JavaScript",
    totals.beforeGridUsableGzipBytes,
    BUDGETS.beforeGridUsableJavaScriptGzipBytes,
  );
  enforce(
    "All emitted gzipped JavaScript",
    totals.javascriptGzipBytes,
    BUDGETS.totalJavaScriptGzipBytes,
  );
  if (largestCss) {
    enforce(
      `Largest CSS asset (${largestCss.name})`,
      largestCss.bytes,
      BUDGETS.largestCssBytes,
    );
  }
  const lazySurfaces = lazySurfaceLeaks(manifest, inventory);
  failures.push(...lazySurfaceFailures(lazySurfaces));

  console.log(JSON.stringify({
    budgets: BUDGETS,
    measured: {
      largestCss: largestCss
        ? { name: largestCss.name, bytes: largestCss.bytes }
        : null,
      largestJavaScript: {
        name: largestJavaScript.name,
        bytes: largestJavaScript.bytes,
      },
      largestGzippedJavaScript: {
        name: largestGzippedJavaScript.name,
        bytes: largestGzippedJavaScript.gzipBytes,
      },
      totalJavaScriptBytes: totals.javascriptBytes,
      totalJavaScriptGzipBytes: totals.javascriptGzipBytes,
      beforeGridUsableJavaScriptGzipBytes: totals.beforeGridUsableGzipBytes,
      lazyWorkspaceSurfaceModules: lazySurfaces.exclusiveModules,
    },
  }, null, 2));

  if (failures.length > 0) {
    throw new Error(`Production bundle budget failed:\n- ${failures.join("\n- ")}`);
  }

  console.log("Production bundle budget passed.");
}

if (process.argv[1] === fileURLToPath(import.meta.url)) await main();
