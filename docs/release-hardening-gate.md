# Release Hardening Gate

Updated: 2026-08-20

Status: Active

## Purpose

This gate protects the completed everyday-spreadsheet foundation with one
repeatable release-candidate command. It is deliberately narrower than the
deferred Milestone 7 backlog: it does not claim a full accessibility matrix,
large-workbook performance program, print-layout corpus, or complete external
format parity.

Run from the repository root:

```sh
npm run test:release
```

The command fails unless all of the following pass in sequence:

1. The complete package build, package tests, app tests, boundary audit, and
   omitted-argument audit through `npm test`.
2. A Bun.WebView acceptance flow that creates, opens, edits, validates, prints,
   saves, and reopens a portable native workbook.
3. Production asset-size ceilings against the build emitted by the same run.

## Regression Assets

- `apps/msheet/tests/webview/release-lifecycle.test.ts` is the focused browser
  lifecycle. It captures `.tmp/release-lifecycle-failure.png` on failure.
- `packages/msheet-format/test-data/golden/everyday-workbook.msheet` is a
  checked-in native document covering typed values, a formula, list validation,
  and print settings. The format test proves it remains readable and can be
  serialized canonically.
- `scripts/check-build-budgets.mjs` reports the measured assets and enforces the
  production ceilings.

## Production Bundle Ceilings

These ceilings record the 2026-08-20 production baseline with small regression
headroom. They are regression alarms, not performance targets:

| Measurement | Ceiling |
| --- | ---: |
| Largest JavaScript asset | 1,650,000 bytes |
| Largest gzipped JavaScript asset | 400,000 bytes |
| Total JavaScript | 4,300,000 bytes |
| Total gzipped JavaScript | 1,070,000 bytes |
| Largest CSS asset | 75,000 bytes |

Do not raise a ceiling merely to make a change pass. A deliberate increase
should document why the user-facing value outweighs the download/parse cost;
a deliberate code-splitting improvement should tighten the corresponding
ceiling.

## Release Decision

A release candidate is ready for the current supported baseline when
`npm run test:release` passes and its known compatibility limitations remain
accurately recorded in `docs/xlsx-compatibility.md`. Broad Milestone 7 work
remains a separate product decision.
