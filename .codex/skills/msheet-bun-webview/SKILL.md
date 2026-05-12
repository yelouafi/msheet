---
name: msheet-bun-webview
description: Use when working in the msheet repo and you need local visual feedback, screenshots, UI smoke checks, canvas/layout verification, or browser interaction debugging. Prefer Bun.WebView and the bundled capture script over MCP browser tooling for inspecting the local app in a real browser.
---

# msheet Bun WebView

## Overview

Use Bun.WebView for repo-local UI inspection and quick screenshots. Keep headless engine tests and jsdom tests as the primary safety net, then use this skill as the real-browser layer when you need visual confirmation or browser-only behavior.

## Workflow

1. Validate behavior with the existing automated tests first.
   Engine changes still require coverage in `packages/engine/src/engine/__tests__/`.
   UI regressions should keep `apps/msheet/src/ui/__tests__/Spreadsheet.dom.test.tsx` and `apps/msheet/tests/webview/smoke.test.ts` healthy.
2. For ad-hoc visual feedback, run the bundled capture script instead of opening MCP browser tools:

```bash
bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts --dev
```

This starts Vite on a free port, opens the app in an ephemeral Bun.WebView, and writes a screenshot to `.tmp/msheet-webview.png`.
3. If the dev server is already running, point the script at it:

```bash
bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts --url http://127.0.0.1:5180
```

4. Drive the app with stable hooks that already exist in the repo:
   - `[data-testid="grid-interaction-layer"]`
   - `[data-testid="active-cell-label"]`
   - `textarea[aria-label="Formula bar"]`
   - `[data-testid="sheet-tab"]`
   - `[data-testid="add-sheet-button"]`
5. For repeatable browser assertions, extend `apps/msheet/tests/webview/smoke.test.ts` instead of building one-off MCP flows.

## Rules

- Prefer Bun.WebView over MCP browser tooling for local `msheet` UI feedback.
- Use MCP only if Bun.WebView is blocked or you need something outside this repo-local browser loop.
- Save screenshots and temporary artifacts under `.tmp/`.
- Keep browser checks small and deterministic.
- Reuse the smoke test utilities when you need a richer browser flow than the capture script provides.

## Capture Script

`scripts/capture.ts` supports:

- `--dev` to start a temporary Vite server on a free port
- `--url <url>` to use an existing dev server
- `--out <path>` to choose the screenshot location
- `--delay <ms>` to wait before capture
- `--click-cell <row,col>` to click grid cells before capture
- `--click <selector>` to click CSS selectors before capture
- `--eval <expression>` to evaluate JavaScript in the page before capture
- `--width <px>` and `--height <px>` to resize the viewport

Examples:

```bash
# Fresh screenshot of the current app
bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts --dev

# Click B1, then capture
bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts --dev --click-cell 0,1

# Click the add-sheet button, wait 500ms, then capture
bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts --dev --click '[data-testid="add-sheet-button"]' --delay 500

# Add a visual annotation through page JS before capture
bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts --dev --eval "document.body.style.outline='4px solid red'"
```
