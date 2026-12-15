# Documentation index

Keep this directory small. Status, progress logs and audit trails belong in git
history, not here. Design intent that code cannot explain lives in `/AGENTS.md`.

| Doc | Purpose |
| --- | --- |
| [WORKFLOW.md](WORKFLOW.md) | Agent workflow: risk tiers, roles, gates, test policy, escalation |
| [HISTORY.md](HISTORY.md) | Milestones, why the big rewrite happened, lessons and guardrails — read before large refactors |
| [roadmap.md](roadmap.md) | Product intent, standing rules, what is done and what remains |
| [performance.md](performance.md) | Accepted performance baseline, reproducible guards, archived decisions and unresolved WebKit observation |
| [excel-probing.md](excel-probing.md) | Asking real Excel for expected behavior (AppleScript probe tool, safety, limits) |
| [known-gaps.md](known-gaps.md) | Ranked small-workbook workflow blockers; missing/divergent formulas and conditional-format gaps |
| [practical-workflow-assessment.md](practical-workflow-assessment.md) | Historical 14-workflow assessment plus public real-workbook rehearsal, task cards and ranked blockers; human evaluation pending |
| [e2e-testing.md](e2e-testing.md) | Browser E2E / release gate |
| [release-hardening-gate.md](release-hardening-gate.md) | What the release gate protects |
| [xlsx-compatibility.md](xlsx-compatibility.md) | XLSX mapping policy and intentional losses |
| [xlsx-conformance-harness.md](xlsx-conformance-harness.md) | XLSX validation harness |
| [ooxml-roadmap.md](ooxml-roadmap.md) | OOXML layer scope (complete) |
| [bubble-chart-contract.md](bubble-chart-contract.md) | Bubble chart behavior spec |
| [modularization-boundaries.md](modularization-boundaries.md) | Package dependency direction (enforced by `check:boundaries`) |
| [ui-shell.md](ui-shell.md) | UI shell policy: toolbar, which surface a task gets, apply semantics, compact dialogs, design tokens, reusable building blocks, drift checks |
| [named-range-manager.md](named-range-manager.md) | Named-range ownership contract |
| [workbook-background-preparation.md](workbook-background-preparation.md) | Command-coordinator background preparation contract |
| [workbook-clipboard-interoperability.md](workbook-clipboard-interoperability.md) | Clipboard interop evidence |
| [apps/onboarding/](../apps/onboarding/README.md) | Interactive onboarding page for formula evaluation in workbook-runtime (open index.html) |
