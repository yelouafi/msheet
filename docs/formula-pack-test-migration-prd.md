# PRD: Formula Pack Test Migration

## Goal

Move function-pack behavior tests out of the former monolithic engine package and into the packages that own those functions. Keep workbook/session/interaction coverage focused on spreadsheet interaction, recalc, editing, references, clipboard, history, and injected-registry integration.

## Execution Status

Completed on 2026-04-30. Pack behavior tests now live under
`packages/formula-pack-*/src/__tests__`, full-preset tests cover composition
only, and the former engine facade has been retired in favor of direct
`@msheet/workbook`, `@msheet/session`, and `@msheet/interaction` packages.

## Latest Status

Last updated: 2026-05-01.

- Overall status: complete.
- Shared formula-pack harness: complete in `@msheet/formula/test-utils`.
- Package-local tests: complete for all 17 `packages/formula-pack-*` packages.
- Full preset tests: composition-only coverage is in place.
- Engine cleanup: complete; formula runtime, conformity harness, and parity tracking tests were moved into owning packages, and the unused `@msheet/engine` facade has been removed.
- Formula-pack runtime boundaries: complete. Shared date/day-count helpers now live in `@msheet/formula/date-runtime`; `@msheet/formula-pack-financial` no longer has a production dependency on `@msheet/formula-pack-date`; and `npm run check:boundaries` enforces that `packages/formula-pack-*` production source and runtime manifests do not depend on sibling packs or higher-level workbook/session/interaction/UI packages.
- Root wiring: `npm run test`, `npm run test:formula`, and `npm run test:formula:conformity` now execute package-local pack and preset suites. Former formula known-failure coverage has been promoted into owning package tests.
- Docs: inventory and ownership docs were added in `docs/formula-pack-test-migration-inventory.md` and `docs/formula-function-conformity-audit/test-ownership.md`.
- Omitted optional argument audit: complete for ordinary function signatures. Use `npm run check:omitted-arguments` to verify that every function with a skippable optional positional slot either has `allowOmittedArguments` metadata or is an explicit special-form exception. `LAMBDA` is the only current exception because its optional-looking parameter is a variadic name-binding form, not a skippable positional argument.

Validation completed successfully on 2026-04-30:

- `npm --workspace @msheet/formula run build`
- all package-local `npm --workspace @msheet/formula-pack-* run test` suites
- `npm --workspace @msheet/formula-packs-full-preset run test`
- `npm run build`
- `npm run test`

## Task Status

| Task | Status | Result |
| --- | --- | --- |
| T00 inventory and map | Complete | Migration inventory added and ownership mismatches documented. |
| T01 shared pack test harness | Complete | Shared registry-based formula audit utilities live in `@msheet/formula/test-utils`. |
| T02 root and package test scripts | Complete | Every formula-pack package has a local `test` script; root scripts run pack suites. |
| T03 core and aggregate packs | Complete | Aggregate, array, array-reducer, logical, information, formatting, conversion, and date tests moved or split. |
| T04 math and matrix packs | Complete | Math and matrix algebra tests moved to owning packages. |
| T05 lookup/reference/text/database packs | Complete | Mixed lookup/reference files split; text and database suites moved. |
| T06 statistics pack | Complete | Statistics tests moved, with `statistics-core` correctly owned by aggregates. |
| T07 engineering pack | Complete | Engineering tests moved, with base-conversion owned by conversion and bitwise/step owned by math. |
| T08 financial pack | Complete | Financial suites moved to `@msheet/formula-pack-financial`. |
| T09 preset composition cleanup | Complete | Full preset tests now verify composition, duplicates, metadata, ordering, and representative localization. |
| T10 engine test cleanup | Complete | Engine formula conformity/runtime/parity tests and coverage gate removed. |
| T11 final validation and docs | Complete | Docs updated and final validation passed. |
| T12 formula-pack runtime boundary cleanup | Complete | Shared date runtime moved to `@msheet/formula`; financial runtime dependency on date pack removed; boundary checks now enforce sibling-pack isolation for production pack code. |
| T13 retire engine facade | Complete | Removed unused `@msheet/engine` compatibility workspace; root build/test now validate the real modular slices directly. |

## Why

Function packs now live outside the engine. Their tests should follow the same ownership boundary so each pack can evolve, validate, and publish independently. The full preset should own composition guarantees, while the engine should only prove that supplied packs participate correctly in spreadsheet workflows.

## Success Criteria

- Every `packages/formula-pack-*` package with function implementations has a package-local `test` script.
- Function behavior, locale, signature, and edge-case tests live with the relevant pack.
- `packages/formula-packs-full-preset` tests only preset composition: included packs, duplicate coverage, locale/signature completeness across the full preset, and pack ordering.
- The former `packages/engine` facade has been removed after formula conformity, runtime, and parity coverage moved into owning packages.
- Workbook, session, and interaction tests cover headless document and interaction workflows directly.
- Root `npm run test` builds and tests all affected packages.

## Non-Goals

- Do not change formula behavior while moving tests.
- Do not push `displayLanguage` into engine or workbook persistence.
- Do not reintroduce a monolithic engine facade unless there is a concrete consumer need.

## Task JSON

Historical note: the task JSON below records the original migration plan and
therefore contains former `packages/engine` paths that no longer exist.

```json
{
  "prd": {
    "id": "formula-pack-test-migration",
    "title": "Move function-pack tests to owning packages",
    "repo": "/Users/yelouafi/cod/demos/msheet",
    "status": "completed",
    "completed_at": "2026-04-30",
    "last_updated": "2026-04-30",
    "primary_validation": "npm run test"
  },
  "agent_guidance": {
    "use_subagents": true,
    "parallelize_by_disjoint_write_scope": true,
    "do_not_revert_unrelated_changes": true,
    "critical_rules": [
      "Keep production @msheet/engine free of @msheet/formula-pack-* dependencies.",
      "Keep engine behavior tests in packages/engine/src/engine/__tests__.",
      "For every moved test, preserve existing assertions unless the assertion only checked old file/package ownership.",
      "When package tests need formula evaluation, prefer a shared @msheet/formula test harness over importing @msheet/engine.",
      "Run targeted tests for each touched package, then run npm run test."
    ]
  },
  "shared_context": {
    "current_pack_preset": "packages/formula-packs-full-preset",
    "current_engine_formula_tests": "packages/engine/src/engine/formula/__tests__",
    "current_conformity_group_tests": "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups",
    "current_docs": "docs/formula-function-conformity-audit",
    "root_test_command": "npm run test"
  },
  "tasks": [
    {
      "id": "T00-inventory-and-map",
      "title": "Build migration inventory",
      "agent_type": "explorer",
      "parallelizable": true,
      "depends_on": [],
      "write_scope": [
        "docs/formula-pack-test-migration-inventory.md"
      ],
      "read_scope": [
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups",
        "packages/formula-pack-*",
        "docs/formula-function-conformity-audit"
      ],
      "deliverables": [
        "A table mapping every conformity group test file to the target formula-pack package.",
        "A list of tests that should remain in engine because they validate engine integration rather than pack behavior.",
        "A list of shared harness capabilities required by moved tests."
      ],
      "validation": [
        "Manual review of inventory file"
      ]
    },
    {
      "id": "T01-shared-pack-test-harness",
      "title": "Create shared formula-pack test harness",
      "agent_type": "worker",
      "parallelizable": false,
      "depends_on": [
        "T00-inventory-and-map"
      ],
      "write_scope": [
        "packages/formula/src/test-utils/**",
        "packages/formula/package.json",
        "packages/formula/tsconfig.json"
      ],
      "read_scope": [
        "packages/engine/src/engine/formula/__tests__/conformity-audit/harness.ts",
        "packages/engine/src/engine/formula/evaluator.ts",
        "packages/formula/src/**"
      ],
      "deliverables": [
        "Package-agnostic formula evaluation test utilities available to formula-pack tests.",
        "Utilities for scalar, matrix, approximate, and error expectations.",
        "A way to evaluate formulas against a supplied FormulaFunctionRegistry without importing @msheet/engine production modules."
      ],
      "validation": [
        "npm --workspace @msheet/formula run build"
      ],
      "notes": [
        "If the evaluator must move from engine to formula, do that as a focused subtask and leave engine re-export compatibility if needed.",
        "Do not duplicate large harness logic into every pack."
      ]
    },
    {
      "id": "T02-root-and-package-test-scripts",
      "title": "Add package-local test scripts and root wiring",
      "agent_type": "worker",
      "parallelizable": false,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "package.json",
        "package-lock.json",
        "packages/formula-pack-*/package.json"
      ],
      "read_scope": [
        "packages/formula-pack-*/package.json",
        "packages/formula-packs-full-preset/package.json",
        "packages/engine/package.json"
      ],
      "deliverables": [
        "Each formula-pack package has a test script once it owns tests.",
        "Root npm run test includes package tests before engine/app tests.",
        "Package lock reflects devDependency changes."
      ],
      "validation": [
        "npm install --package-lock-only",
        "npm run test"
      ],
      "notes": [
        "This task may be updated incrementally as migration workers land pack tests."
      ]
    },
    {
      "id": "T03-migrate-core-and-aggregate-packs",
      "title": "Move aggregate, array, array-reducer, logical, information, formatting, conversion, and date tests",
      "agent_type": "worker",
      "parallelizable": true,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "packages/formula-pack-aggregates/src/__tests__/**",
        "packages/formula-pack-array/src/__tests__/**",
        "packages/formula-pack-array-reducers/src/__tests__/**",
        "packages/formula-pack-logical/src/__tests__/**",
        "packages/formula-pack-information/src/__tests__/**",
        "packages/formula-pack-formatting/src/__tests__/**",
        "packages/formula-pack-conversion/src/__tests__/**",
        "packages/formula-pack-date/src/__tests__/**",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/aggregates.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/information-and-logical.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/formatting.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/conversion-and-date.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/lookup-and-arrays.test.ts"
      ],
      "deliverables": [
        "Moved tests import target pack FORMULA_FUNCTION_PACK directly.",
        "Tests use package-local registries and shared harness utilities.",
        "Engine copies are removed after package tests pass."
      ],
      "validation": [
        "npm --workspace @msheet/formula-pack-aggregates run test",
        "npm --workspace @msheet/formula-pack-array run test",
        "npm --workspace @msheet/formula-pack-array-reducers run test",
        "npm --workspace @msheet/formula-pack-logical run test",
        "npm --workspace @msheet/formula-pack-information run test",
        "npm --workspace @msheet/formula-pack-formatting run test",
        "npm --workspace @msheet/formula-pack-conversion run test",
        "npm --workspace @msheet/formula-pack-date run test"
      ]
    },
    {
      "id": "T04-migrate-math-and-matrix-packs",
      "title": "Move math and matrix algebra tests",
      "agent_type": "worker",
      "parallelizable": true,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "packages/formula-pack-math/src/__tests__/**",
        "packages/formula-pack-matrix-algebra/src/__tests__/**",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/math-core.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/math-rounding-and-combinatorics.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/math-special.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/math-trig-and-unary.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/matrix-algebra.test.ts"
      ],
      "deliverables": [
        "Math tests live under formula-pack-math.",
        "Matrix tests live under formula-pack-matrix-algebra.",
        "Engine copies are removed after package tests pass."
      ],
      "validation": [
        "npm --workspace @msheet/formula-pack-math run test",
        "npm --workspace @msheet/formula-pack-matrix-algebra run test"
      ]
    },
    {
      "id": "T05-migrate-lookup-reference-text-database-packs",
      "title": "Move lookup, reference, text, and database tests",
      "agent_type": "worker",
      "parallelizable": true,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "packages/formula-pack-lookup/src/__tests__/**",
        "packages/formula-pack-reference/src/__tests__/**",
        "packages/formula-pack-text/src/__tests__/**",
        "packages/formula-pack-database/src/__tests__/**",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/lookup-and-match.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/text.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/database.test.ts"
      ],
      "deliverables": [
        "Lookup/reference tests are split by owned function pack.",
        "Text tests live under formula-pack-text.",
        "Database tests live under formula-pack-database.",
        "Engine copies are removed after package tests pass."
      ],
      "validation": [
        "npm --workspace @msheet/formula-pack-lookup run test",
        "npm --workspace @msheet/formula-pack-reference run test",
        "npm --workspace @msheet/formula-pack-text run test",
        "npm --workspace @msheet/formula-pack-database run test"
      ]
    },
    {
      "id": "T06-migrate-statistics-pack",
      "title": "Move statistics tests",
      "agent_type": "worker",
      "parallelizable": true,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "packages/formula-pack-statistics/src/__tests__/**",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-core.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-descriptive.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-percentiles.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-regression.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-trend.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-distributions-core.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-easy.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-beta-gamma.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-chi-f.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/statistics-t-lognorm-discrete.test.ts"
      ],
      "deliverables": [
        "Statistics tests live under formula-pack-statistics.",
        "Large test files are split by source module when useful.",
        "Engine copies are removed after package tests pass."
      ],
      "validation": [
        "npm --workspace @msheet/formula-pack-statistics run test"
      ],
      "notes": [
        "This is a large pack and may be split into subagent subtasks by statistics module."
      ]
    },
    {
      "id": "T07-migrate-engineering-pack",
      "title": "Move engineering tests",
      "agent_type": "worker",
      "parallelizable": true,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "packages/formula-pack-engineering/src/__tests__/**",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/engineering-base-conversion.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/engineering-bitwise-and-step.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/engineering-bessel.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/engineering-complex-core.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/engineering-convert.test.ts"
      ],
      "deliverables": [
        "Engineering tests live under formula-pack-engineering.",
        "Engine copies are removed after package tests pass."
      ],
      "validation": [
        "npm --workspace @msheet/formula-pack-engineering run test"
      ]
    },
    {
      "id": "T08-migrate-financial-pack",
      "title": "Move financial tests",
      "agent_type": "worker",
      "parallelizable": true,
      "depends_on": [
        "T01-shared-pack-test-harness"
      ],
      "write_scope": [
        "packages/formula-pack-financial/src/__tests__/**",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-foundations.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-tvm-follow-ons.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-depreciation.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-discount-treasury.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-iterative-cashflow.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-coupon-schedule-duration.test.ts",
        "packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups/financial-pricing-accrual-odd-coupon.test.ts"
      ],
      "deliverables": [
        "Financial tests live under formula-pack-financial.",
        "Engine copies are removed after package tests pass."
      ],
      "validation": [
        "npm --workspace @msheet/formula-pack-financial run test"
      ],
      "notes": [
        "The financial pack depends on date helpers; keep production dependencies package-local and explicit."
      ]
    },
    {
      "id": "T09-preset-composition-cleanup",
      "title": "Keep only composition coverage in full preset",
      "agent_type": "worker",
      "parallelizable": false,
      "depends_on": [
        "T03-migrate-core-and-aggregate-packs",
        "T04-migrate-math-and-matrix-packs",
        "T05-migrate-lookup-reference-text-database-packs",
        "T06-migrate-statistics-pack",
        "T07-migrate-engineering-pack",
        "T08-migrate-financial-pack"
      ],
      "write_scope": [
        "packages/formula-packs-full-preset/src/__tests__/**"
      ],
      "deliverables": [
        "Preset tests verify pack list, duplicate IDs, merged function count, locale/signature completeness, and representative localization.",
        "Preset tests do not duplicate detailed function behavior covered by individual packs."
      ],
      "validation": [
        "npm --workspace @msheet/formula-packs-full-preset run test"
      ]
    },
    {
      "id": "T10-engine-test-cleanup",
      "title": "Remove pack-specific conformity tests from engine and preserve engine integration smoke tests",
      "agent_type": "worker",
      "parallelizable": false,
      "depends_on": [
        "T09-preset-composition-cleanup"
      ],
      "write_scope": [
        "packages/engine/src/engine/formula/__tests__/conformity-audit/**",
        "packages/engine/src/engine/formula/__tests__/runtime/**",
        "packages/engine/src/engine/__tests__/**"
      ],
      "deliverables": [
        "Engine no longer owns per-pack function conformity files.",
        "Formula runtime and parity tests move to formula, pack, or preset ownership.",
        "Coverage gates are updated or removed if they only applied to old engine-owned pack tests."
      ],
      "validation": [
        "npm --workspace @msheet/engine run test"
      ]
    },
    {
      "id": "T11-final-validation-and-docs",
      "title": "Run final validation and update docs",
      "agent_type": "worker",
      "parallelizable": false,
      "depends_on": [
        "T10-engine-test-cleanup"
      ],
      "write_scope": [
        "docs/formula-pack-test-migration-prd.md",
        "docs/formula-function-conformity-audit/**",
        "package.json",
        "package-lock.json"
      ],
      "deliverables": [
        "PRD task statuses updated to complete or follow-up.",
        "Docs mention new package-local test ownership.",
        "Root scripts reflect the final test topology."
      ],
      "validation": [
        "npm run test",
        "npm run build"
      ]
    }
  ],
  "recommended_parallel_groups": [
    {
      "after": [
        "T01-shared-pack-test-harness"
      ],
      "run_in_parallel": [
        "T03-migrate-core-and-aggregate-packs",
        "T04-migrate-math-and-matrix-packs",
        "T05-migrate-lookup-reference-text-database-packs",
        "T06-migrate-statistics-pack",
        "T07-migrate-engineering-pack",
        "T08-migrate-financial-pack"
      ]
    }
  ],
  "final_acceptance": {
    "commands": [
      "npm run test",
      "npm run build"
    ],
    "checks": [
      "No production @msheet/engine imports from @msheet/formula-pack-*.",
      "No pack-specific conformity files remain under packages/engine/src/engine/formula/__tests__/conformity-audit/function-groups.",
      "Each package-local test suite can be run independently."
    ]
  }
}
```
