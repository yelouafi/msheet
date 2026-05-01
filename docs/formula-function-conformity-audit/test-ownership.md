# Formula Function Test Ownership

Function implementation behavior tests now live with the package that owns the
implementation under `packages/formula-pack-*/src/__tests__`.

The engine no longer owns per-pack conformity cases. Engine formula tests should
cover parser/evaluator/runtime behavior, spreadsheet workflows, injected
registries, recalc, references, spills, editing, clipboard, and history.

`packages/formula-packs-full-preset` owns only composition guarantees:

- included pack list and ordering
- duplicate function/canonical-name coverage
- merged definition/signature coverage
- locale metadata coverage across the composed preset
- representative localized-name resolution

Pack tests use `@msheet/formula/test-utils` and explicit package registries.
When a behavior case intentionally composes with helper functions from another
pack, that helper is a test-only support dependency in the owning package.

Skipped optional positional arguments are audited with
`npm run check:omitted-arguments`. Ordinary functions with optional middle
slots must opt in through `allowOmittedArguments`; `LAMBDA` is intentionally
excluded from that requirement because it is a variadic special form whose
parameter-name list is followed by a required calculation body.
