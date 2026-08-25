# Decision 0003: Unresolved Formula Symbol Ownership

Date: 2026-08-24

Status: superseded by Decisions 0011 and 0012

## Context

A formula can refer to a sheet or defined name that does not exist in the
captured workbook version. The canonical workbook must retain enough semantic
intent to preserve the error and to bind predictably if a matching definition
appears later. Calculation also needs an identity for dependency tracking of
the currently unresolved target.

Persisting a runtime symbol identity in canonical formula IR would make a
rebuildable dependency-graph concern durable. Treating the missing target as a
fake sheet, name, or cell would weaken the selective-identity model. Retaining
only lossless source text would make presentation authoritative.

## Decision

Canonical formula IR stores a validated, normalized unresolved lookup
descriptor. It records the target category, lookup key, and declared scope
needed to repeat binding. It does not store an `UnresolvedSheetSymbolId`,
`NameBindingSymbolId`, graph node, cache key, or other runtime identity.

Prepared runtime derives a placement- and version-bound unresolved symbol for
each unresolved canonical reference. Those symbol identities are rebuildable,
need not survive serialization, and cannot be supplied by formula-command
callers.

When a later workbook version introduces a matching target, preparation binds
the canonical lookup descriptor to the real stable identity without reparsing
formula source. The canonical descriptor changes only when a semantic command
rewrites the formula or binding policy requires a versioned migration.

Lossless presentation may retain the authored spelling, quoting, and trivia.
The canonical lookup key—not that presentation—controls rebinding.

## Consequences

- Native persistence records unresolved lookup intent but not runtime symbol
  identities.
- Rebuilding prepared runtime deterministically recreates unresolved bindings
  for the exact version and placement.
- Missing targets cannot acquire fake durable identities.
- Formula sharing remains independent of placement-specific unresolved symbol
  identities.
- Lookup-key normalization is part of the authoring/import boundary and the
  versioned semantic contract; this decision does not choose a locale-sensitive
  normalization algorithm.
- Opaque preservation of unsupported external formulas remains a separate
  decision.

## Rejected alternatives

### Persist unresolved runtime symbol identities

Rejected because dependency and binding symbols belong to rebuildable prepared
runtime and have no durable workbook meaning.

### Represent missing targets as fake semantic entities

Rejected because it would blur the distinction between a real stable identity
and a failed lookup while complicating later creation and deletion semantics.

### Retain only authored source spelling

Rejected because source presentation is language-specific and cannot be the
canonical rebinding contract.
