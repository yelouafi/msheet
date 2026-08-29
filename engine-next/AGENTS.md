# Rust Engineering Guardrails

## Documentation loading

Before changing `engine-next`, read `NORTH_STAR.md` and `CURRENT_STATE.md`
completely. Use the progressive disclosure map in `NORTH_STAR.md` to load only
the architecture details, active phase criteria, deferred issues, and slice
history relevant to the task.

Do not read the complete historical slice log by default. It explains rationale;
current normative behavior belongs to the master and its routed detail
documents. Historical entries and archived decisions never override those
owners. Consult an archived decision only when the concise slice entry lacks
needed rationale or evidence. Treat conflicts between normative documents as
drift that must be reconciled before implementation.

These instructions apply to all handwritten Rust code in this subtree. They are
generic engineering rules; architecture and product behavior belong in their
own specifications and concise historical slice records.

## Priorities

- Optimize first for correctness, explicit ownership, readability, and ease of
  change. Optimize runtime performance only with evidence.
- Minimize complexity across the whole system, especially the knowledge and
  coordination required of callers. Spend design effort when it can remove that
  complexity rather than merely relocate it.
- Make invalid states hard to construct with types and validated constructors.
- Prefer a small complete change over speculative frameworks, placeholder APIs,
  or abstractions for imagined future use.
- Keep the workspace warning-free. Do not hide a design problem with a lint
  suppression, clone, lock, callback, or catch-all context object.

## Module depth, cohesion, and complexity

- Design each module around one coherent responsibility and the knowledge it
  hides. Crate roots declare modules and intentional re-exports; they do not
  accumulate implementation logic.
- Prefer deep modules: a small, stable interface may hide substantial cohesive
  implementation complexity. A module is not improved merely by making its file,
  functions, or types smaller.
- Judge an interface by the knowledge and coordination it demands from callers,
  not only by its item or parameter count. Pull representation choices,
  sequencing, invariants, and recoverable special cases into the module that owns
  them when doing so simplifies its callers.
- Treat duplicated knowledge across modules as information leakage. Callers
  should not reconstruct an owner's representation, repeat its policy, or know
  the order of private implementation steps.
- Split a module when responsibilities or hidden design decisions are genuinely
  independent. Keep related state and behavior together when separating them
  would expose internals, create coordination, or produce forwarding layers.
- Line counts, function length, nesting, parameter count, and method count are
  review signals, not design goals. Review handwritten files above 400 lines,
  functions approaching 80 lines, and types approaching 20 inherent methods;
  keep a cohesive implementation intact when decomposition would make the
  interface shallower or the system harder to understand.
- Extract named phases, cohesive parameter types, or independently meaningful
  abstractions. Do not replace a readable linear operation with fragments,
  trivial forwarding methods, or types that exist only to satisfy a metric.
- Avoid shallow wrappers, long delegation chains, and callback bags. Adjacent
  layers should normally provide different abstractions; pure forwarding is
  justified only by a concrete boundary such as validation, translation,
  ownership, or external integration.
- Avoid `util`, `common`, `helpers`, `manager`, `service`, or `context` dumping
  grounds. Such names are acceptable only when the responsibility remains narrow
  and is stated in module or type documentation.

## Modules and APIs

- Keep items private by default. Prefer `pub(crate)` to `pub`; expose only the
  smallest stable surface required by a caller.
- Make the common operation simple and complete. Prefer a few meaningful
  operations that enforce the module's invariants over a collection of granular
  operations that requires callers to orchestrate its internals.
- Public structs keep fields private unless they are intentionally passive data.
  Constructors validate invariants. Use newtypes and enums instead of primitive
  IDs, boolean mode flags, or magic sentinel values.
- Follow standard Rust naming and conversion conventions. Prefer common standard
  traits over custom equivalents and implement `Debug` for public types.
- Use concrete types internally. Introduce a trait only for a genuine behavioral
  boundary, multiple implementation, or useful test seam; do not create a trait
  for every struct.
- Seal traits that are public only for consumption, not external implementation.
  Avoid broad glob re-exports and prelude modules that obscure ownership.
- Use the modern module layout with named module files and directories; do not
  introduce new `mod.rs` files.

## Ownership, mutation, and concurrency

- Prefer borrowing for temporary access and ownership for retained data. Do not
  scatter `clone` calls merely to appease the borrow checker; first simplify
  lifetimes, split responsibilities, or move ownership to the correct layer.
- Do not introduce `Rc<RefCell<_>>`, `Arc<Mutex<_>>`, cells, locks, atomics, or
  global mutable state as an ownership shortcut. Their use requires a documented
  need, explicit invariants, and focused tests.
- Keep lock scopes small, never call unknown code while holding a lock, and never
  hold a synchronous lock across an asynchronous suspension point.
- Production crates use safe Rust. Unsafe code, unsafe traits or implementations,
  raw-pointer ownership, and unchecked operations require explicit user approval
  plus a dedicated safety document and review. Do not infer approval from a
  performance goal.

## Errors and invariants

- Use typed `Result` errors for recoverable failure and preserve useful sources
  and context. Validate untrusted input at boundaries.
- Prefer interface semantics that eliminate avoidable failure cases or keep
  transient implementation conditions private. Do not make every internal
  exceptional condition part of the caller's error-handling contract.
- Do not use `unwrap`, `expect`, `panic!`, unchecked indexing, or unreachable
  assertions in production paths. Prefer propagation, explicit matching, checked
  access, and types that establish the invariant.
- Assertions are for programmer invariants, not input validation. Prefer
  `debug_assert` for expensive internal consistency checks that need not run in
  release builds.
- Destructors remain infallible and nonblocking. Libraries do not print directly
  to stdout or stderr; return diagnostics or use the configured observability
  boundary.
- Do not commit `todo!`, `unimplemented!`, debugging macros, dead branches, or
  commented-out implementations in production code.

## Dependencies and Cargo

- Prefer the standard library and existing workspace dependencies. A new crate
  requires a concrete capability need and a change-summary note covering
  maintenance, license, target support, enabled features, and why a small local
  implementation is not clearer.
- Declare shared dependency versions and lint policy at workspace level. Commit
  the workspace lockfile and use locked dependency resolution in automated
  checks.
- Pin the toolchain policy, Rust edition, minimum supported Rust version, and
  Cargo resolver deliberately; update them through an explicit maintenance
  change.
- Cargo features are additive capabilities, not mutually exclusive modes or
  conditional semantic changes. Keep default features minimal and document every
  feature.
- Avoid build scripts, procedural macros, and target-specific dependencies unless
  they provide clear value that ordinary Rust cannot. Build scripts write only
  to Cargo's output directory and declare precise rerun inputs.

## Documentation and tests

- Add crate and module documentation that states responsibility and boundaries.
  Document public items, invariants, ownership, error cases, and panic or safety
  contracts where applicable. Keep examples executable as documentation tests.
- Explain hidden design decisions, non-obvious constraints, and why the interface
  takes its shape. Comments should help a future maintainer preserve the
  abstraction without requiring callers to learn the implementation.
- Put focused unit tests near private logic and integration tests behind public
  APIs. Every bug fix gets a regression test that fails without the fix.
- Use property or generated tests for algebraic laws, parsers, state machines,
  and invariants when examples alone are weak. Keep tests deterministic and make
  failure seeds reproducible.
- Test observable behavior rather than private call sequences. Handwritten test
  helpers must remain smaller and simpler than the code they support.
- Performance changes require a representative benchmark and a correctness
  comparison against the clear implementation.

## Tooling policy

- Use default `rustfmt`; do not hand-format against it.
- Configure workspace lints once and inherit them in every crate. Forbid unsafe
  code, enable `clippy::all` and `clippy::pedantic`, and cherry-pick restriction
  lints rather than enabling the entire restriction group.
- At minimum, enforce production-code lints for unwrap, expect, panic, todo,
  unimplemented code, and debugging macros. Configure Clippy thresholds of 80
  lines per function, five arguments, and four nesting levels as review signals;
  a narrow, reasoned exception is preferable to artificial decomposition.
- Lint exceptions must be narrow and include a reason. Do not add crate-wide
  allowances merely to land a change.
- The automated local verification entrypoint must check formatting,
  compilation, lints, tests, documentation, supported targets, and the
  repository's dependency/security policy. Include a lightweight source-size
  report that flags unusually large handwritten files for review without making
  line count an architectural acceptance criterion.

Before handing off a Rust change, run the applicable workspace equivalents of
`cargo fmt --all -- --check`, `cargo check --workspace --all-targets --all-features`,
`cargo clippy --workspace --all-targets --all-features -- -D warnings`,
`cargo test --workspace --all-targets --all-features`, and documentation with
warnings denied. If a command cannot run, report the exact reason.

## Reference baseline

- John Ousterhout, *A Philosophy of Software Design*, 2nd edition
- [Rust API Guidelines](https://rust-lang.github.io/api-guidelines/checklist.html)
- [Rust modules and growing projects](https://doc.rust-lang.org/book/ch07-00-managing-growing-projects-with-packages-crates-and-modules.html)
- [Rust Style Guide](https://doc.rust-lang.org/style-guide/)
- [Clippy usage and lint policy](https://doc.rust-lang.org/stable/clippy/usage.html)
- [Cargo workspaces](https://doc.rust-lang.org/cargo/reference/workspaces.html)
- [Rust test organization](https://doc.rust-lang.org/book/ch11-03-test-organization.html)
- [Recoverable errors](https://doc.rust-lang.org/book/ch09-02-recoverable-errors-with-result.html)
- [Unsafe obligations](https://doc.rust-lang.org/reference/unsafe-keyword.html)
