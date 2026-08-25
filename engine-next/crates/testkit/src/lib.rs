//! Test-only oracles and deterministic validation support for the Rust workspace.

mod oracle;
mod oracle_calculation;

pub use oracle::{EagerWorkbookOracle, SheetLifecycleOracle};
