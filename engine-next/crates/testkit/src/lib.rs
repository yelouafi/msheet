//! Test-only oracles and deterministic validation support for the Rust workspace.

mod oracle;
mod oracle_calculation;
mod oracle_cell;
mod oracle_formula;
mod oracle_reference;
mod oracle_structural_formula;

pub use oracle::{EagerWorkbookOracle, SheetLifecycleOracle};
pub use oracle_cell::OracleCellContent;
