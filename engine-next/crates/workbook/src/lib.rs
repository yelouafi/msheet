//! Headless workbook state, transaction preparation, and atomic publication.
//!
//! The public facade exposes immutable retained versions and sealed prepared
//! transactions. Draft state remains private and publication consumes the
//! prepared capability.

mod calculation;
mod cell;
mod change;
mod command;
mod defined_name;
mod dependency;
mod engine;
mod error;
mod formula;
mod sheet;
mod state;
mod transaction;

pub use cell::CellContent;
pub use change::{Change, ChangeSet};
pub use command::{CommandResult, WorkbookCommand};
pub use defined_name::{DefinedName, DefinedNameName, DefinedNameNameError, DefinedNameScope};
pub use engine::{Publication, WorkbookEngine};
pub use error::{EngineCreationError, PrepareError, PublishError};
pub use sheet::{SheetName, SheetNameError, Worksheet};
pub use state::{CalculationSnapshot, CanonicalWorkbook, WorkbookVersion};
pub use transaction::PreparedTransaction;
