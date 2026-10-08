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
mod restoration;
mod revision;
mod sheet;
mod spill;
mod state;
mod structural;
mod table;
mod transaction;

pub use cell::CellContent;
pub use change::{Change, ChangeSet};
pub use command::{
    CommandResult, RangeCopyCreatedName, RangeCopyNameConflictResolution, WorkbookCommand,
};
pub use defined_name::{
    DefinedName, DefinedNameName, DefinedNameNameError, DefinedNameScope, DefinedNameTarget,
};
pub use engine::{Publication, RestorationPublication, WorkbookEngine};
pub use error::{EngineCreationError, PrepareError, PublishError, RestorationError};
pub use restoration::PreparedRestoration;
pub use revision::RuntimeRevision;
pub use sheet::{SheetName, SheetNameError, Worksheet};
pub use spill::SpillFootprint;
pub use state::{CalculationSnapshot, CanonicalWorkbook, WorkbookVersion};
pub use table::{
    Table, TableColumn, TableColumnName, TableDefinitionError, TableName, TableNameError,
};
pub use transaction::PreparedTransaction;
