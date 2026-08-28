//! Canonical authored cell content.

use std::sync::Arc;

use msheet_next_formula::Formula;
use msheet_next_semantics::ScalarValue;

/// Durable content authored into one positional worksheet cell.
///
/// Absence from a worksheet's sparse cell store means that the cell has no
/// canonical content. A literal [`ScalarValue::Blank`] remains a present,
/// authored entry and is therefore distinct from absence.
#[derive(Clone, Debug, PartialEq)]
pub enum CellContent {
    /// A typed scalar literal supplied by an authoring or import boundary.
    Literal(ScalarValue),
    /// Durable locale-neutral formula meaning.
    Formula {
        /// Durable locale-neutral semantic formula tree.
        formula: Arc<Formula>,
    },
}

impl CellContent {
    /// Returns this content's literal value when it is a typed literal.
    #[must_use]
    pub const fn as_literal(&self) -> Option<&ScalarValue> {
        match self {
            Self::Literal(value) => Some(value),
            Self::Formula { .. } => None,
        }
    }

    /// Returns durable formula meaning for formula content.
    #[must_use]
    pub fn as_formula(&self) -> Option<&Formula> {
        match self {
            Self::Literal(_) => None,
            Self::Formula { formula } => Some(formula.as_ref()),
        }
    }

    pub(crate) const fn formula_storage(&self) -> Option<&Arc<Formula>> {
        match self {
            Self::Literal(_) => None,
            Self::Formula { formula, .. } => Some(formula),
        }
    }
}
