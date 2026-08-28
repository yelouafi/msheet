//! Oracle-owned canonical cell storage.

use msheet_next_formula::Formula;
use msheet_next_semantics::ScalarValue;
use msheet_next_workbook::CellContent;

/// Oracle-owned canonical cell content used for independent comparisons.
#[derive(Clone, Debug, PartialEq)]
pub enum OracleCellContent {
    /// Authored typed scalar.
    Literal(ScalarValue),
    /// Independently bound formula meaning.
    Formula {
        /// Durable formula tree produced by oracle binding.
        formula: Formula,
    },
}

impl OracleCellContent {
    pub(crate) const fn as_literal(&self) -> Option<&ScalarValue> {
        match self {
            Self::Literal(value) => Some(value),
            Self::Formula { .. } => None,
        }
    }

    pub(crate) const fn as_formula(&self) -> Option<&Formula> {
        match self {
            Self::Literal(_) => None,
            Self::Formula { formula } => Some(formula),
        }
    }
}

impl PartialEq<CellContent> for OracleCellContent {
    fn eq(&self, other: &CellContent) -> bool {
        match (self, other) {
            (Self::Literal(expected), CellContent::Literal(actual)) => expected == actual,
            (
                Self::Formula {
                    formula: expected_formula,
                },
                CellContent::Formula {
                    formula: actual_formula,
                },
            ) => expected_formula == actual_formula.as_ref(),
            (Self::Literal(_), CellContent::Formula { .. })
            | (Self::Formula { .. }, CellContent::Literal(_)) => false,
        }
    }
}
