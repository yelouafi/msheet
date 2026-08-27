//! Canonical authored cell content.

use std::sync::Arc;

use msheet_next_formula::{Formula, FormulaPresentation};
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
    /// Durable formula meaning and its non-authoritative lossless presentation.
    Formula {
        /// Durable locale-neutral semantic formula tree.
        formula: Arc<Formula>,
        /// Lossless preserved syntax or deterministic regenerated presentation.
        presentation: FormulaPresentation,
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

    /// Returns durable formula meaning and presentation for formula content.
    #[must_use]
    pub fn as_formula(&self) -> Option<(&Formula, &FormulaPresentation)> {
        match self {
            Self::Literal(_) => None,
            Self::Formula {
                formula,
                presentation,
            } => Some((formula.as_ref(), presentation)),
        }
    }

    pub(crate) const fn formula_storage(&self) -> Option<&Arc<Formula>> {
        match self {
            Self::Literal(_) => None,
            Self::Formula { formula, .. } => Some(formula),
        }
    }

    pub(crate) fn replace_formula_presentation(
        &mut self,
        replacement: FormulaPresentation,
    ) -> bool {
        if let Self::Formula { presentation, .. } = self {
            *presentation = replacement;
            true
        } else {
            false
        }
    }
}
