//! Canonical authored cell content.

use msheet_next_formula::{CanonicalFormula, FormulaPresentation};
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
    /// Canonical formula meaning and its non-authoritative lossless presentation.
    Formula {
        /// Durable locale-neutral semantic formula tree.
        canonical: CanonicalFormula,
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

    /// Returns canonical formula meaning and presentation for formula content.
    #[must_use]
    pub const fn as_formula(&self) -> Option<(&CanonicalFormula, &FormulaPresentation)> {
        match self {
            Self::Literal(_) => None,
            Self::Formula {
                canonical,
                presentation,
            } => Some((canonical, presentation)),
        }
    }
}
