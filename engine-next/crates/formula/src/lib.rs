//! Versioned semantic formula representations and boundary services.
//!
//! This crate owns locale-neutral unbound formulas, durable canonical formula
//! IR, binding and validation contracts, formula placement, lossless
//! presentation correspondence, and deterministic printing. It does not own
//! workbook state or accept localized source text as workbook meaning.

mod binding;
mod direct_cell;
mod evaluation;
mod formula;
mod preparation;
mod prepared;
mod presentation;
mod printer;
mod reference;
mod types;
mod validation;

pub use binding::{
    BindingEnvironment, CanonicalValidationError, FormulaBinder, FormulaBindingError,
};
pub use direct_cell::{
    DirectCellFormulaError, DirectCellFormulaValidator, PreparedFormulaEvaluator,
};
pub use evaluation::{ReferenceFreeFormulaError, ReferenceFreeFormulaEvaluator};
pub use formula::{
    CanonicalFormula, FormulaArgument, FormulaAst, FormulaNode, FormulaNodeKind, FormulaTreeError,
    UnboundFormula,
};
pub use preparation::FormulaPreparer;
pub use prepared::{
    FormulaDependency, FormulaPreparationError, PreparationEnvironment, PreparedBinding,
    PreparedCellTarget, PreparedFormula, PreparedNameTarget, PreparedReferenceTarget,
};
pub use presentation::{
    FormulaPresentation, LosslessFormulaSyntax, LosslessSyntaxError,
    PresentationCorrespondenceError, PresentationOrigin, SyntaxToken, SyntaxTokenRole,
};
pub use printer::{DeterministicFormulaPrinter, FormulaDisplayNames};
pub use reference::{
    AxisReference, CanonicalCellReference, CanonicalNameReference, CanonicalNameScope,
    CanonicalReference, CanonicalSheetReference, UnboundCellReference, UnboundNameReference,
    UnboundReference, UnboundSheetReference,
};
pub use types::{
    BinaryOperator, FormulaFunctionId, FormulaFunctionIdError, FormulaIrVersion, FormulaLookupName,
    FormulaLookupNameError, FormulaNodeId, FormulaPlacement, UnaryOperator,
};
