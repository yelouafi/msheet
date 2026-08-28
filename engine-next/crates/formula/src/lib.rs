//! Versioned semantic formula representations and boundary services.
//!
//! This crate owns locale-neutral parsed formulas, durable workbook formulas,
//! one-time name resolution, formula addressing, and deterministic printing.
//! It does not own workbook state or accept localized source text as workbook
//! meaning.

mod evaluation;
mod formula;
mod printer;
mod random;
mod reference;
mod reference_kernel;
mod resolution;
mod structural;
mod types;
mod validation;

pub use formula::{
    Formula, FormulaArgument, FormulaAst, FormulaNode, FormulaNodeKind, FormulaTreeError,
    ParsedFormula,
};
pub use printer::{
    DeterministicFormulaPrinter, FormulaDefinedNameDisplay, FormulaDefinedNameScope,
    FormulaDisplayNames,
};
pub use random::{DeterministicRandomGenerator, function_name};
pub use reference::{
    AxisReference, FormulaCellReference, FormulaNameReference, FormulaNameScope, FormulaReference,
    FormulaSheetReference, ParsedCellReference, ParsedNameReference, ParsedReference,
    ParsedSheetReference,
};
pub use reference_kernel::{
    FormulaDefinedNameTarget, ReferenceKernelEnvironment, ReferenceKernelFormulaEvaluator,
    ReferenceKernelFormulaResolver, ResolvedCellReferences, ResolvedCellTarget,
};
pub use resolution::{
    FormulaEnvironment, FormulaFunctionEnvironment, FormulaNameEnvironment, FormulaResolutionError,
    FormulaResolver,
};
pub use structural::FormulaStructuralTransformError;
pub use types::{
    BinaryOperator, FormulaFunctionId, FormulaFunctionIdError, FormulaIrVersion, FormulaLookupName,
    FormulaLookupNameError, FormulaNodeId, UnaryOperator,
};
pub use validation::{ReferenceKernelFormulaError, ReferenceKernelFormulaValidator};
