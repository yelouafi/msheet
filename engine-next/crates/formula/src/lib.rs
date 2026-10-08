//! Versioned semantic formula representations and boundary services.
//!
//! This crate owns locale-neutral parsed formulas, durable workbook formulas,
//! one-time name resolution, formula addressing, and deterministic printing.
//! It does not own workbook state or accept localized source text as workbook
//! meaning.

mod evaluation;
mod formula;
mod function;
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
pub use function::{
    FormulaArgumentCoercion, FormulaFunctionArgumentEvaluation, FormulaFunctionArity,
    FormulaFunctionMetadata, FormulaFunctionReadPolicy, FormulaFunctionReturnCategory,
    FormulaFunctionShapePolicy, FormulaFunctionVolatility, FormulaReferenceReader,
    function_metadata, function_name,
};
pub use printer::{
    DeterministicFormulaPrinter, FormulaDefinedNameDisplay, FormulaDefinedNameScope,
    FormulaDisplayNames,
};
pub use random::DeterministicRandomGenerator;
pub use reference::{
    AxisReference, FormulaCellReference, FormulaNameReference, FormulaNameScope,
    FormulaRangeReference, FormulaReference, FormulaSheetReference, FormulaStructuredReference,
    ParsedCellReference, ParsedNameReference, ParsedRangeReference, ParsedReference,
    ParsedSheetReference, ParsedStructuredReference, StructuredReferenceKind,
};
pub use reference_kernel::{
    FormulaDefinedNameTarget, FormulaDependencySet, ReferenceKernelEnvironment,
    ReferenceKernelEvaluation, ReferenceKernelFormulaDependencyResolver,
    ReferenceKernelFormulaEvaluator, ReferenceKernelFormulaResolver, ResolvedCellReferences,
    ResolvedCellTarget,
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
