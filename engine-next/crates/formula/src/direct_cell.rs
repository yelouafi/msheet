//! Validation, reference resolution, and evaluation for direct-cell formulas.

use std::fmt;

use msheet_next_semantics::{CellAddress, CellCoordinate, ScalarValue, SheetId, SpreadsheetError};

use crate::evaluation::{evaluate_binary, evaluate_unary, is_basic_arithmetic};
use crate::{
    AxisReference, Formula, FormulaCellReference, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaReference, FormulaSheetReference, ParsedFormula, ParsedReference,
};

/// Formula shape excluded from direct-cell-reference calculation.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum DirectCellFormulaError {
    /// Defined names are outside this vertical.
    NameReference {
        /// Occurrence containing the name.
        node: FormulaNodeId,
    },
    /// Functions are outside this vertical.
    Function {
        /// Occurrence containing the invocation.
        node: FormulaNodeId,
    },
    /// The binary operator is outside the arithmetic subset.
    UnsupportedBinaryOperator {
        /// Occurrence containing the operator.
        node: FormulaNodeId,
        /// Unsupported locale-neutral operator.
        operator: crate::BinaryOperator,
    },
}

impl fmt::Display for DirectCellFormulaError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "unsupported direct-cell formula: {self:?}")
    }
}

impl std::error::Error for DirectCellFormulaError {}

/// Stateless validator for the direct-cell-reference formula subset.
#[derive(Clone, Copy, Debug, Default)]
pub struct DirectCellFormulaValidator;

impl DirectCellFormulaValidator {
    /// Validates locale-neutral parsed input before workbook resolution.
    ///
    /// # Errors
    ///
    /// Returns [`DirectCellFormulaError`] for names, functions, or unsupported
    /// operators.
    pub fn validate_parsed(formula: &ParsedFormula) -> Result<(), DirectCellFormulaError> {
        validate_node(formula.root(), &is_parsed_cell)
    }

    /// Validates a durable stored formula.
    ///
    /// # Errors
    ///
    /// Returns [`DirectCellFormulaError`] for names, functions, or unsupported
    /// operators.
    pub fn validate_formula(formula: &Formula) -> Result<(), DirectCellFormulaError> {
        validate_node(formula.root(), &is_formula_cell)
    }
}

/// Concrete result of resolving one direct cell-reference occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ResolvedCellTarget {
    /// Exact cell in the candidate workbook.
    Cell(CellAddress),
    /// Missing sheet or out-of-domain relative coordinate.
    Invalid,
}

/// Rebuild-local resolved occurrence targets for one formula cell.
#[derive(Clone, Debug)]
pub struct ResolvedCellReferences {
    targets: Vec<(FormulaNodeId, ResolvedCellTarget)>,
}

impl ResolvedCellReferences {
    /// Returns the target of one stored reference occurrence.
    #[must_use]
    pub fn target(&self, node_id: FormulaNodeId) -> Option<ResolvedCellTarget> {
        self.targets
            .binary_search_by_key(&node_id, |target| target.0)
            .ok()
            .and_then(|index| self.targets.get(index))
            .map(|target| target.1)
    }

    /// Iterates exact resolved cell dependencies in occurrence order.
    pub fn resolved_cells(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.targets.iter().filter_map(|target| match target.1 {
            ResolvedCellTarget::Cell(address) => Some(address),
            ResolvedCellTarget::Invalid => None,
        })
    }
}

/// Resolves stored direct references from their containing cell address.
#[derive(Clone, Copy, Debug, Default)]
pub struct DirectCellFormulaResolver;

impl DirectCellFormulaResolver {
    /// Resolves every reference occurrence against the candidate workbook.
    #[must_use]
    pub fn resolve(
        formula: &Formula,
        address: CellAddress,
        mut contains_sheet: impl FnMut(SheetId) -> bool,
    ) -> ResolvedCellReferences {
        let mut targets = Vec::new();
        resolve_node(formula.root(), address, &mut contains_sheet, &mut targets);
        targets.sort_by_key(|target| target.0);
        ResolvedCellReferences { targets }
    }
}

/// Evaluates a stored formula using its rebuild-local resolved references.
#[derive(Clone, Copy, Debug, Default)]
pub struct DirectCellFormulaEvaluator;

impl DirectCellFormulaEvaluator {
    /// Evaluates a formula whose formula precedents have already calculated.
    #[must_use]
    pub fn evaluate(
        formula: &Formula,
        references: &ResolvedCellReferences,
        mut read_cell: impl FnMut(CellAddress) -> Option<ScalarValue>,
    ) -> ScalarValue {
        evaluate_node(formula.root(), references, &mut read_cell)
    }
}

fn validate_node<Target>(
    node: &FormulaNode<Target>,
    is_cell: &impl Fn(&Target) -> bool,
) -> Result<(), DirectCellFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => Ok(()),
        FormulaNodeKind::Unary { operand, .. } => validate_node(operand, is_cell),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            if !is_basic_arithmetic(*operator) {
                return Err(DirectCellFormulaError::UnsupportedBinaryOperator {
                    node: node.id(),
                    operator: *operator,
                });
            }
            validate_node(left, is_cell)?;
            validate_node(right, is_cell)
        }
        FormulaNodeKind::Function { .. } => {
            Err(DirectCellFormulaError::Function { node: node.id() })
        }
        FormulaNodeKind::Reference(target) if is_cell(target) => Ok(()),
        FormulaNodeKind::Reference(_) => {
            Err(DirectCellFormulaError::NameReference { node: node.id() })
        }
    }
}

const fn is_parsed_cell(reference: &ParsedReference) -> bool {
    matches!(reference, ParsedReference::Cell(_))
}

const fn is_formula_cell(reference: &FormulaReference) -> bool {
    matches!(reference, FormulaReference::Cell(_))
}

fn resolve_node(
    node: &FormulaNode<FormulaReference>,
    address: CellAddress,
    contains_sheet: &mut impl FnMut(SheetId) -> bool,
    targets: &mut Vec<(FormulaNodeId, ResolvedCellTarget)>,
) {
    match node.kind() {
        FormulaNodeKind::Scalar(_) | FormulaNodeKind::Function { .. } => {}
        FormulaNodeKind::Unary { operand, .. } => {
            resolve_node(operand, address, contains_sheet, targets);
        }
        FormulaNodeKind::Binary { left, right, .. } => {
            resolve_node(left, address, contains_sheet, targets);
            resolve_node(right, address, contains_sheet, targets);
        }
        FormulaNodeKind::Reference(FormulaReference::Cell(reference)) => {
            targets.push((node.id(), resolve_cell(reference, address, contains_sheet)));
        }
        FormulaNodeKind::Reference(FormulaReference::Name(_)) => {
            targets.push((node.id(), ResolvedCellTarget::Invalid));
        }
    }
}

fn resolve_cell(
    reference: &FormulaCellReference,
    address: CellAddress,
    contains_sheet: &mut impl FnMut(SheetId) -> bool,
) -> ResolvedCellTarget {
    let Some(coordinate) =
        resolve_coordinate(address.coordinate(), reference.row(), reference.column())
    else {
        return ResolvedCellTarget::Invalid;
    };
    let sheet_id = match reference.sheet() {
        FormulaSheetReference::Current => Some(address.sheet_id()),
        FormulaSheetReference::Sheet(sheet_id) => contains_sheet(*sheet_id).then_some(*sheet_id),
        FormulaSheetReference::Broken => None,
    };
    sheet_id.map_or(ResolvedCellTarget::Invalid, |sheet_id| {
        ResolvedCellTarget::Cell(CellAddress::new(sheet_id, coordinate))
    })
}

fn resolve_coordinate(
    anchor: CellCoordinate,
    row: AxisReference,
    column: AxisReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), row)?,
        resolve_axis(anchor.column(), column)?,
    ))
}

fn resolve_axis(anchor: u32, reference: AxisReference) -> Option<u32> {
    match reference {
        AxisReference::Absolute(index) => Some(index),
        AxisReference::Relative(offset) => {
            u32::try_from(i64::from(anchor) + i64::from(offset)).ok()
        }
    }
}

fn evaluate_node(
    node: &FormulaNode<FormulaReference>,
    references: &ResolvedCellReferences,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
) -> ScalarValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => value.clone(),
        FormulaNodeKind::Unary { operator, operand } => {
            evaluate_unary(*operator, &evaluate_node(operand, references, read_cell))
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => evaluate_binary(
            *operator,
            &evaluate_node(left, references, read_cell),
            &evaluate_node(right, references, read_cell),
        ),
        FormulaNodeKind::Reference(_) => evaluate_reference(node.id(), references, read_cell),
        FormulaNodeKind::Function { .. } => ScalarValue::Error(SpreadsheetError::Calculation),
    }
}

fn evaluate_reference(
    node_id: FormulaNodeId,
    references: &ResolvedCellReferences,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
) -> ScalarValue {
    match references.target(node_id) {
        Some(ResolvedCellTarget::Cell(address)) => {
            read_cell(address).unwrap_or(ScalarValue::Error(SpreadsheetError::Reference))
        }
        Some(ResolvedCellTarget::Invalid) => ScalarValue::Error(SpreadsheetError::Reference),
        None => ScalarValue::Error(SpreadsheetError::Calculation),
    }
}
