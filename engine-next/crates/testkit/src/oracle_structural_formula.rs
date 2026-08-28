//! Independent formula-reference transformation for structural oracle commands.

use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaArgument, FormulaCellReference, FormulaNode, FormulaNodeKind,
    FormulaReference, FormulaSheetReference,
};
use msheet_next_semantics::{CellAddress, CellCoordinate, SheetId};
use msheet_next_workbook::PrepareError;

pub(crate) fn insert_rows(
    formula: &Formula,
    formula_address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
) -> Result<Formula, PrepareError> {
    let transformed_formula_address =
        transform_address(formula_address, sheet_id, start_row, count, formula_address)?;
    let context = RowInsertionContext {
        formula_address,
        transformed_formula_address,
        sheet_id,
        start_row,
        count,
    };
    let root = transform_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    )
}

#[derive(Clone, Copy)]
struct RowInsertionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

fn transform_node(
    node: &FormulaNode<FormulaReference>,
    context: &RowInsertionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_node(left, context)?),
            right: Box::new(transform_node(right, context)?),
        },
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => FormulaNodeKind::Function {
            function_id: *function_id,
            arguments: arguments
                .iter()
                .map(|argument| match argument {
                    FormulaArgument::Omitted => Ok(FormulaArgument::Omitted),
                    FormulaArgument::Expression(expression) => Ok(FormulaArgument::Expression(
                        Box::new(transform_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_reference(
    reference: &FormulaReference,
    context: &RowInsertionContext,
) -> Result<FormulaReference, PrepareError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), context.formula_address.sheet_id())
    else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_coordinate(context.formula_address.coordinate(), cell)
    else {
        return Ok(reference.clone());
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let transformed_target = transform_address(
        target,
        context.sheet_id,
        context.start_row,
        context.count,
        context.formula_address,
    )?;
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            context.transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
            context.formula_address,
        )?,
        encode_axis(
            cell.column(),
            context.transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
            context.formula_address,
        )?,
    )))
}

fn transform_address(
    address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    formula_address: CellAddress,
) -> Result<CellAddress, PrepareError> {
    if address.sheet_id() != sheet_id || address.coordinate().row() < start_row {
        return Ok(address);
    }
    let row = address
        .coordinate()
        .row()
        .checked_add(count.get())
        .ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?;
    Ok(CellAddress::new(
        sheet_id,
        CellCoordinate::new(row, address.coordinate().column()),
    ))
}

fn reference_sheet(reference: &FormulaSheetReference, current: SheetId) -> Option<SheetId> {
    match reference {
        FormulaSheetReference::Current => Some(current),
        FormulaSheetReference::Sheet(sheet_id) => Some(*sheet_id),
        FormulaSheetReference::Broken => None,
    }
}

fn resolve_coordinate(
    anchor: CellCoordinate,
    reference: &FormulaCellReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), reference.row())?,
        resolve_axis(anchor.column(), reference.column())?,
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

fn encode_axis(
    original: AxisReference,
    transformed_anchor: u32,
    transformed_target: u32,
    formula_address: CellAddress,
) -> Result<AxisReference, PrepareError> {
    match original {
        AxisReference::Absolute(_) => Ok(AxisReference::Absolute(transformed_target)),
        AxisReference::Relative(_) => {
            let offset = i64::from(transformed_target) - i64::from(transformed_anchor);
            Ok(AxisReference::Relative(i32::try_from(offset).map_err(
                |_| PrepareError::StructuralFormulaReferenceOverflow { formula_address },
            )?))
        }
    }
}
