//! Independent formula-reference transformation for structural oracle commands.

use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaArgument, FormulaCellReference, FormulaNode, FormulaNodeKind,
    FormulaReference, FormulaSheetReference,
};
use msheet_next_semantics::{CellAddress, CellCoordinate, SheetId};
use msheet_next_workbook::PrepareError;

#[derive(Clone, Copy)]
pub(crate) struct OracleCellsDownInsertion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    start_column: u32,
    column_count: NonZeroU32,
}

#[derive(Clone, Copy)]
pub(crate) struct OracleCellsRightInsertion {
    sheet_id: SheetId,
    start_row: u32,
    row_count: NonZeroU32,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
pub(crate) struct OracleCellsUpDeletion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    start_column: u32,
    column_count: NonZeroU32,
}

impl OracleCellsDownInsertion {
    pub(crate) const fn new(
        sheet_id: SheetId,
        start_row: u32,
        count: NonZeroU32,
        start_column: u32,
        column_count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            count,
            start_column,
            column_count,
        }
    }
}

impl OracleCellsRightInsertion {
    pub(crate) const fn new(
        sheet_id: SheetId,
        start_row: u32,
        row_count: NonZeroU32,
        start_column: u32,
        count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            row_count,
            start_column,
            count,
        }
    }
}

impl OracleCellsUpDeletion {
    pub(crate) const fn new(
        sheet_id: SheetId,
        start_row: u32,
        count: NonZeroU32,
        start_column: u32,
        column_count: NonZeroU32,
    ) -> Self {
        Self {
            sheet_id,
            start_row,
            count,
            start_column,
            column_count,
        }
    }
}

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

pub(crate) fn insert_cells_down(
    formula: &Formula,
    formula_address: CellAddress,
    insertion: OracleCellsDownInsertion,
) -> Result<Formula, PrepareError> {
    let transformed_formula_address =
        transform_cells_down_address(formula_address, insertion, formula_address)?;
    let context = CellsDownInsertionContext {
        formula_address,
        transformed_formula_address,
        insertion,
    };
    let root = transform_cells_down_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    )
}

pub(crate) fn insert_cells_right(
    formula: &Formula,
    formula_address: CellAddress,
    insertion: OracleCellsRightInsertion,
) -> Result<Formula, PrepareError> {
    let transformed_formula_address =
        transform_cells_right_address(formula_address, insertion, formula_address)?;
    let context = CellsRightInsertionContext {
        formula_address,
        transformed_formula_address,
        insertion,
    };
    let root = transform_cells_right_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    )
}

pub(crate) fn delete_cells_up(
    formula: &Formula,
    formula_address: CellAddress,
    deletion: OracleCellsUpDeletion,
) -> Result<Option<Formula>, PrepareError> {
    let Some(transformed_formula_address) = transform_cells_up_address(formula_address, deletion)
    else {
        return Ok(None);
    };
    let context = CellsUpDeletionContext {
        formula_address,
        transformed_formula_address,
        deletion,
    };
    let root = transform_cells_up_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(Some(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    ))
}

pub(crate) fn insert_columns(
    formula: &Formula,
    formula_address: CellAddress,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
) -> Result<Formula, PrepareError> {
    let transformed_formula_address = transform_column_address(
        formula_address,
        sheet_id,
        start_column,
        count,
        formula_address,
    )?;
    let context = ColumnInsertionContext {
        formula_address,
        transformed_formula_address,
        sheet_id,
        start_column,
        count,
    };
    let root = transform_column_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    )
}

pub(crate) fn delete_columns(
    formula: &Formula,
    formula_address: CellAddress,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
) -> Result<Option<Formula>, PrepareError> {
    let Some(transformed_formula_address) =
        transform_deleted_column_address(formula_address, sheet_id, start_column, count)
    else {
        return Ok(None);
    };
    let context = ColumnDeletionContext {
        formula_address,
        transformed_formula_address,
        sheet_id,
        start_column,
        count,
    };
    let root = transform_deleted_column_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(Some(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    ))
}

pub(crate) fn delete_rows(
    formula: &Formula,
    formula_address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
) -> Result<Option<Formula>, PrepareError> {
    let Some(transformed_formula_address) =
        transform_deleted_address(formula_address, sheet_id, start_row, count)
    else {
        return Ok(None);
    };
    let context = RowDeletionContext {
        formula_address,
        transformed_formula_address,
        sheet_id,
        start_row,
        count,
    };
    let root = transform_deleted_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(Some(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    ))
}

#[derive(Clone, Copy)]
struct RowInsertionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct CellsDownInsertionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: OracleCellsDownInsertion,
}

#[derive(Clone, Copy)]
struct CellsRightInsertionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: OracleCellsRightInsertion,
}

#[derive(Clone, Copy)]
struct CellsUpDeletionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    deletion: OracleCellsUpDeletion,
}

#[derive(Clone, Copy)]
struct ColumnInsertionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct ColumnDeletionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct RowDeletionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

fn transform_cells_down_node(
    node: &FormulaNode<FormulaReference>,
    context: &CellsDownInsertionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_cells_down_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_cells_down_node(left, context)?),
            right: Box::new(transform_cells_down_node(right, context)?),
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
                        Box::new(transform_cells_down_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_cells_down_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_cells_down_reference(
    reference: &FormulaReference,
    context: &CellsDownInsertionContext,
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
    let transformed_target =
        transform_cells_down_address(target, context.insertion, context.formula_address)?;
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

fn transform_cells_down_address(
    address: CellAddress,
    insertion: OracleCellsDownInsertion,
    formula_address: CellAddress,
) -> Result<CellAddress, PrepareError> {
    let column = address.coordinate().column();
    let in_lane = column >= insertion.start_column
        && u64::from(column)
            < u64::from(insertion.start_column) + u64::from(insertion.column_count.get());
    if address.sheet_id() != insertion.sheet_id
        || address.coordinate().row() < insertion.start_row
        || !in_lane
    {
        return Ok(address);
    }
    let row = address
        .coordinate()
        .row()
        .checked_add(insertion.count.get())
        .ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?;
    Ok(CellAddress::new(
        insertion.sheet_id,
        CellCoordinate::new(row, column),
    ))
}

fn transform_cells_right_node(
    node: &FormulaNode<FormulaReference>,
    context: &CellsRightInsertionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_cells_right_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_cells_right_node(left, context)?),
            right: Box::new(transform_cells_right_node(right, context)?),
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
                        Box::new(transform_cells_right_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_cells_right_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_cells_right_reference(
    reference: &FormulaReference,
    context: &CellsRightInsertionContext,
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
    let transformed_target =
        transform_cells_right_address(target, context.insertion, context.formula_address)?;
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

fn transform_cells_right_address(
    address: CellAddress,
    insertion: OracleCellsRightInsertion,
    formula_address: CellAddress,
) -> Result<CellAddress, PrepareError> {
    let row = address.coordinate().row();
    let in_lane = row >= insertion.start_row
        && u64::from(row) < u64::from(insertion.start_row) + u64::from(insertion.row_count.get());
    if address.sheet_id() != insertion.sheet_id
        || address.coordinate().column() < insertion.start_column
        || !in_lane
    {
        return Ok(address);
    }
    let column = address
        .coordinate()
        .column()
        .checked_add(insertion.count.get())
        .ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?;
    Ok(CellAddress::new(
        insertion.sheet_id,
        CellCoordinate::new(row, column),
    ))
}

fn transform_cells_up_node(
    node: &FormulaNode<FormulaReference>,
    context: &CellsUpDeletionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_cells_up_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_cells_up_node(left, context)?),
            right: Box::new(transform_cells_up_node(right, context)?),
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
                        Box::new(transform_cells_up_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_cells_up_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_cells_up_reference(
    reference: &FormulaReference,
    context: &CellsUpDeletionContext,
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
    let Some(transformed_target) = transform_cells_up_address(target, context.deletion) else {
        return Ok(FormulaReference::DeletedCell);
    };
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

fn transform_cells_up_address(
    address: CellAddress,
    deletion: OracleCellsUpDeletion,
) -> Option<CellAddress> {
    let column = address.coordinate().column();
    let in_lane = column >= deletion.start_column
        && u64::from(column)
            < u64::from(deletion.start_column) + u64::from(deletion.column_count.get());
    if address.sheet_id() != deletion.sheet_id
        || address.coordinate().row() < deletion.start_row
        || !in_lane
    {
        return Some(address);
    }
    let offset = address.coordinate().row() - deletion.start_row;
    if offset < deletion.count.get() {
        return None;
    }
    Some(CellAddress::new(
        deletion.sheet_id,
        CellCoordinate::new(address.coordinate().row() - deletion.count.get(), column),
    ))
}

fn transform_deleted_node(
    node: &FormulaNode<FormulaReference>,
    context: &RowDeletionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_deleted_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_deleted_node(left, context)?),
            right: Box::new(transform_deleted_node(right, context)?),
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
                        Box::new(transform_deleted_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_deleted_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_deleted_reference(
    reference: &FormulaReference,
    context: &RowDeletionContext,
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
    let Some(transformed_target) =
        transform_deleted_address(target, context.sheet_id, context.start_row, context.count)
    else {
        return Ok(FormulaReference::DeletedCell);
    };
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

fn transform_deleted_address(
    address: CellAddress,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
) -> Option<CellAddress> {
    if address.sheet_id() != sheet_id || address.coordinate().row() < start_row {
        return Some(address);
    }
    let offset = address.coordinate().row() - start_row;
    if offset < count.get() {
        return None;
    }
    Some(CellAddress::new(
        sheet_id,
        CellCoordinate::new(
            address.coordinate().row() - count.get(),
            address.coordinate().column(),
        ),
    ))
}

fn transform_column_node(
    node: &FormulaNode<FormulaReference>,
    context: &ColumnInsertionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_column_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_column_node(left, context)?),
            right: Box::new(transform_column_node(right, context)?),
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
                        Box::new(transform_column_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_column_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_column_reference(
    reference: &FormulaReference,
    context: &ColumnInsertionContext,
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
    let transformed_target = transform_column_address(
        target,
        context.sheet_id,
        context.start_column,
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

fn transform_column_address(
    address: CellAddress,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
    formula_address: CellAddress,
) -> Result<CellAddress, PrepareError> {
    if address.sheet_id() != sheet_id || address.coordinate().column() < start_column {
        return Ok(address);
    }
    let column = address
        .coordinate()
        .column()
        .checked_add(count.get())
        .ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?;
    Ok(CellAddress::new(
        sheet_id,
        CellCoordinate::new(address.coordinate().row(), column),
    ))
}

fn transform_deleted_column_node(
    node: &FormulaNode<FormulaReference>,
    context: &ColumnDeletionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_deleted_column_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_deleted_column_node(left, context)?),
            right: Box::new(transform_deleted_column_node(right, context)?),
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
                        Box::new(transform_deleted_column_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_deleted_column_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_deleted_column_reference(
    reference: &FormulaReference,
    context: &ColumnDeletionContext,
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
    let Some(transformed_target) = transform_deleted_column_address(
        target,
        context.sheet_id,
        context.start_column,
        context.count,
    ) else {
        return Ok(FormulaReference::DeletedCell);
    };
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

fn transform_deleted_column_address(
    address: CellAddress,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
) -> Option<CellAddress> {
    if address.sheet_id() != sheet_id || address.coordinate().column() < start_column {
        return Some(address);
    }
    let offset = address.coordinate().column() - start_column;
    if offset < count.get() {
        return None;
    }
    Some(CellAddress::new(
        sheet_id,
        CellCoordinate::new(
            address.coordinate().row(),
            address.coordinate().column() - count.get(),
        ),
    ))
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
