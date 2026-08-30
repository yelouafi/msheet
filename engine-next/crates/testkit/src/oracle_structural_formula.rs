//! Independent formula-reference transformation for structural oracle commands.

use std::collections::BTreeMap;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaArgument, FormulaCellReference, FormulaLookupName,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeKind, FormulaReference,
    FormulaSheetReference,
};
use msheet_next_semantics::{CellAddress, CellCoordinate, CellRange, DefinedNameId, SheetId};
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

#[derive(Clone, Copy)]
pub(crate) struct OracleCellsLeftDeletion {
    sheet_id: SheetId,
    start_row: u32,
    row_count: NonZeroU32,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
pub(crate) struct OracleRangeMove {
    source: CellRange,
    target: CellRange,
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

impl OracleCellsLeftDeletion {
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

impl OracleRangeMove {
    pub(crate) const fn new(source: CellRange, target: CellRange) -> Self {
        Self { source, target }
    }
}

pub(crate) fn copy_range(
    formula: &Formula,
    contextual_name_renames: &BTreeMap<FormulaLookupName, FormulaLookupName>,
) -> Formula {
    let root = copy_range_node(formula.root(), contextual_name_renames);
    #[allow(
        clippy::expect_used,
        reason = "copy mapping preserves the validated formula's occurrence IDs"
    )]
    Formula::new(formula.ir_version(), formula.semantic_contract(), root)
        .expect("oracle copy mapping preserves formula-tree identity invariants")
}

fn copy_range_node(
    node: &FormulaNode<FormulaReference>,
    contextual_name_renames: &BTreeMap<FormulaLookupName, FormulaLookupName>,
) -> FormulaNode<FormulaReference> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(copy_range_node(operand, contextual_name_renames)),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(copy_range_node(left, contextual_name_renames)),
            right: Box::new(copy_range_node(right, contextual_name_renames)),
        },
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => FormulaNodeKind::Function {
            function_id: *function_id,
            arguments: arguments
                .iter()
                .map(|argument| match argument {
                    FormulaArgument::Omitted => FormulaArgument::Omitted,
                    FormulaArgument::Expression(expression) => FormulaArgument::Expression(
                        Box::new(copy_range_node(expression, contextual_name_renames)),
                    ),
                })
                .collect(),
        },
        FormulaNodeKind::Reference(FormulaReference::Name(FormulaNameReference::Contextual(
            lookup,
        ))) => {
            FormulaNodeKind::Reference(FormulaReference::Name(FormulaNameReference::Contextual(
                contextual_name_renames
                    .get(lookup)
                    .cloned()
                    .unwrap_or_else(|| lookup.clone()),
            )))
        }
        FormulaNodeKind::Reference(reference) => FormulaNodeKind::Reference(reference.clone()),
    };
    FormulaNode::new(node.id(), kind)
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

pub(crate) fn delete_cells_left(
    formula: &Formula,
    formula_address: CellAddress,
    deletion: OracleCellsLeftDeletion,
) -> Result<Option<Formula>, PrepareError> {
    let Some(transformed_formula_address) = transform_cells_left_address(formula_address, deletion)
    else {
        return Ok(None);
    };
    let context = CellsLeftDeletionContext {
        formula_address,
        transformed_formula_address,
        deletion,
    };
    let root = transform_cells_left_node(formula.root(), &context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(Some(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    ))
}

pub(crate) fn move_range(
    formula: &Formula,
    formula_address: CellAddress,
    movement: OracleRangeMove,
    resolve_contextual_name: &mut impl FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
) -> Result<Formula, PrepareError> {
    let transformed_formula_address = transform_range_move_address(formula_address, movement);
    let mut context = RangeMoveContext {
        formula_address,
        transformed_formula_address,
        movement,
        resolve_contextual_name,
    };
    let root = transform_range_move_node(formula.root(), &mut context)?;
    #[allow(
        clippy::expect_used,
        reason = "structural mapping preserves the validated formula's occurrence IDs"
    )]
    Ok(
        Formula::new(formula.ir_version(), formula.semantic_contract(), root)
            .expect("oracle structural mapping preserves formula-tree identity invariants"),
    )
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
struct CellsLeftDeletionContext {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    deletion: OracleCellsLeftDeletion,
}

struct RangeMoveContext<'a, Resolver> {
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    movement: OracleRangeMove,
    resolve_contextual_name: &'a mut Resolver,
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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

fn transform_cells_left_node(
    node: &FormulaNode<FormulaReference>,
    context: &CellsLeftDeletionContext,
) -> Result<FormulaNode<FormulaReference>, PrepareError> {
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_cells_left_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_cells_left_node(left, context)?),
            right: Box::new(transform_cells_left_node(right, context)?),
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
                        Box::new(transform_cells_left_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_cells_left_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_cells_left_reference(
    reference: &FormulaReference,
    context: &CellsLeftDeletionContext,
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let Some(transformed_target) = transform_cells_left_address(target, context.deletion) else {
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

fn transform_cells_left_address(
    address: CellAddress,
    deletion: OracleCellsLeftDeletion,
) -> Option<CellAddress> {
    let row = address.coordinate().row();
    let in_lane = row >= deletion.start_row
        && u64::from(row) < u64::from(deletion.start_row) + u64::from(deletion.row_count.get());
    if address.sheet_id() != deletion.sheet_id
        || address.coordinate().column() < deletion.start_column
        || !in_lane
    {
        return Some(address);
    }
    let offset = address.coordinate().column() - deletion.start_column;
    if offset < deletion.count.get() {
        return None;
    }
    Some(CellAddress::new(
        deletion.sheet_id,
        CellCoordinate::new(row, address.coordinate().column() - deletion.count.get()),
    ))
}

fn transform_range_move_node<Resolver>(
    node: &FormulaNode<FormulaReference>,
    context: &mut RangeMoveContext<'_, Resolver>,
) -> Result<FormulaNode<FormulaReference>, PrepareError>
where
    Resolver: FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
{
    let kind = match node.kind() {
        FormulaNodeKind::Scalar(value) => FormulaNodeKind::Scalar(value.clone()),
        FormulaNodeKind::Unary { operator, operand } => FormulaNodeKind::Unary {
            operator: *operator,
            operand: Box::new(transform_range_move_node(operand, context)?),
        },
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => FormulaNodeKind::Binary {
            operator: *operator,
            left: Box::new(transform_range_move_node(left, context)?),
            right: Box::new(transform_range_move_node(right, context)?),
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
                        Box::new(transform_range_move_node(expression, context)?),
                    )),
                })
                .collect::<Result<Vec<_>, PrepareError>>()?,
        },
        FormulaNodeKind::Reference(reference) => {
            FormulaNodeKind::Reference(transform_range_move_reference(reference, context)?)
        }
    };
    Ok(FormulaNode::new(node.id(), kind))
}

fn transform_range_move_reference<Resolver>(
    reference: &FormulaReference,
    context: &mut RangeMoveContext<'_, Resolver>,
) -> Result<FormulaReference, PrepareError>
where
    Resolver: FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
{
    match reference {
        FormulaReference::Cell(cell) => {
            let Some(target_sheet) =
                reference_sheet(cell.sheet(), context.formula_address.sheet_id())
            else {
                return Ok(reference.clone());
            };
            let Some(target_coordinate) =
                resolve_coordinate(context.formula_address.coordinate(), cell)
            else {
                return Ok(preserve_invalid_cell_after_relocation(
                    reference,
                    context.formula_address,
                    context.transformed_formula_address,
                ));
            };
            let Some(transformed_target) = transform_range_move_target_address(
                CellAddress::new(target_sheet, target_coordinate),
                context.movement,
            ) else {
                return Ok(FormulaReference::DeletedCell);
            };
            Ok(FormulaReference::Cell(FormulaCellReference::new(
                transform_range_move_sheet(
                    cell.sheet(),
                    context.transformed_formula_address.sheet_id(),
                    transformed_target.sheet_id(),
                ),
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
        FormulaReference::Name(name) => Ok(FormulaReference::Name(transform_range_move_name(
            name,
            context.formula_address,
            context.transformed_formula_address,
            context.resolve_contextual_name,
        ))),
        FormulaReference::InvalidCell => Ok(FormulaReference::InvalidCell),
        FormulaReference::DeletedCell => Ok(FormulaReference::DeletedCell),
        FormulaReference::Range(_) => Ok(reference.clone()),
        FormulaReference::InvalidRange => Ok(FormulaReference::InvalidRange),
        FormulaReference::DeletedRange => Ok(FormulaReference::DeletedRange),
    }
}

fn transform_range_move_sheet(
    original: &FormulaSheetReference,
    transformed_formula_sheet: SheetId,
    transformed_target_sheet: SheetId,
) -> FormulaSheetReference {
    match original {
        FormulaSheetReference::Current if transformed_formula_sheet == transformed_target_sheet => {
            FormulaSheetReference::Current
        }
        FormulaSheetReference::Current | FormulaSheetReference::Sheet(_) => {
            FormulaSheetReference::Sheet(transformed_target_sheet)
        }
        FormulaSheetReference::Broken => FormulaSheetReference::Broken,
    }
}

fn transform_range_move_name(
    reference: &FormulaNameReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    resolve_contextual_name: &mut impl FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
) -> FormulaNameReference {
    if formula_address.sheet_id() == transformed_formula_address.sheet_id() {
        return reference.clone();
    }
    match reference {
        FormulaNameReference::Contextual(name) => {
            resolve_contextual_name(formula_address.sheet_id(), name).map_or_else(
                || FormulaNameReference::Unresolved {
                    scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(
                        formula_address.sheet_id(),
                    )),
                    name: name.clone(),
                },
                FormulaNameReference::Explicit,
            )
        }
        FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Current),
            name,
        } => FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(
                formula_address.sheet_id(),
            )),
            name: name.clone(),
        },
        FormulaNameReference::Explicit(_) | FormulaNameReference::Unresolved { .. } => {
            reference.clone()
        }
    }
}

fn transform_range_move_address(address: CellAddress, movement: OracleRangeMove) -> CellAddress {
    if !range_contains(movement.source, address) {
        return address;
    }
    let row_offset = address.coordinate().row() - movement.source.start().row();
    let column_offset = address.coordinate().column() - movement.source.start().column();
    CellAddress::new(
        movement.target.sheet_id(),
        CellCoordinate::new(
            movement.target.start().row() + row_offset,
            movement.target.start().column() + column_offset,
        ),
    )
}

fn transform_range_move_target_address(
    address: CellAddress,
    movement: OracleRangeMove,
) -> Option<CellAddress> {
    if range_contains(movement.source, address) {
        return Some(transform_range_move_address(address, movement));
    }
    if range_contains(movement.target, address) {
        return None;
    }
    Some(address)
}

fn range_contains(range: CellRange, address: CellAddress) -> bool {
    address.sheet_id() == range.sheet_id()
        && address.coordinate().row() >= range.start().row()
        && address.coordinate().row() < range.end_exclusive().row()
        && address.coordinate().column() >= range.start().column()
        && address.coordinate().column() < range.end_exclusive().column()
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            context.formula_address,
            context.transformed_formula_address,
        ));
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

fn preserve_invalid_cell_after_relocation(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
) -> FormulaReference {
    if formula_address == transformed_formula_address {
        reference.clone()
    } else {
        FormulaReference::InvalidCell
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
