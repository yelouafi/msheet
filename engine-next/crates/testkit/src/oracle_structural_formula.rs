//! Independent formula-reference transformation for structural oracle commands.

use std::collections::BTreeMap;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaArgument, FormulaCellReference, FormulaLookupName,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeKind, FormulaRangeReference,
    FormulaReference, FormulaSheetReference,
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                oracle_insert_cells_down_rectangle(
                    rectangle,
                    context.insertion,
                    context.formula_address,
                )
            },
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                oracle_insert_cells_right_rectangle(
                    rectangle,
                    context.insertion,
                    context.formula_address,
                )
            },
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                oracle_delete_cells_up_rectangle(
                    rectangle,
                    context.deletion,
                    context.formula_address,
                )
            },
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                oracle_delete_cells_left_rectangle(
                    rectangle,
                    context.deletion,
                    context.formula_address,
                )
            },
            |sheet, _| sheet.clone(),
        );
    }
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
        FormulaReference::Range(range) => rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| oracle_move_rectangle(rectangle, context.movement, context.formula_address),
            |sheet, target_sheet| {
                transform_range_move_sheet(
                    sheet,
                    context.transformed_formula_address.sheet_id(),
                    target_sheet,
                )
            },
        ),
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
        FormulaReference::Structured(reference) => {
            Ok(FormulaReference::Structured(reference.clone()))
        }
        FormulaReference::InvalidCell => Ok(FormulaReference::InvalidCell),
        FormulaReference::DeletedCell => Ok(FormulaReference::DeletedCell),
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                Ok(oracle_delete_row_interval(
                    rectangle,
                    context.sheet_id,
                    context.start_row,
                    context.count,
                ))
            },
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                oracle_insert_column_interval(
                    rectangle,
                    context.sheet_id,
                    context.start_column,
                    context.count,
                    context.formula_address,
                )
                .map(Some)
            },
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                Ok(oracle_delete_column_interval(
                    rectangle,
                    context.sheet_id,
                    context.start_column,
                    context.count,
                ))
            },
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return rewrite_oracle_range(
            range,
            context.formula_address,
            context.transformed_formula_address,
            |rectangle| {
                oracle_insert_row_interval(
                    rectangle,
                    context.sheet_id,
                    context.start_row,
                    context.count,
                    context.formula_address,
                )
                .map(Some)
            },
            |sheet, _| sheet.clone(),
        );
    }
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

fn rewrite_oracle_range(
    reference: &FormulaRangeReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    project: impl FnOnce(CellRange) -> Result<Option<CellRange>, PrepareError>,
    project_sheet: impl FnOnce(&FormulaSheetReference, SheetId) -> FormulaSheetReference,
) -> Result<FormulaReference, PrepareError> {
    let Some(sheet_id) = reference_sheet(reference.sheet(), formula_address.sheet_id()) else {
        return Ok(FormulaReference::Range(reference.clone()));
    };
    let Some(first) = decode_oracle_range_endpoint(
        formula_address.coordinate(),
        reference.first_row(),
        reference.first_column(),
    ) else {
        return Ok(oracle_invalid_range_after_owner_move(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let Some(second) = decode_oracle_range_endpoint(
        formula_address.coordinate(),
        reference.second_row(),
        reference.second_column(),
    ) else {
        return Ok(oracle_invalid_range_after_owner_move(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let rectangle = oracle_rectangle(sheet_id, first, second, formula_address)?;
    let Some(projected) = project(rectangle)? else {
        return Ok(FormulaReference::DeletedRange);
    };
    let (first_after, second_after) = oracle_range_endpoints(first, second, projected);
    Ok(FormulaReference::Range(FormulaRangeReference::new(
        project_sheet(reference.sheet(), projected.sheet_id()),
        encode_axis(
            reference.first_row(),
            transformed_formula_address.coordinate().row(),
            first_after.row(),
            formula_address,
        )?,
        encode_axis(
            reference.first_column(),
            transformed_formula_address.coordinate().column(),
            first_after.column(),
            formula_address,
        )?,
        encode_axis(
            reference.second_row(),
            transformed_formula_address.coordinate().row(),
            second_after.row(),
            formula_address,
        )?,
        encode_axis(
            reference.second_column(),
            transformed_formula_address.coordinate().column(),
            second_after.column(),
            formula_address,
        )?,
    )))
}

fn oracle_endpoint_axis(first_is_low: bool, low: u32, high: u32) -> u32 {
    if first_is_low { low } else { high }
}

fn oracle_range_endpoints(
    first: CellCoordinate,
    second: CellCoordinate,
    projected: CellRange,
) -> (CellCoordinate, CellCoordinate) {
    let last = CellCoordinate::new(
        projected.end_exclusive().row() - 1,
        projected.end_exclusive().column() - 1,
    );
    let projected_endpoint = |row_is_low, column_is_low| {
        CellCoordinate::new(
            oracle_endpoint_axis(row_is_low, projected.start().row(), last.row()),
            oracle_endpoint_axis(column_is_low, projected.start().column(), last.column()),
        )
    };
    (
        projected_endpoint(
            first.row() <= second.row(),
            first.column() <= second.column(),
        ),
        projected_endpoint(first.row() > second.row(), first.column() > second.column()),
    )
}

fn oracle_invalid_range_after_owner_move(
    reference: &FormulaRangeReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
) -> FormulaReference {
    if formula_address == transformed_formula_address {
        FormulaReference::Range(reference.clone())
    } else {
        FormulaReference::InvalidRange
    }
}

fn decode_oracle_range_endpoint(
    anchor: CellCoordinate,
    row: AxisReference,
    column: AxisReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), row)?,
        resolve_axis(anchor.column(), column)?,
    ))
}

fn oracle_rectangle(
    sheet_id: SheetId,
    first: CellCoordinate,
    second: CellCoordinate,
    formula_address: CellAddress,
) -> Result<CellRange, PrepareError> {
    let end_row = first
        .row()
        .max(second.row())
        .checked_add(1)
        .ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?;
    let end_column = first
        .column()
        .max(second.column())
        .checked_add(1)
        .ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?;
    CellRange::new(
        sheet_id,
        CellCoordinate::new(
            first.row().min(second.row()),
            first.column().min(second.column()),
        ),
        CellCoordinate::new(end_row, end_column),
    )
    .map_err(|_| PrepareError::StructuralFormulaReferenceOverflow { formula_address })
}

fn oracle_insert_row_interval(
    rectangle: CellRange,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    formula_address: CellAddress,
) -> Result<CellRange, PrepareError> {
    if rectangle.sheet_id() != sheet_id {
        return Ok(rectangle);
    }
    let (start, end) = oracle_insert_span(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        start_row,
        count.get(),
        formula_address,
    )?;
    oracle_rebuild_rectangle(
        rectangle,
        CellCoordinate::new(start, rectangle.start().column()),
        CellCoordinate::new(end, rectangle.end_exclusive().column()),
        formula_address,
    )
}

fn oracle_insert_column_interval(
    rectangle: CellRange,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
    formula_address: CellAddress,
) -> Result<CellRange, PrepareError> {
    if rectangle.sheet_id() != sheet_id {
        return Ok(rectangle);
    }
    let (start, end) = oracle_insert_span(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        start_column,
        count.get(),
        formula_address,
    )?;
    oracle_rebuild_rectangle(
        rectangle,
        CellCoordinate::new(rectangle.start().row(), start),
        CellCoordinate::new(rectangle.end_exclusive().row(), end),
        formula_address,
    )
}

fn oracle_delete_row_interval(
    rectangle: CellRange,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
) -> Option<CellRange> {
    if rectangle.sheet_id() != sheet_id {
        return Some(rectangle);
    }
    let (start, end) = oracle_delete_span(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        start_row,
        count.get(),
    )?;
    CellRange::new(
        rectangle.sheet_id(),
        CellCoordinate::new(start, rectangle.start().column()),
        CellCoordinate::new(end, rectangle.end_exclusive().column()),
    )
    .ok()
}

fn oracle_delete_column_interval(
    rectangle: CellRange,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
) -> Option<CellRange> {
    if rectangle.sheet_id() != sheet_id {
        return Some(rectangle);
    }
    let (start, end) = oracle_delete_span(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        start_column,
        count.get(),
    )?;
    CellRange::new(
        rectangle.sheet_id(),
        CellCoordinate::new(rectangle.start().row(), start),
        CellCoordinate::new(rectangle.end_exclusive().row(), end),
    )
    .ok()
}

fn oracle_insert_cells_down_rectangle(
    rectangle: CellRange,
    insertion: OracleCellsDownInsertion,
    formula_address: CellAddress,
) -> Result<Option<CellRange>, PrepareError> {
    if rectangle.sheet_id() != insertion.sheet_id {
        return Ok(Some(rectangle));
    }
    oracle_require_full_lane(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        insertion.start_column,
        insertion.column_count.get(),
        formula_address,
    )?;
    if oracle_spans_disjoint(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        insertion.start_column,
        insertion.column_count.get(),
    ) {
        return Ok(Some(rectangle));
    }
    let (start, end) = oracle_insert_span(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        insertion.start_row,
        insertion.count.get(),
        formula_address,
    )?;
    oracle_rebuild_rectangle(
        rectangle,
        CellCoordinate::new(start, rectangle.start().column()),
        CellCoordinate::new(end, rectangle.end_exclusive().column()),
        formula_address,
    )
    .map(Some)
}

fn oracle_insert_cells_right_rectangle(
    rectangle: CellRange,
    insertion: OracleCellsRightInsertion,
    formula_address: CellAddress,
) -> Result<Option<CellRange>, PrepareError> {
    if rectangle.sheet_id() != insertion.sheet_id {
        return Ok(Some(rectangle));
    }
    oracle_require_full_lane(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        insertion.start_row,
        insertion.row_count.get(),
        formula_address,
    )?;
    if oracle_spans_disjoint(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        insertion.start_row,
        insertion.row_count.get(),
    ) {
        return Ok(Some(rectangle));
    }
    let (start, end) = oracle_insert_span(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        insertion.start_column,
        insertion.count.get(),
        formula_address,
    )?;
    oracle_rebuild_rectangle(
        rectangle,
        CellCoordinate::new(rectangle.start().row(), start),
        CellCoordinate::new(rectangle.end_exclusive().row(), end),
        formula_address,
    )
    .map(Some)
}

fn oracle_delete_cells_up_rectangle(
    rectangle: CellRange,
    deletion: OracleCellsUpDeletion,
    formula_address: CellAddress,
) -> Result<Option<CellRange>, PrepareError> {
    if rectangle.sheet_id() != deletion.sheet_id {
        return Ok(Some(rectangle));
    }
    oracle_require_full_lane(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        deletion.start_column,
        deletion.column_count.get(),
        formula_address,
    )?;
    if oracle_spans_disjoint(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        deletion.start_column,
        deletion.column_count.get(),
    ) {
        return Ok(Some(rectangle));
    }
    let Some((start, end)) = oracle_delete_span(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        deletion.start_row,
        deletion.count.get(),
    ) else {
        return Ok(None);
    };
    Ok(CellRange::new(
        rectangle.sheet_id(),
        CellCoordinate::new(start, rectangle.start().column()),
        CellCoordinate::new(end, rectangle.end_exclusive().column()),
    )
    .ok())
}

fn oracle_delete_cells_left_rectangle(
    rectangle: CellRange,
    deletion: OracleCellsLeftDeletion,
    formula_address: CellAddress,
) -> Result<Option<CellRange>, PrepareError> {
    if rectangle.sheet_id() != deletion.sheet_id {
        return Ok(Some(rectangle));
    }
    oracle_require_full_lane(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        deletion.start_row,
        deletion.row_count.get(),
        formula_address,
    )?;
    if oracle_spans_disjoint(
        rectangle.start().row(),
        rectangle.end_exclusive().row(),
        deletion.start_row,
        deletion.row_count.get(),
    ) {
        return Ok(Some(rectangle));
    }
    let Some((start, end)) = oracle_delete_span(
        rectangle.start().column(),
        rectangle.end_exclusive().column(),
        deletion.start_column,
        deletion.count.get(),
    ) else {
        return Ok(None);
    };
    Ok(CellRange::new(
        rectangle.sheet_id(),
        CellCoordinate::new(rectangle.start().row(), start),
        CellCoordinate::new(rectangle.end_exclusive().row(), end),
    )
    .ok())
}

fn oracle_move_rectangle(
    rectangle: CellRange,
    movement: OracleRangeMove,
    formula_address: CellAddress,
) -> Result<Option<CellRange>, PrepareError> {
    if oracle_contains_rectangle(movement.source, rectangle) {
        let start = transform_range_move_address(
            CellAddress::new(rectangle.sheet_id(), rectangle.start()),
            movement,
        );
        let old_last = CellCoordinate::new(
            rectangle.end_exclusive().row() - 1,
            rectangle.end_exclusive().column() - 1,
        );
        let end = transform_range_move_address(
            CellAddress::new(rectangle.sheet_id(), old_last),
            movement,
        );
        return oracle_rectangle(
            start.sheet_id(),
            start.coordinate(),
            end.coordinate(),
            formula_address,
        )
        .map(Some);
    }
    if oracle_rectangles_overlap(movement.source, rectangle) {
        return Err(PrepareError::StructuralEditSplitsRangeReference { formula_address });
    }
    if oracle_contains_rectangle(movement.target, rectangle) {
        return Ok(None);
    }
    if oracle_rectangles_overlap(movement.target, rectangle) {
        return Err(PrepareError::StructuralEditSplitsRangeReference { formula_address });
    }
    Ok(Some(rectangle))
}

fn oracle_insert_span(
    start: u32,
    end: u32,
    insertion: u32,
    count: u32,
    formula_address: CellAddress,
) -> Result<(u32, u32), PrepareError> {
    let start = if start >= insertion {
        start.checked_add(count)
    } else {
        Some(start)
    };
    let end = if end > insertion {
        end.checked_add(count)
    } else {
        Some(end)
    };
    Ok((
        start.ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?,
        end.ok_or(PrepareError::StructuralFormulaReferenceOverflow { formula_address })?,
    ))
}

fn oracle_delete_span(start: u32, end: u32, deletion: u32, count: u32) -> Option<(u32, u32)> {
    let collapse = |boundary: u32| boundary - boundary.saturating_sub(deletion).min(count);
    let start = collapse(start);
    let end = collapse(end);
    (start < end).then_some((start, end))
}

fn oracle_require_full_lane(
    range_start: u32,
    range_end: u32,
    lane_start: u32,
    lane_count: u32,
    formula_address: CellAddress,
) -> Result<(), PrepareError> {
    let lane_end = u64::from(lane_start) + u64::from(lane_count);
    let intersects =
        u64::from(range_start) < lane_end && u64::from(lane_start) < u64::from(range_end);
    let covers = lane_start <= range_start && lane_end >= u64::from(range_end);
    if intersects && !covers {
        Err(PrepareError::StructuralEditSplitsRangeReference { formula_address })
    } else {
        Ok(())
    }
}

fn oracle_spans_disjoint(
    range_start: u32,
    range_end: u32,
    lane_start: u32,
    lane_count: u32,
) -> bool {
    let lane_end = u64::from(lane_start) + u64::from(lane_count);
    u64::from(range_end) <= u64::from(lane_start) || u64::from(range_start) >= lane_end
}

fn oracle_rebuild_rectangle(
    rectangle: CellRange,
    start: CellCoordinate,
    end: CellCoordinate,
    formula_address: CellAddress,
) -> Result<CellRange, PrepareError> {
    CellRange::new(rectangle.sheet_id(), start, end)
        .map_err(|_| PrepareError::StructuralFormulaReferenceOverflow { formula_address })
}

fn oracle_contains_rectangle(outer: CellRange, inner: CellRange) -> bool {
    outer.sheet_id() == inner.sheet_id()
        && outer.start().row() <= inner.start().row()
        && outer.start().column() <= inner.start().column()
        && outer.end_exclusive().row() >= inner.end_exclusive().row()
        && outer.end_exclusive().column() >= inner.end_exclusive().column()
}

fn oracle_rectangles_overlap(left: CellRange, right: CellRange) -> bool {
    left.sheet_id() == right.sheet_id()
        && left.start().row() < right.end_exclusive().row()
        && right.start().row() < left.end_exclusive().row()
        && left.start().column() < right.end_exclusive().column()
        && right.start().column() < left.end_exclusive().column()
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
