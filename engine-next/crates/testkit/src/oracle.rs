//! Deliberately simple eager workbook reference implementation.

use std::collections::{BTreeMap, BTreeSet};
use std::num::NonZeroU32;

use msheet_next_formula::{
    Formula, FormulaArgument, FormulaLookupName, FormulaNameReference, FormulaNodeKind,
    FormulaReference, ParsedFormula,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DefinedNameId, ScalarValue, SheetId,
};
use msheet_next_workbook::{
    CellContent, CommandResult, DefinedName, DefinedNameName, DefinedNameScope, DefinedNameTarget,
    EngineCreationError, PrepareError, RangeCopyCreatedName, RangeCopyNameConflictResolution,
    SheetName, WorkbookCommand, Worksheet,
};

use crate::oracle_calculation::recalculate;
use crate::oracle_cell::OracleCellContent;
use crate::oracle_formula::bind_formula;
use crate::oracle_structural_formula::{
    OracleCellsDownInsertion as OracleFormulaCellsDownInsertion,
    OracleCellsLeftDeletion as OracleFormulaCellsLeftDeletion,
    OracleCellsRightInsertion as OracleFormulaCellsRightInsertion,
    OracleCellsUpDeletion as OracleFormulaCellsUpDeletion,
    OracleRangeMove as OracleFormulaRangeMove, copy_range as copy_formula_for_range_copy,
    delete_cells_left as transform_formula_for_delete_cells_left,
    delete_cells_up as transform_formula_for_delete_cells_up,
    delete_columns as transform_formula_for_delete_columns,
    delete_rows as transform_formula_for_delete_rows,
    insert_cells_down as transform_formula_for_insert_cells_down,
    insert_cells_right as transform_formula_for_insert_cells_right,
    insert_columns as transform_formula_for_insert_columns,
    insert_rows as transform_formula_for_insert_rows,
    move_range as transform_formula_for_move_range,
};

/// Eager reference model for validating worksheet, literal, and formula commands.
#[derive(Clone, Debug)]
pub struct EagerWorkbookOracle {
    sheets: Vec<Worksheet>,
    cells: BTreeMap<CellAddress, OracleCellContent>,
    defined_names: Vec<DefinedName>,
    calculated: BTreeMap<CellAddress, ScalarValue>,
    precedents: BTreeMap<CellAddress, Vec<CellAddress>>,
    dependents: BTreeMap<CellAddress, Vec<CellAddress>>,
    next_sheet_token: Option<u128>,
    next_defined_name_token: Option<u128>,
}

#[derive(Clone, Copy)]
struct OracleRowInsertion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleCellsDownInsertion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    start_column: u32,
    column_count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleCellsRightInsertion {
    sheet_id: SheetId,
    start_row: u32,
    row_count: NonZeroU32,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleCellsUpDeletion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    start_column: u32,
    column_count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleCellsLeftDeletion {
    sheet_id: SheetId,
    start_row: u32,
    row_count: NonZeroU32,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleRangeMove {
    source: CellRange,
    target: CellRange,
}

#[derive(Clone, Copy)]
struct OracleRangeCopy {
    source: CellRange,
    target: CellRange,
}

struct OraclePlannedRangeCopyName {
    source_name_id: DefinedNameId,
    name: DefinedNameName,
    scope: DefinedNameScope,
    target: DefinedNameTarget,
}

struct OracleRangeCopyNamePlan {
    definitions: Vec<OraclePlannedRangeCopyName>,
    renames: BTreeMap<FormulaLookupName, FormulaLookupName>,
}

#[derive(Clone, Copy)]
struct OracleColumnInsertion {
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleColumnDeletion {
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
}

#[derive(Clone, Copy)]
struct OracleRowDeletion {
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
}

impl EagerWorkbookOracle {
    /// Constructs the oracle from one required initial worksheet.
    ///
    /// # Errors
    ///
    /// Returns [`EngineCreationError::SheetIdentityExhausted`] when the
    /// initial identity leaves no token for a later addition.
    pub fn new(initial_sheet: Worksheet) -> Result<Self, EngineCreationError> {
        let next_sheet_token = initial_sheet
            .id()
            .token()
            .checked_add(1)
            .ok_or(EngineCreationError::SheetIdentityExhausted)?;
        Ok(Self {
            sheets: vec![initial_sheet],
            cells: BTreeMap::new(),
            defined_names: Vec::new(),
            calculated: BTreeMap::new(),
            precedents: BTreeMap::new(),
            dependents: BTreeMap::new(),
            next_sheet_token: Some(next_sheet_token),
            next_defined_name_token: Some(1),
        })
    }

    /// Applies one command eagerly and atomically.
    ///
    /// # Errors
    ///
    /// Returns the same semantic precondition categories as the production
    /// command boundary. The oracle remains unchanged on failure.
    pub fn apply(
        &mut self,
        command: WorkbookCommand,
        epoch: &CalculationEpoch,
    ) -> Result<CommandResult, PrepareError> {
        let command = validate_command_boundary(command)?;
        let mut candidate = self.clone();
        let result = candidate.apply_to_candidate(command)?;
        candidate.recalculate(epoch);
        *self = candidate;
        Ok(result)
    }

    /// Returns the current ordered worksheet snapshot.
    #[must_use]
    pub fn sheets(&self) -> &[Worksheet] {
        &self.sheets
    }

    /// Returns the authored literal at an address, or `None` for no canonical
    /// content entry.
    #[must_use]
    pub fn cell(&self, address: CellAddress) -> Option<&ScalarValue> {
        self.content(address)
            .and_then(OracleCellContent::as_literal)
    }

    /// Returns authored canonical content at an address.
    #[must_use]
    pub fn content(&self, address: CellAddress) -> Option<&OracleCellContent> {
        self.cells.get(&address)
    }

    /// Compares independently stored oracle content with a production cell view.
    #[must_use]
    pub fn content_matches(&self, address: CellAddress, actual: Option<&CellContent>) -> bool {
        match (self.content(address), actual) {
            (None, None) => true,
            (Some(expected), Some(actual)) => expected == actual,
            (None, Some(_)) | (Some(_), None) => false,
        }
    }

    /// Returns all authored cell content in deterministic address order.
    #[must_use]
    pub const fn cells(&self) -> &BTreeMap<CellAddress, OracleCellContent> {
        &self.cells
    }

    /// Returns defined names in stable creation order.
    #[must_use]
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.defined_names
    }

    /// Returns the current eager calculated value at an address.
    #[must_use]
    pub fn calculated_value(&self, address: CellAddress) -> Option<&ScalarValue> {
        self.calculated.get(&address)
    }

    /// Returns exact semantic precedents rebuilt independently for the current
    /// oracle state.
    #[must_use]
    pub fn precedents(&self, address: CellAddress) -> &[CellAddress] {
        self.precedents.get(&address).map_or(&[], Vec::as_slice)
    }

    /// Returns exact semantic dependents rebuilt independently for the current
    /// oracle state.
    #[must_use]
    pub fn dependents(&self, address: CellAddress) -> &[CellAddress] {
        self.dependents.get(&address).map_or(&[], Vec::as_slice)
    }

    #[allow(
        clippy::too_many_lines,
        reason = "one exhaustive oracle dispatch mirrors the public command vocabulary without sharing production routing"
    )]
    fn apply_to_candidate(
        &mut self,
        command: WorkbookCommand,
    ) -> Result<CommandResult, PrepareError> {
        match command {
            WorkbookCommand::SetCellLiteral { address, value } => {
                self.set_cell_literal(address, value)
            }
            WorkbookCommand::SetCellFormula { address, formula } => {
                self.set_cell_formula(address, &formula)
            }
            WorkbookCommand::ClearCell { address } => self.clear_cell(address),
            WorkbookCommand::DefineName {
                name,
                scope,
                target,
            } => self.define_name(name, scope, target),
            WorkbookCommand::RenameDefinedName { name_id, name } => {
                self.rename_defined_name(name_id, name)
            }
            WorkbookCommand::DeleteDefinedName { name_id } => self.delete_defined_name(name_id),
            WorkbookCommand::AddSheet { name } => self.add_sheet(name),
            WorkbookCommand::RenameSheet { sheet_id, name } => self.rename_sheet(sheet_id, name),
            WorkbookCommand::DeleteSheet { sheet_id } => self.delete_sheet(sheet_id),
            WorkbookCommand::InsertRows {
                sheet_id,
                start_row,
                count,
            } => self.insert_rows(sheet_id, start_row, count),
            WorkbookCommand::InsertCellsDown {
                sheet_id,
                start_row,
                count,
                start_column,
                column_count,
            } => self.insert_cells_down(OracleCellsDownInsertion {
                sheet_id,
                start_row,
                count,
                start_column,
                column_count,
            }),
            WorkbookCommand::InsertCellsRight {
                sheet_id,
                start_row,
                row_count,
                start_column,
                count,
            } => self.insert_cells_right(OracleCellsRightInsertion {
                sheet_id,
                start_row,
                row_count,
                start_column,
                count,
            }),
            WorkbookCommand::DeleteCellsUp {
                sheet_id,
                start_row,
                count,
                start_column,
                column_count,
            } => self.delete_cells_up(OracleCellsUpDeletion {
                sheet_id,
                start_row,
                count,
                start_column,
                column_count,
            }),
            WorkbookCommand::DeleteCellsLeft {
                sheet_id,
                start_row,
                row_count,
                start_column,
                count,
            } => self.delete_cells_left(OracleCellsLeftDeletion {
                sheet_id,
                start_row,
                row_count,
                start_column,
                count,
            }),
            WorkbookCommand::MoveRange {
                source,
                target_start,
            } => self.move_range(source, target_start),
            WorkbookCommand::CopyRange {
                source,
                target_start,
                name_conflict_resolutions,
            } => self.copy_range(source, target_start, name_conflict_resolutions),
            WorkbookCommand::InsertColumns {
                sheet_id,
                start_column,
                count,
            } => self.insert_columns(sheet_id, start_column, count),
            WorkbookCommand::DeleteColumns {
                sheet_id,
                start_column,
                count,
            } => self.delete_columns(sheet_id, start_column, count),
            WorkbookCommand::DeleteRows {
                sheet_id,
                start_row,
                count,
            } => self.delete_rows(sheet_id, start_row, count),
            WorkbookCommand::Recalculate => Ok(CommandResult::Recalculated),
            WorkbookCommand::Batch { commands } => self.apply_batch(commands),
        }
    }

    fn set_cell_literal(
        &mut self,
        address: CellAddress,
        value: ScalarValue,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        self.cells
            .insert(address, OracleCellContent::Literal(value));
        Ok(CommandResult::CellLiteralSet { address })
    }

    fn set_cell_formula(
        &mut self,
        address: CellAddress,
        formula: &ParsedFormula,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        let formula = bind_formula(formula, address, &self.sheets, &self.defined_names)?;
        self.cells
            .insert(address, OracleCellContent::Formula { formula });
        Ok(CommandResult::CellFormulaSet { address })
    }

    fn clear_cell(&mut self, address: CellAddress) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        self.cells.remove(&address);
        Ok(CommandResult::CellCleared { address })
    }

    fn define_name(
        &mut self,
        name: DefinedNameName,
        scope: DefinedNameScope,
        target: CellAddress,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_scope_exists(scope)?;
        self.ensure_sheet_exists(target.sheet_id())?;
        self.ensure_unique_defined_name(&name, scope, None)?;
        let token = self
            .next_defined_name_token
            .ok_or(PrepareError::DefinedNameIdentityExhausted)?;
        let name_id =
            DefinedNameId::new(token).map_err(|_| PrepareError::DefinedNameIdentityExhausted)?;
        self.next_defined_name_token = token.checked_add(1);
        self.defined_names
            .push(DefinedName::new(name_id, name, scope, target));
        Ok(CommandResult::NameDefined { name_id })
    }

    fn rename_defined_name(
        &mut self,
        name_id: DefinedNameId,
        name: DefinedNameName,
    ) -> Result<CommandResult, PrepareError> {
        let scope = self
            .defined_names
            .iter()
            .find(|definition| definition.id() == name_id)
            .ok_or(PrepareError::UnknownDefinedName(name_id))?
            .scope();
        self.ensure_unique_defined_name(&name, scope, Some(name_id))?;
        let definition = self
            .defined_names
            .iter_mut()
            .find(|definition| definition.id() == name_id)
            .ok_or(PrepareError::UnknownDefinedName(name_id))?;
        *definition = DefinedName::from_target(name_id, name, scope, definition.target());
        Ok(CommandResult::DefinedNameRenamed { name_id })
    }

    fn delete_defined_name(
        &mut self,
        name_id: DefinedNameId,
    ) -> Result<CommandResult, PrepareError> {
        let index = self
            .defined_names
            .iter()
            .position(|definition| definition.id() == name_id)
            .ok_or(PrepareError::UnknownDefinedName(name_id))?;
        self.defined_names.remove(index);
        Ok(CommandResult::DefinedNameDeleted { name_id })
    }

    fn add_sheet(&mut self, name: SheetName) -> Result<CommandResult, PrepareError> {
        self.ensure_unique_name(&name, None)?;
        let token = self
            .next_sheet_token
            .ok_or(PrepareError::SheetIdentityExhausted)?;
        let sheet_id = SheetId::new(token).map_err(|_| PrepareError::SheetIdentityExhausted)?;
        self.sheets.push(Worksheet::new(sheet_id, name));
        self.next_sheet_token = token.checked_add(1);
        Ok(CommandResult::SheetAdded { sheet_id })
    }

    fn rename_sheet(
        &mut self,
        sheet_id: SheetId,
        name: SheetName,
    ) -> Result<CommandResult, PrepareError> {
        let index = self
            .sheets
            .iter()
            .position(|sheet| sheet.id() == sheet_id)
            .ok_or(PrepareError::UnknownSheet(sheet_id))?;
        self.ensure_unique_name(&name, Some(sheet_id))?;
        if let Some(sheet) = self.sheets.get_mut(index) {
            *sheet = Worksheet::new(sheet_id, name);
        }
        Ok(CommandResult::SheetRenamed { sheet_id })
    }

    fn delete_sheet(&mut self, sheet_id: SheetId) -> Result<CommandResult, PrepareError> {
        let index = self
            .sheets
            .iter()
            .position(|sheet| sheet.id() == sheet_id)
            .ok_or(PrepareError::UnknownSheet(sheet_id))?;
        if self.sheets.len() == 1 {
            return Err(PrepareError::CannotDeleteOnlySheet);
        }
        self.sheets.remove(index);
        self.cells
            .retain(|address, _| address.sheet_id() != sheet_id);
        self.defined_names
            .retain(|name| name.scope() != DefinedNameScope::Worksheet(sheet_id));
        Ok(CommandResult::SheetDeleted { sheet_id })
    }

    fn insert_rows(
        &mut self,
        sheet_id: SheetId,
        start_row: u32,
        count: NonZeroU32,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(sheet_id)?;
        let insertion = OracleRowInsertion {
            sheet_id,
            start_row,
            count,
        };
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let new_address = transform_address(*old_address, insertion)?;
            let transformed_content =
                Self::transform_content_for_row_insertion(content, *old_address, insertion)?;
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        DefinedNameTarget::Cell(transform_address(address, insertion)?)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                Ok(DefinedName::from_target(
                    name.id(),
                    name.name().clone(),
                    name.scope(),
                    target,
                ))
            })
            .collect::<Result<Vec<_>, PrepareError>>()?;
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::RowsInserted {
            sheet_id,
            start_row,
            count,
        })
    }

    fn insert_cells_down(
        &mut self,
        insertion: OracleCellsDownInsertion,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(insertion.sheet_id)?;
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let new_address = transform_cells_down_address(*old_address, insertion)?;
            let transformed_content =
                Self::transform_content_for_cells_down_insertion(content, *old_address, insertion)?;
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        DefinedNameTarget::Cell(transform_cells_down_address(address, insertion)?)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                Ok(DefinedName::from_target(
                    name.id(),
                    name.name().clone(),
                    name.scope(),
                    target,
                ))
            })
            .collect::<Result<Vec<_>, PrepareError>>()?;
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::CellsInsertedDown {
            sheet_id: insertion.sheet_id,
            start_row: insertion.start_row,
            count: insertion.count,
            start_column: insertion.start_column,
            column_count: insertion.column_count,
        })
    }

    fn insert_cells_right(
        &mut self,
        insertion: OracleCellsRightInsertion,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(insertion.sheet_id)?;
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let new_address = transform_cells_right_address(*old_address, insertion)?;
            let transformed_content = Self::transform_content_for_cells_right_insertion(
                content,
                *old_address,
                insertion,
            )?;
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        DefinedNameTarget::Cell(transform_cells_right_address(address, insertion)?)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                Ok(DefinedName::from_target(
                    name.id(),
                    name.name().clone(),
                    name.scope(),
                    target,
                ))
            })
            .collect::<Result<Vec<_>, PrepareError>>()?;
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::CellsInsertedRight {
            sheet_id: insertion.sheet_id,
            start_row: insertion.start_row,
            row_count: insertion.row_count,
            start_column: insertion.start_column,
            count: insertion.count,
        })
    }

    fn delete_cells_up(
        &mut self,
        deletion: OracleCellsUpDeletion,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(deletion.sheet_id)?;
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let Some(new_address) = transform_cells_up_address(*old_address, deletion) else {
                continue;
            };
            let Some(transformed_content) =
                Self::transform_content_for_cells_up_deletion(content, *old_address, deletion)?
            else {
                continue;
            };
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        transform_cells_up_address(address, deletion)
                            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                DefinedName::from_target(name.id(), name.name().clone(), name.scope(), target)
            })
            .collect();
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::CellsDeletedUp {
            sheet_id: deletion.sheet_id,
            start_row: deletion.start_row,
            count: deletion.count,
            start_column: deletion.start_column,
            column_count: deletion.column_count,
        })
    }

    fn delete_cells_left(
        &mut self,
        deletion: OracleCellsLeftDeletion,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(deletion.sheet_id)?;
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let Some(new_address) = transform_cells_left_address(*old_address, deletion) else {
                continue;
            };
            let Some(transformed_content) =
                Self::transform_content_for_cells_left_deletion(content, *old_address, deletion)?
            else {
                continue;
            };
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        transform_cells_left_address(address, deletion)
                            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                DefinedName::from_target(name.id(), name.name().clone(), name.scope(), target)
            })
            .collect();
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::CellsDeletedLeft {
            sheet_id: deletion.sheet_id,
            start_row: deletion.start_row,
            row_count: deletion.row_count,
            start_column: deletion.start_column,
            count: deletion.count,
        })
    }

    fn move_range(
        &mut self,
        source: CellRange,
        target_start: CellAddress,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(source.sheet_id())?;
        self.ensure_sheet_exists(target_start.sheet_id())?;
        let movement = normalize_range_move(source, target_start)?;
        let old_cells = self.cells.clone();
        let old_defined_names = self.defined_names.clone();
        let mut cells = BTreeMap::new();

        for (old_address, content) in &old_cells {
            if range_contains(movement.source, *old_address)
                || range_contains(movement.target, *old_address)
            {
                continue;
            }
            cells.insert(
                *old_address,
                Self::transform_content_for_range_move(
                    content,
                    *old_address,
                    movement,
                    &old_defined_names,
                )?,
            );
        }
        for (old_address, content) in &old_cells {
            if !range_contains(movement.source, *old_address) {
                continue;
            }
            cells.insert(
                transform_range_move_address(*old_address, movement),
                Self::transform_content_for_range_move(
                    content,
                    *old_address,
                    movement,
                    &old_defined_names,
                )?,
            );
        }

        self.defined_names = old_defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        transform_range_move_target_address(address, movement)
                            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                DefinedName::from_target(name.id(), name.name().clone(), name.scope(), target)
            })
            .collect();
        self.cells = cells;
        Ok(CommandResult::RangeMoved {
            source: movement.source,
            target: movement.target,
        })
    }

    fn copy_range(
        &mut self,
        source: CellRange,
        target_start: CellAddress,
        name_conflict_resolutions: Vec<RangeCopyNameConflictResolution>,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(source.sheet_id())?;
        self.ensure_sheet_exists(target_start.sheet_id())?;
        let copying = normalize_range_copy(source, target_start)?;
        let old_cells = self.cells.clone();
        let name_plan = plan_range_copy_names(
            &self.defined_names,
            &old_cells,
            copying,
            name_conflict_resolutions,
        )?;
        if copying.source == copying.target {
            return Ok(CommandResult::RangeCopied {
                source: copying.source,
                target: copying.target,
                created_names: Vec::new(),
            });
        }

        let mut created_names = Vec::with_capacity(name_plan.definitions.len());
        for definition in name_plan.definitions {
            let token = self
                .next_defined_name_token
                .ok_or(PrepareError::DefinedNameIdentityExhausted)?;
            let copied_name_id = DefinedNameId::new(token)
                .map_err(|_| PrepareError::DefinedNameIdentityExhausted)?;
            self.next_defined_name_token = token.checked_add(1);
            self.defined_names.push(DefinedName::from_target(
                copied_name_id,
                definition.name,
                definition.scope,
                definition.target,
            ));
            created_names.push(RangeCopyCreatedName {
                source_name_id: definition.source_name_id,
                copied_name_id,
            });
        }

        let mut cells = old_cells.clone();
        cells.retain(|address, _| !range_contains(copying.target, *address));
        for (source_address, content) in &old_cells {
            if !range_contains(copying.source, *source_address) {
                continue;
            }
            let target_address = transform_range_copy_source_address(*source_address, copying);
            let copied_content = match content {
                OracleCellContent::Literal(value) => OracleCellContent::Literal(value.clone()),
                OracleCellContent::Formula { formula } => OracleCellContent::Formula {
                    formula: copy_formula_for_range_copy(formula, &name_plan.renames),
                },
            };
            cells.insert(target_address, copied_content);
        }
        self.cells = cells;
        Ok(CommandResult::RangeCopied {
            source: copying.source,
            target: copying.target,
            created_names,
        })
    }

    fn delete_rows(
        &mut self,
        sheet_id: SheetId,
        start_row: u32,
        count: NonZeroU32,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(sheet_id)?;
        let deletion = OracleRowDeletion {
            sheet_id,
            start_row,
            count,
        };
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let Some(new_address) = transform_deleted_address(*old_address, deletion) else {
                continue;
            };
            let Some(transformed_content) =
                Self::transform_content_for_row_deletion(content, *old_address, deletion)?
            else {
                continue;
            };
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        transform_deleted_address(address, deletion)
                            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                DefinedName::from_target(name.id(), name.name().clone(), name.scope(), target)
            })
            .collect();
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::RowsDeleted {
            sheet_id,
            start_row,
            count,
        })
    }

    fn insert_columns(
        &mut self,
        sheet_id: SheetId,
        start_column: u32,
        count: NonZeroU32,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(sheet_id)?;
        let insertion = OracleColumnInsertion {
            sheet_id,
            start_column,
            count,
        };
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let new_address = transform_column_address(*old_address, insertion)?;
            let transformed_content =
                Self::transform_content_for_column_insertion(content, *old_address, insertion)?;
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        DefinedNameTarget::Cell(transform_column_address(address, insertion)?)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                Ok(DefinedName::from_target(
                    name.id(),
                    name.name().clone(),
                    name.scope(),
                    target,
                ))
            })
            .collect::<Result<Vec<_>, PrepareError>>()?;
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::ColumnsInserted {
            sheet_id,
            start_column,
            count,
        })
    }

    fn delete_columns(
        &mut self,
        sheet_id: SheetId,
        start_column: u32,
        count: NonZeroU32,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(sheet_id)?;
        let deletion = OracleColumnDeletion {
            sheet_id,
            start_column,
            count,
        };
        let mut cells = BTreeMap::new();
        for (old_address, content) in &self.cells {
            let Some(new_address) = transform_deleted_column_address(*old_address, deletion) else {
                continue;
            };
            let Some(transformed_content) =
                Self::transform_content_for_column_deletion(content, *old_address, deletion)?
            else {
                continue;
            };
            cells.insert(new_address, transformed_content);
        }
        let defined_names = self
            .defined_names
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => {
                        transform_deleted_column_address(address, deletion)
                            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell)
                    }
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                DefinedName::from_target(name.id(), name.name().clone(), name.scope(), target)
            })
            .collect();
        self.cells = cells;
        self.defined_names = defined_names;
        Ok(CommandResult::ColumnsDeleted {
            sheet_id,
            start_column,
            count,
        })
    }

    fn transform_content_for_row_insertion(
        content: &OracleCellContent,
        old_address: CellAddress,
        insertion: OracleRowInsertion,
    ) -> Result<OracleCellContent, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(content.clone());
        };
        let transformed = transform_formula_for_insert_rows(
            formula,
            old_address,
            insertion.sheet_id,
            insertion.start_row,
            insertion.count,
        )?;
        if transformed == *formula {
            return Ok(content.clone());
        }
        Ok(OracleCellContent::Formula {
            formula: transformed,
        })
    }

    fn transform_content_for_cells_down_insertion(
        content: &OracleCellContent,
        old_address: CellAddress,
        insertion: OracleCellsDownInsertion,
    ) -> Result<OracleCellContent, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(content.clone());
        };
        let transformed = transform_formula_for_insert_cells_down(
            formula,
            old_address,
            OracleFormulaCellsDownInsertion::new(
                insertion.sheet_id,
                insertion.start_row,
                insertion.count,
                insertion.start_column,
                insertion.column_count,
            ),
        )?;
        if transformed == *formula {
            return Ok(content.clone());
        }
        Ok(OracleCellContent::Formula {
            formula: transformed,
        })
    }

    fn transform_content_for_cells_right_insertion(
        content: &OracleCellContent,
        old_address: CellAddress,
        insertion: OracleCellsRightInsertion,
    ) -> Result<OracleCellContent, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(content.clone());
        };
        let transformed = transform_formula_for_insert_cells_right(
            formula,
            old_address,
            OracleFormulaCellsRightInsertion::new(
                insertion.sheet_id,
                insertion.start_row,
                insertion.row_count,
                insertion.start_column,
                insertion.count,
            ),
        )?;
        if transformed == *formula {
            return Ok(content.clone());
        }
        Ok(OracleCellContent::Formula {
            formula: transformed,
        })
    }

    fn transform_content_for_cells_up_deletion(
        content: &OracleCellContent,
        old_address: CellAddress,
        deletion: OracleCellsUpDeletion,
    ) -> Result<Option<OracleCellContent>, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(Some(content.clone()));
        };
        let transformed = transform_formula_for_delete_cells_up(
            formula,
            old_address,
            OracleFormulaCellsUpDeletion::new(
                deletion.sheet_id,
                deletion.start_row,
                deletion.count,
                deletion.start_column,
                deletion.column_count,
            ),
        )?;
        let Some(transformed) = transformed else {
            return Ok(None);
        };
        if transformed == *formula {
            return Ok(Some(content.clone()));
        }
        Ok(Some(OracleCellContent::Formula {
            formula: transformed,
        }))
    }

    fn transform_content_for_cells_left_deletion(
        content: &OracleCellContent,
        old_address: CellAddress,
        deletion: OracleCellsLeftDeletion,
    ) -> Result<Option<OracleCellContent>, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(Some(content.clone()));
        };
        let transformed = transform_formula_for_delete_cells_left(
            formula,
            old_address,
            OracleFormulaCellsLeftDeletion::new(
                deletion.sheet_id,
                deletion.start_row,
                deletion.row_count,
                deletion.start_column,
                deletion.count,
            ),
        )?;
        let Some(transformed) = transformed else {
            return Ok(None);
        };
        if transformed == *formula {
            return Ok(Some(content.clone()));
        }
        Ok(Some(OracleCellContent::Formula {
            formula: transformed,
        }))
    }

    fn transform_content_for_column_insertion(
        content: &OracleCellContent,
        old_address: CellAddress,
        insertion: OracleColumnInsertion,
    ) -> Result<OracleCellContent, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(content.clone());
        };
        let transformed = transform_formula_for_insert_columns(
            formula,
            old_address,
            insertion.sheet_id,
            insertion.start_column,
            insertion.count,
        )?;
        if transformed == *formula {
            return Ok(content.clone());
        }
        Ok(OracleCellContent::Formula {
            formula: transformed,
        })
    }

    fn transform_content_for_column_deletion(
        content: &OracleCellContent,
        old_address: CellAddress,
        deletion: OracleColumnDeletion,
    ) -> Result<Option<OracleCellContent>, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(Some(content.clone()));
        };
        let transformed = transform_formula_for_delete_columns(
            formula,
            old_address,
            deletion.sheet_id,
            deletion.start_column,
            deletion.count,
        )?;
        let Some(transformed) = transformed else {
            return Ok(None);
        };
        if transformed == *formula {
            return Ok(Some(content.clone()));
        }
        Ok(Some(OracleCellContent::Formula {
            formula: transformed,
        }))
    }

    fn transform_content_for_row_deletion(
        content: &OracleCellContent,
        old_address: CellAddress,
        deletion: OracleRowDeletion,
    ) -> Result<Option<OracleCellContent>, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(Some(content.clone()));
        };
        let transformed = transform_formula_for_delete_rows(
            formula,
            old_address,
            deletion.sheet_id,
            deletion.start_row,
            deletion.count,
        )?;
        let Some(transformed) = transformed else {
            return Ok(None);
        };
        if transformed == *formula {
            return Ok(Some(content.clone()));
        }
        Ok(Some(OracleCellContent::Formula {
            formula: transformed,
        }))
    }

    fn transform_content_for_range_move(
        content: &OracleCellContent,
        old_address: CellAddress,
        movement: OracleRangeMove,
        old_defined_names: &[DefinedName],
    ) -> Result<OracleCellContent, PrepareError> {
        let OracleCellContent::Formula { formula, .. } = content else {
            return Ok(content.clone());
        };
        let mut resolver = |sheet_id, name: &FormulaLookupName| {
            resolve_contextual_name(old_defined_names, sheet_id, name)
        };
        let transformed = transform_formula_for_move_range(
            formula,
            old_address,
            OracleFormulaRangeMove::new(movement.source, movement.target),
            &mut resolver,
        )?;
        if transformed == *formula {
            return Ok(content.clone());
        }
        Ok(OracleCellContent::Formula {
            formula: transformed,
        })
    }

    fn apply_batch(
        &mut self,
        commands: Vec<WorkbookCommand>,
    ) -> Result<CommandResult, PrepareError> {
        let mut results = Vec::with_capacity(commands.len());
        for command in commands {
            if matches!(&command, WorkbookCommand::Batch { .. }) {
                discard_command_tree(command);
                return Err(PrepareError::NestedBatch);
            }
            results.push(self.apply_to_candidate(command)?);
        }
        Ok(CommandResult::Batch(results))
    }

    fn ensure_unique_name(
        &self,
        name: &SheetName,
        excluded_sheet: Option<SheetId>,
    ) -> Result<(), PrepareError> {
        let duplicate = self.sheets.iter().any(|sheet| {
            Some(sheet.id()) != excluded_sheet && sheet.name().lookup_key() == name.lookup_key()
        });
        if duplicate {
            Err(PrepareError::DuplicateSheetName(name.clone()))
        } else {
            Ok(())
        }
    }

    fn ensure_scope_exists(&self, scope: DefinedNameScope) -> Result<(), PrepareError> {
        match scope {
            DefinedNameScope::Workbook => Ok(()),
            DefinedNameScope::Worksheet(sheet_id) => self.ensure_sheet_exists(sheet_id),
        }
    }

    fn ensure_unique_defined_name(
        &self,
        name: &DefinedNameName,
        scope: DefinedNameScope,
        excluded_name: Option<DefinedNameId>,
    ) -> Result<(), PrepareError> {
        let duplicate = self.defined_names.iter().any(|definition| {
            Some(definition.id()) != excluded_name
                && definition.scope() == scope
                && definition.name().lookup_key() == name.lookup_key()
        });
        if duplicate {
            Err(PrepareError::DuplicateDefinedName {
                scope,
                name: name.clone(),
            })
        } else {
            Ok(())
        }
    }

    fn ensure_sheet_exists(&self, sheet_id: SheetId) -> Result<(), PrepareError> {
        self.sheets
            .iter()
            .any(|sheet| sheet.id() == sheet_id)
            .then_some(())
            .ok_or(PrepareError::UnknownSheet(sheet_id))
    }

    fn recalculate(&mut self, epoch: &CalculationEpoch) {
        let rebuild = recalculate(&self.sheets, &self.defined_names, &self.cells, epoch);
        self.calculated = rebuild.values;
        self.precedents = rebuild.precedents;
        self.dependents = rebuild.dependents;
    }
}

fn normalize_range_move(
    source: CellRange,
    target_start: CellAddress,
) -> Result<OracleRangeMove, PrepareError> {
    let row_count = source.end_exclusive().row() - source.start().row();
    let column_count = source.end_exclusive().column() - source.start().column();
    let target_end = CellCoordinate::new(
        target_start
            .coordinate()
            .row()
            .checked_add(row_count)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(target_start))?,
        target_start
            .coordinate()
            .column()
            .checked_add(column_count)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(target_start))?,
    );
    let target = CellRange::new(
        target_start.sheet_id(),
        target_start.coordinate(),
        target_end,
    )
    .map_err(|_| PrepareError::StructuralEditCoordinateOverflow(target_start))?;
    Ok(OracleRangeMove { source, target })
}

fn normalize_range_copy(
    source: CellRange,
    target_start: CellAddress,
) -> Result<OracleRangeCopy, PrepareError> {
    let row_count = source.end_exclusive().row() - source.start().row();
    let column_count = source.end_exclusive().column() - source.start().column();
    let target_end = CellCoordinate::new(
        target_start
            .coordinate()
            .row()
            .checked_add(row_count)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(target_start))?,
        target_start
            .coordinate()
            .column()
            .checked_add(column_count)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(target_start))?,
    );
    let target = CellRange::new(
        target_start.sheet_id(),
        target_start.coordinate(),
        target_end,
    )
    .map_err(|_| PrepareError::StructuralEditCoordinateOverflow(target_start))?;
    Ok(OracleRangeCopy { source, target })
}

fn transform_range_copy_source_address(
    address: CellAddress,
    copying: OracleRangeCopy,
) -> CellAddress {
    if !range_contains(copying.source, address) {
        return address;
    }
    let row_offset = address.coordinate().row() - copying.source.start().row();
    let column_offset = address.coordinate().column() - copying.source.start().column();
    CellAddress::new(
        copying.target.sheet_id(),
        CellCoordinate::new(
            copying.target.start().row() + row_offset,
            copying.target.start().column() + column_offset,
        ),
    )
}

#[allow(
    clippy::too_many_lines,
    reason = "the independent oracle keeps its complete pre-mutation conflict plan visible and separate from production services"
)]
fn plan_range_copy_names(
    defined_names: &[DefinedName],
    cells: &BTreeMap<CellAddress, OracleCellContent>,
    copying: OracleRangeCopy,
    resolutions: Vec<RangeCopyNameConflictResolution>,
) -> Result<OracleRangeCopyNamePlan, PrepareError> {
    let mut resolutions_by_source = BTreeMap::new();
    for resolution in resolutions {
        let source_name_id = resolution.source_name_id();
        if resolutions_by_source
            .insert(source_name_id, resolution)
            .is_some()
        {
            return Err(PrepareError::DuplicateRangeCopyNameConflictResolution { source_name_id });
        }
    }
    if copying.source.sheet_id() == copying.target.sheet_id() {
        reject_unused_range_copy_resolution(&resolutions_by_source)?;
        return Ok(OracleRangeCopyNamePlan {
            definitions: Vec::new(),
            renames: BTreeMap::new(),
        });
    }

    let mut contextual_lookups = BTreeSet::new();
    for (address, content) in cells {
        if !range_contains(copying.source, *address) {
            continue;
        }
        if let Some(formula) = content.as_formula() {
            collect_contextual_formula_names(formula, &mut contextual_lookups);
        }
    }
    let source_locals = contextual_lookups
        .iter()
        .filter_map(|lookup| {
            defined_names
                .iter()
                .find(|definition| {
                    definition.scope() == DefinedNameScope::Worksheet(copying.source.sheet_id())
                        && definition.name().lookup_key() == lookup
                })
                .cloned()
                .map(|definition| (lookup.clone(), definition))
        })
        .collect::<BTreeMap<_, _>>();
    let existing_destination_locals = defined_names
        .iter()
        .filter(|definition| {
            definition.scope() == DefinedNameScope::Worksheet(copying.target.sheet_id())
        })
        .map(|definition| (definition.name().lookup_key().clone(), definition.id()))
        .collect::<BTreeMap<_, _>>();

    let mut definitions = Vec::new();
    let mut destination_lookups = existing_destination_locals
        .keys()
        .cloned()
        .collect::<BTreeSet<_>>();
    for (lookup, source_definition) in &source_locals {
        if !existing_destination_locals.contains_key(lookup) {
            destination_lookups.insert(lookup.clone());
            definitions.push(OraclePlannedRangeCopyName {
                source_name_id: source_definition.id(),
                name: source_definition.name().clone(),
                scope: DefinedNameScope::Worksheet(copying.target.sheet_id()),
                target: copied_local_name_target(
                    source_definition.target(),
                    copying.source.sheet_id(),
                    copying.target.sheet_id(),
                ),
            });
        }
    }

    let mut workbook_lookups = defined_names
        .iter()
        .filter(|definition| definition.scope() == DefinedNameScope::Workbook)
        .map(|definition| definition.name().lookup_key().clone())
        .collect::<BTreeSet<_>>();
    let mut renames = BTreeMap::new();
    for (lookup, source_definition) in &source_locals {
        let Some(destination_name_id) = existing_destination_locals.get(lookup).copied() else {
            continue;
        };
        let Some(resolution) = resolutions_by_source.remove(&source_definition.id()) else {
            return Err(PrepareError::RangeCopyNameConflict {
                source_name_id: source_definition.id(),
                destination_name_id,
                destination_sheet_id: copying.target.sheet_id(),
            });
        };
        match resolution {
            RangeCopyNameConflictResolution::UseDestination { .. } => {}
            RangeCopyNameConflictResolution::RenameCopied { name, .. } => {
                let renamed_lookup = name.lookup_key().clone();
                if destination_lookups.contains(&renamed_lookup)
                    || workbook_lookups.contains(&renamed_lookup)
                {
                    return Err(PrepareError::RangeCopyRenameConflict {
                        source_name_id: source_definition.id(),
                        name,
                    });
                }
                workbook_lookups.insert(renamed_lookup.clone());
                renames.insert(lookup.clone(), renamed_lookup);
                definitions.push(OraclePlannedRangeCopyName {
                    source_name_id: source_definition.id(),
                    name,
                    scope: DefinedNameScope::Workbook,
                    target: copied_local_name_target(
                        source_definition.target(),
                        copying.source.sheet_id(),
                        copying.target.sheet_id(),
                    ),
                });
            }
        }
    }
    reject_unused_range_copy_resolution(&resolutions_by_source)?;
    definitions.sort_by_key(|definition| definition.source_name_id);
    Ok(OracleRangeCopyNamePlan {
        definitions,
        renames,
    })
}

fn reject_unused_range_copy_resolution(
    resolutions: &BTreeMap<DefinedNameId, RangeCopyNameConflictResolution>,
) -> Result<(), PrepareError> {
    resolutions
        .keys()
        .next()
        .copied()
        .map_or(Ok(()), |source_name_id| {
            Err(PrepareError::UnusedRangeCopyNameConflictResolution { source_name_id })
        })
}

fn copied_local_name_target(
    target: DefinedNameTarget,
    source_sheet_id: SheetId,
    target_sheet_id: SheetId,
) -> DefinedNameTarget {
    match target {
        DefinedNameTarget::Cell(address) if address.sheet_id() == source_sheet_id => {
            DefinedNameTarget::Cell(CellAddress::new(target_sheet_id, address.coordinate()))
        }
        DefinedNameTarget::Cell(_) | DefinedNameTarget::DeletedCell => target,
    }
}

fn collect_contextual_formula_names(formula: &Formula, lookups: &mut BTreeSet<FormulaLookupName>) {
    let mut pending = vec![formula.root()];
    while let Some(node) = pending.pop() {
        match node.kind() {
            FormulaNodeKind::Unary { operand, .. } => pending.push(operand),
            FormulaNodeKind::Binary { left, right, .. } => {
                pending.push(right);
                pending.push(left);
            }
            FormulaNodeKind::Function { arguments, .. } => {
                pending.extend(arguments.iter().filter_map(|argument| match argument {
                    FormulaArgument::Omitted => None,
                    FormulaArgument::Expression(expression) => Some(expression.as_ref()),
                }));
            }
            FormulaNodeKind::Reference(FormulaReference::Name(
                FormulaNameReference::Contextual(lookup),
            )) => {
                lookups.insert(lookup.clone());
            }
            FormulaNodeKind::Scalar(_)
            | FormulaNodeKind::Reference(
                FormulaReference::Cell(_)
                | FormulaReference::Range(_)
                | FormulaReference::InvalidCell
                | FormulaReference::DeletedCell
                | FormulaReference::InvalidRange
                | FormulaReference::DeletedRange
                | FormulaReference::Name(_),
            ) => {}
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

fn resolve_contextual_name(
    definitions: &[DefinedName],
    sheet_id: SheetId,
    lookup: &FormulaLookupName,
) -> Option<DefinedNameId> {
    definitions
        .iter()
        .find(|definition| {
            definition.scope() == DefinedNameScope::Worksheet(sheet_id)
                && definition.name().lookup_key() == lookup
        })
        .or_else(|| {
            definitions.iter().find(|definition| {
                definition.scope() == DefinedNameScope::Workbook
                    && definition.name().lookup_key() == lookup
            })
        })
        .map(DefinedName::id)
}

fn transform_address(
    address: CellAddress,
    insertion: OracleRowInsertion,
) -> Result<CellAddress, PrepareError> {
    if address.sheet_id() != insertion.sheet_id || address.coordinate().row() < insertion.start_row
    {
        return Ok(address);
    }
    let row = address
        .coordinate()
        .row()
        .checked_add(insertion.count.get())
        .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))?;
    Ok(CellAddress::new(
        insertion.sheet_id,
        CellCoordinate::new(row, address.coordinate().column()),
    ))
}

fn transform_cells_down_address(
    address: CellAddress,
    insertion: OracleCellsDownInsertion,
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
        .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))?;
    Ok(CellAddress::new(
        insertion.sheet_id,
        CellCoordinate::new(row, column),
    ))
}

fn transform_cells_right_address(
    address: CellAddress,
    insertion: OracleCellsRightInsertion,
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
        .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))?;
    Ok(CellAddress::new(
        insertion.sheet_id,
        CellCoordinate::new(row, column),
    ))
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

fn transform_column_address(
    address: CellAddress,
    insertion: OracleColumnInsertion,
) -> Result<CellAddress, PrepareError> {
    if address.sheet_id() != insertion.sheet_id
        || address.coordinate().column() < insertion.start_column
    {
        return Ok(address);
    }
    let column = address
        .coordinate()
        .column()
        .checked_add(insertion.count.get())
        .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))?;
    Ok(CellAddress::new(
        insertion.sheet_id,
        CellCoordinate::new(address.coordinate().row(), column),
    ))
}

fn transform_deleted_column_address(
    address: CellAddress,
    deletion: OracleColumnDeletion,
) -> Option<CellAddress> {
    if address.sheet_id() != deletion.sheet_id
        || address.coordinate().column() < deletion.start_column
    {
        return Some(address);
    }
    let offset = address.coordinate().column() - deletion.start_column;
    if offset < deletion.count.get() {
        return None;
    }
    Some(CellAddress::new(
        deletion.sheet_id,
        CellCoordinate::new(
            address.coordinate().row(),
            address.coordinate().column() - deletion.count.get(),
        ),
    ))
}

fn transform_deleted_address(
    address: CellAddress,
    deletion: OracleRowDeletion,
) -> Option<CellAddress> {
    if address.sheet_id() != deletion.sheet_id || address.coordinate().row() < deletion.start_row {
        return Some(address);
    }
    let offset = address.coordinate().row() - deletion.start_row;
    if offset < deletion.count.get() {
        return None;
    }
    Some(CellAddress::new(
        deletion.sheet_id,
        CellCoordinate::new(
            address.coordinate().row() - deletion.count.get(),
            address.coordinate().column(),
        ),
    ))
}

fn validate_command_boundary(command: WorkbookCommand) -> Result<WorkbookCommand, PrepareError> {
    let contains_nested_batch = match &command {
        WorkbookCommand::Batch { commands } => commands
            .iter()
            .any(|command| matches!(command, WorkbookCommand::Batch { .. })),
        _ => false,
    };
    if contains_nested_batch {
        discard_command_tree(command);
        Err(PrepareError::NestedBatch)
    } else {
        Ok(command)
    }
}

fn discard_command_tree(command: WorkbookCommand) {
    let mut pending = vec![command];
    while let Some(command) = pending.pop() {
        if let WorkbookCommand::Batch { mut commands } = command {
            pending.append(&mut commands);
        }
    }
}

/// Compatibility name for the oracle introduced with worksheet lifecycle.
pub type SheetLifecycleOracle = EagerWorkbookOracle;
