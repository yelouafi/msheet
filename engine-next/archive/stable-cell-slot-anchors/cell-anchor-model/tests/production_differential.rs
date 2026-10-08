//! Generated differential comparison with the accepted positional workbook engine.

use std::collections::{BTreeMap, BTreeSet};
use std::error::Error;
use std::io;
use std::num::NonZeroU32;

use msheet_next_cell_anchor_spike::{
    AnchorModel, AnchorModelError, AnchorState, AxisMode, EffectiveSheetReference, EncodedAxis,
    FormulaInstance, FormulaShape, PrototypeContent, ReferenceBinding, ReferenceDescriptor,
    ResolvedReference, SheetIntent,
};
use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference, ParsedCellReference, ParsedFormula,
    ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, CellsDownInsertion,
    CellsLeftDeletion, CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion,
    DateOrder, DateSystem, DeterministicRandomSeed, EpochId, LocaleId, RangeCopy, RangeMove,
    RowDeletion, RowInsertion, RuntimeId, ScalarValue, SemanticContractVersion, SheetId,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, SheetName, WorkbookCommand, WorkbookEngine, WorkbookVersion,
    Worksheet,
};

const STEPS: usize = 96;
const GRID: u32 = 8;
const SCAN: u32 = 112;
const ALL_COMMAND_CLASSES: u16 = (1_u16 << 13) - 1;
const SEEDS: [u64; 4] = [
    0xA11C_E001_0000_0001,
    0xA11C_E001_0000_0002,
    0xA11C_E001_0000_0003,
    0xA11C_E001_0000_0004,
];

#[derive(Clone, Copy, Debug)]
enum StepCommand {
    SetLiteral(CellAddress, i64),
    Clear(CellAddress),
    SetFormula {
        owner: CellAddress,
        target: CellAddress,
        shape: FormulaShape,
    },
    InsertRows(RowInsertion),
    DeleteRows(RowDeletion),
    InsertColumns(ColumnInsertion),
    DeleteColumns(ColumnDeletion),
    InsertCellsDown(CellsDownInsertion),
    DeleteCellsUp(CellsUpDeletion),
    InsertCellsRight(CellsRightInsertion),
    DeleteCellsLeft(CellsLeftDeletion),
    MoveRange(RangeMove),
    CopyRange(RangeCopy),
}

const fn command_class(command: StepCommand) -> u16 {
    1_u16
        << match command {
            StepCommand::SetLiteral(_, _) => 0,
            StepCommand::Clear(_) => 1,
            StepCommand::SetFormula { .. } => 2,
            StepCommand::InsertRows(_) => 3,
            StepCommand::DeleteRows(_) => 4,
            StepCommand::InsertColumns(_) => 5,
            StepCommand::DeleteColumns(_) => 6,
            StepCommand::InsertCellsDown(_) => 7,
            StepCommand::DeleteCellsUp(_) => 8,
            StepCommand::InsertCellsRight(_) => 9,
            StepCommand::DeleteCellsLeft(_) => 10,
            StepCommand::MoveRange(_) => 11,
            StepCommand::CopyRange(_) => 12,
        }
}

fn settings() -> Result<WorkbookSemanticSettings, Box<dyn Error>> {
    Ok(WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    ))
}

fn epoch(token: u128) -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(token)?,
        i64::try_from(token)?,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([u8::try_from(token % 256)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn sheet(token: u128) -> Result<SheetId, Box<dyn Error>> {
    Ok(SheetId::new(token)?)
}

fn address(sheet_id: SheetId, row: u32, column: u32) -> CellAddress {
    CellAddress::new(sheet_id, CellCoordinate::new(row, column))
}

fn initial_sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        sheet(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(501)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial_sheet()?),
        epoch(1)?,
    )?;
    let prepared = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        epoch(2)?,
    )?;
    engine.publish(prepared)?;
    assert_eq!(
        engine.current_version().canonical().sheet_order(),
        &[sheet(1)?, sheet(2)?]
    );
    Ok(engine)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn generated_step(state: &mut u64, step: usize) -> Result<StepCommand, Box<dyn Error>> {
    let random = next_random(state);
    let sheet_id = sheet(1 + u128::from((random >> 7) & 1))?;
    let row = u32::try_from((random >> 16) % u64::from(GRID))?;
    let column = u32::try_from((random >> 24) % u64::from(GRID))?;
    let target = address(sheet_id, row, column);
    Ok(match random % 18 {
        0..=2 => StepCommand::SetLiteral(target, i64::try_from(step)?),
        3 => StepCommand::Clear(target),
        4..=6 => generated_formula(random)?,
        7 => StepCommand::InsertRows(RowInsertion::new(sheet_id, row, NonZeroU32::MIN)),
        8 => StepCommand::DeleteRows(RowDeletion::new(sheet_id, row, NonZeroU32::MIN)),
        9 => StepCommand::InsertColumns(ColumnInsertion::new(sheet_id, column, NonZeroU32::MIN)),
        10 => StepCommand::DeleteColumns(ColumnDeletion::new(sheet_id, column, NonZeroU32::MIN)),
        11 => StepCommand::InsertCellsDown(vertical_insertion(sheet_id, random)?),
        12 => StepCommand::DeleteCellsUp(vertical_deletion(sheet_id, random)?),
        13 => StepCommand::InsertCellsRight(horizontal_insertion(sheet_id, random)?),
        14 => StepCommand::DeleteCellsLeft(horizontal_deletion(sheet_id, random)?),
        15 | 16 => StepCommand::MoveRange(generated_move(random)?),
        _ => StepCommand::CopyRange(generated_copy(random)?),
    })
}

fn generated_formula(random: u64) -> Result<StepCommand, Box<dyn Error>> {
    let owner_sheet = sheet(1 + u128::from((random >> 8) & 1))?;
    let owner_row = 2 + u32::try_from((random >> 16) % 4)?;
    let owner_column = 2 + u32::try_from((random >> 24) % 4)?;
    let explicit = ((random >> 10) & 1) != 0;
    let target_sheet = if explicit {
        sheet(1 + u128::from((random >> 11) & 1))?
    } else {
        owner_sheet
    };
    let row_mode = mode((random >> 12) & 1);
    let column_mode = mode((random >> 13) & 1);
    let target_row = target_axis(owner_row, row_mode, random >> 32)?;
    let target_column = target_axis(owner_column, column_mode, random >> 40)?;
    let sheet_intent = if explicit {
        SheetIntent::Explicit(target_sheet)
    } else {
        SheetIntent::Current
    };
    Ok(StepCommand::SetFormula {
        owner: address(owner_sheet, owner_row, owner_column),
        target: address(target_sheet, target_row, target_column),
        shape: FormulaShape::new(
            0,
            ReferenceDescriptor::new(row_mode, column_mode, sheet_intent),
        ),
    })
}

const fn mode(bit: u64) -> AxisMode {
    if bit == 0 {
        AxisMode::Absolute
    } else {
        AxisMode::Relative
    }
}

fn target_axis(owner: u32, mode: AxisMode, random: u64) -> Result<u32, Box<dyn Error>> {
    if mode == AxisMode::Absolute {
        return Ok(u32::try_from(random % u64::from(GRID))?);
    }
    let offset = i32::try_from(random % 5)? - 2;
    Ok(u32::try_from(i64::from(owner) + i64::from(offset))?)
}

fn vertical_insertion(
    sheet_id: SheetId,
    random: u64,
) -> Result<CellsDownInsertion, Box<dyn Error>> {
    let start_column = u32::try_from((random >> 32) % u64::from(GRID - 1))?;
    Ok(CellsDownInsertion::new(
        sheet_id,
        u32::try_from((random >> 16) % u64::from(GRID))?,
        NonZeroU32::MIN,
        start_column,
        NonZeroU32::new(2).ok_or("fixture lane width is zero")?,
    ))
}

fn vertical_deletion(sheet_id: SheetId, random: u64) -> Result<CellsUpDeletion, Box<dyn Error>> {
    let insertion = vertical_insertion(sheet_id, random)?;
    Ok(CellsUpDeletion::new(
        insertion.sheet_id(),
        insertion.start_row(),
        insertion.count(),
        insertion.start_column(),
        insertion.column_count(),
    ))
}

fn horizontal_insertion(
    sheet_id: SheetId,
    random: u64,
) -> Result<CellsRightInsertion, Box<dyn Error>> {
    let start_row = u32::try_from((random >> 16) % u64::from(GRID - 1))?;
    Ok(CellsRightInsertion::new(
        sheet_id,
        start_row,
        NonZeroU32::new(2).ok_or("fixture lane height is zero")?,
        u32::try_from((random >> 24) % u64::from(GRID))?,
        NonZeroU32::MIN,
    ))
}

fn horizontal_deletion(
    sheet_id: SheetId,
    random: u64,
) -> Result<CellsLeftDeletion, Box<dyn Error>> {
    let insertion = horizontal_insertion(sheet_id, random)?;
    Ok(CellsLeftDeletion::new(
        insertion.sheet_id(),
        insertion.start_row(),
        insertion.row_count(),
        insertion.start_column(),
        insertion.count(),
    ))
}

fn generated_range(random: u64) -> Result<(CellRange, CellAddress), Box<dyn Error>> {
    let source_sheet = sheet(1 + u128::from((random >> 8) & 1))?;
    let target_sheet = sheet(1 + u128::from((random >> 9) & 1))?;
    let height = 1 + u32::try_from((random >> 10) & 1)?;
    let width = 1 + u32::try_from((random >> 11) & 1)?;
    let source_row = u32::try_from((random >> 16) % u64::from(GRID - height + 1))?;
    let source_column = u32::try_from((random >> 24) % u64::from(GRID - width + 1))?;
    let target_row = u32::try_from((random >> 32) % u64::from(GRID - height + 1))?;
    let target_column = u32::try_from((random >> 40) % u64::from(GRID - width + 1))?;
    Ok((
        CellRange::new(
            source_sheet,
            CellCoordinate::new(source_row, source_column),
            CellCoordinate::new(source_row + height, source_column + width),
        )?,
        address(target_sheet, target_row, target_column),
    ))
}

fn generated_move(random: u64) -> Result<RangeMove, Box<dyn Error>> {
    let (source, target) = generated_range(random)?;
    Ok(RangeMove::new(source, target)?)
}

fn generated_copy(random: u64) -> Result<RangeCopy, Box<dyn Error>> {
    let (source, target) = generated_range(random)?;
    Ok(RangeCopy::new(source, target)?)
}

fn apply_model(model: &mut AnchorModel, step: StepCommand) -> Result<(), AnchorModelError> {
    match step {
        StepCommand::SetLiteral(address, value) => model.set_literal(address, value),
        StepCommand::Clear(address) => model.clear_content(address),
        StepCommand::SetFormula {
            owner,
            target,
            shape,
        } => model.set_formula(owner, target, shape),
        StepCommand::InsertRows(edit) => model.insert_rows(edit).map(|_| ()),
        StepCommand::DeleteRows(edit) => model.delete_rows(edit).map(|_| ()),
        StepCommand::InsertColumns(edit) => model.insert_columns(edit).map(|_| ()),
        StepCommand::DeleteColumns(edit) => model.delete_columns(edit).map(|_| ()),
        StepCommand::InsertCellsDown(edit) => model.insert_cells_down(edit).map(|_| ()),
        StepCommand::DeleteCellsUp(edit) => model.delete_cells_up(edit).map(|_| ()),
        StepCommand::InsertCellsRight(edit) => model.insert_cells_right(edit).map(|_| ()),
        StepCommand::DeleteCellsLeft(edit) => model.delete_cells_left(edit).map(|_| ()),
        StepCommand::MoveRange(edit) => model.move_range(edit).map(|_| ()),
        StepCommand::CopyRange(edit) => model.copy_range(edit).map(|_| ()),
    }
}

fn workbook_command(step: StepCommand) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(match step {
        StepCommand::SetLiteral(address, value) => WorkbookCommand::SetCellLiteral {
            address,
            value: ScalarValue::Number(
                SpreadsheetNumber::new(f64::from(u32::try_from(value)?))
                    .ok_or("generated number is not finite")?,
            ),
        },
        StepCommand::Clear(address) => WorkbookCommand::ClearCell { address },
        StepCommand::SetFormula {
            owner,
            target,
            shape,
        } => WorkbookCommand::SetCellFormula {
            address: owner,
            formula: parsed_formula(owner, target, shape)?,
        },
        StepCommand::InsertRows(edit) => WorkbookCommand::InsertRows {
            sheet_id: edit.sheet_id(),
            start_row: edit.start_row(),
            count: edit.count(),
        },
        StepCommand::DeleteRows(edit) => WorkbookCommand::DeleteRows {
            sheet_id: edit.sheet_id(),
            start_row: edit.start_row(),
            count: edit.count(),
        },
        StepCommand::InsertColumns(edit) => WorkbookCommand::InsertColumns {
            sheet_id: edit.sheet_id(),
            start_column: edit.start_column(),
            count: edit.count(),
        },
        StepCommand::DeleteColumns(edit) => WorkbookCommand::DeleteColumns {
            sheet_id: edit.sheet_id(),
            start_column: edit.start_column(),
            count: edit.count(),
        },
        StepCommand::InsertCellsDown(edit) => WorkbookCommand::InsertCellsDown {
            sheet_id: edit.sheet_id(),
            start_row: edit.start_row(),
            count: edit.count(),
            start_column: edit.start_column(),
            column_count: edit.column_count(),
        },
        StepCommand::DeleteCellsUp(edit) => WorkbookCommand::DeleteCellsUp {
            sheet_id: edit.sheet_id(),
            start_row: edit.start_row(),
            count: edit.count(),
            start_column: edit.start_column(),
            column_count: edit.column_count(),
        },
        StepCommand::InsertCellsRight(edit) => WorkbookCommand::InsertCellsRight {
            sheet_id: edit.sheet_id(),
            start_row: edit.start_row(),
            row_count: edit.row_count(),
            start_column: edit.start_column(),
            count: edit.count(),
        },
        StepCommand::DeleteCellsLeft(edit) => WorkbookCommand::DeleteCellsLeft {
            sheet_id: edit.sheet_id(),
            start_row: edit.start_row(),
            row_count: edit.row_count(),
            start_column: edit.start_column(),
            count: edit.count(),
        },
        StepCommand::MoveRange(edit) => WorkbookCommand::MoveRange {
            source: edit.source(),
            target_start: CellAddress::new(edit.target().sheet_id(), edit.target().start()),
        },
        StepCommand::CopyRange(edit) => WorkbookCommand::CopyRange {
            source: edit.source(),
            target_start: CellAddress::new(edit.target().sheet_id(), edit.target().start()),
            name_conflict_resolutions: Vec::new(),
        },
    })
}

fn parsed_formula(
    owner: CellAddress,
    target: CellAddress,
    shape: FormulaShape,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let descriptor = shape.reference();
    let sheet = match descriptor.sheet() {
        SheetIntent::Current => ParsedSheetReference::Current,
        SheetIntent::Explicit(sheet_id) => {
            ParsedSheetReference::Named(FormulaLookupName::from_normalized(sheet_name(sheet_id))?)
        }
    };
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(usize::try_from(shape.occurrence_id())?),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                sheet,
                encoded_axis(
                    descriptor.row(),
                    owner.coordinate().row(),
                    target.coordinate().row(),
                )?,
                encoded_axis(
                    descriptor.column(),
                    owner.coordinate().column(),
                    target.coordinate().column(),
                )?,
            ))),
        ),
    )?)
}

fn encoded_axis(mode: AxisMode, owner: u32, target: u32) -> Result<AxisReference, Box<dyn Error>> {
    Ok(match mode {
        AxisMode::Absolute => AxisReference::Absolute(target),
        AxisMode::Relative => {
            AxisReference::Relative(i32::try_from(i64::from(target) - i64::from(owner))?)
        }
    })
}

fn apply_step(
    model: &mut AnchorModel,
    engine: &mut WorkbookEngine,
    step: StepCommand,
    epoch_token: u128,
) -> Result<(), Box<dyn Error>> {
    let before_model = model.clone();
    let before_version = engine.current_version();
    let model_result = apply_model(model, step);
    let engine_result = engine.prepare_command(workbook_command(step)?, epoch(epoch_token)?);
    match (model_result, engine_result) {
        (Ok(()), Ok(prepared)) => {
            engine.publish(prepared)?;
            Ok(())
        }
        (Err(_), Err(_)) => {
            assert_eq!(model, &before_model);
            assert_eq!(engine.current_version().id(), before_version.id());
            Ok(())
        }
        (model_result, engine_result) => Err(io::Error::other(format!(
            "command outcome diverged: step={step:?}, model={model_result:?}, engine={engine_result:?}"
        ))
        .into()),
    }
}

fn compare_state(
    model: &AnchorModel,
    version: &WorkbookVersion,
    seed: u64,
    step: usize,
) -> Result<(), Box<dyn Error>> {
    let comparison = Comparison {
        model,
        version,
        seed,
        step,
    };
    let mut model_formula_count = 0;
    let mut model_dependents = BTreeMap::<CellAddress, BTreeSet<CellAddress>>::new();
    for sheet_token in 1..=2 {
        let sheet_id = sheet(sheet_token)?;
        for row in 0..SCAN {
            for column in 0..SCAN {
                let address = address(sheet_id, row, column);
                let production = version.canonical().cell(address);
                let prototype = model.content_at(address);
                comparison.compare_cell(address, production, prototype)?;
                model_formula_count +=
                    usize::from(matches!(prototype, Some(PrototypeContent::Formula(_))));
                record_model_dependent(model, address, &mut model_dependents);
            }
        }
    }
    assert_eq!(
        version.formula_count(),
        model_formula_count,
        "formula-count divergence at seed {seed}, step {step}"
    );
    compare_dependents(version, &model_dependents, seed, step)?;
    Ok(())
}

fn record_model_dependent(
    model: &AnchorModel,
    owner: CellAddress,
    dependents: &mut BTreeMap<CellAddress, BTreeSet<CellAddress>>,
) {
    if let Some(ResolvedReference::Cell(target)) = model.resolve_formula_reference(owner) {
        dependents.entry(target).or_default().insert(owner);
    }
}

fn compare_dependents(
    version: &WorkbookVersion,
    expected_by_target: &BTreeMap<CellAddress, BTreeSet<CellAddress>>,
    seed: u64,
    step: usize,
) -> Result<(), Box<dyn Error>> {
    for sheet_token in 1..=2 {
        let sheet_id = sheet(sheet_token)?;
        for row in 0..SCAN {
            for column in 0..SCAN {
                let target = address(sheet_id, row, column);
                let actual = version.dependents(target);
                let matches = expected_by_target.get(&target).map_or_else(
                    || actual.is_empty(),
                    |expected| actual.iter().copied().eq(expected.iter().copied()),
                );
                assert!(
                    matches,
                    "dependent divergence at seed {seed}, step {step}, target {target:?}: production={actual:?}, prototype={:?}",
                    expected_by_target.get(&target)
                );
            }
        }
    }
    Ok(())
}

struct Comparison<'a> {
    model: &'a AnchorModel,
    version: &'a WorkbookVersion,
    seed: u64,
    step: usize,
}

impl Comparison<'_> {
    fn compare_cell(
        &self,
        address: CellAddress,
        production: Option<&CellContent>,
        prototype: Option<PrototypeContent>,
    ) -> Result<(), Box<dyn Error>> {
        match (production, prototype) {
            (None, None) => Ok(()),
            (
                Some(CellContent::Literal(ScalarValue::Number(number))),
                Some(PrototypeContent::Literal(value)),
            ) => {
                let expected = f64::from(u32::try_from(value)?);
                assert_eq!(
                    number.get().to_bits(),
                    expected.to_bits(),
                    "literal divergence at seed {}, step {}, address {address:?}",
                    self.seed,
                    self.step
                );
                Ok(())
            }
            (
                Some(CellContent::Formula { formula }),
                Some(PrototypeContent::Formula(instance)),
            ) => self.compare_formula(address, formula.root().kind(), instance),
            (production, prototype) => Err(io::Error::other(format!(
                "content divergence at seed {}, step {}, address {address:?}: production={production:?}, prototype={prototype:?}",
                self.seed, self.step
            ))
            .into()),
        }
    }

    fn compare_formula(
        &self,
        owner: CellAddress,
        production: &FormulaNodeKind<FormulaReference>,
        prototype: FormulaInstance,
    ) -> Result<(), Box<dyn Error>> {
        let FormulaNodeKind::Reference(production) = production else {
            return Err("prototype formula is not a production direct reference".into());
        };
        let expected_text = model_formula_text(self.model, owner, prototype)?;
        assert_eq!(
            self.version.canonical().formula_text(owner).as_deref(),
            Some(expected_text.as_str()),
            "formula-text divergence at seed {}, step {}, owner {owner:?}",
            self.seed,
            self.step
        );
        match self.model.resolve_formula_reference(owner) {
            Some(ResolvedReference::Cell(target)) => {
                compare_live_reference(owner, target, prototype, production)?;
                assert_eq!(self.version.precedents(owner), &[target]);
            }
            Some(ResolvedReference::Deleted) => {
                assert_eq!(production, &FormulaReference::DeletedCell);
                assert!(self.version.precedents(owner).is_empty());
            }
            Some(ResolvedReference::InvalidRelative) => {
                compare_invalid_reference(prototype, production)?;
                assert!(self.version.precedents(owner).is_empty());
            }
            Some(ResolvedReference::BrokenSheet) | None => {
                return Err("generated formula unexpectedly has a broken binding".into());
            }
        }
        Ok(())
    }
}

fn compare_live_reference(
    owner: CellAddress,
    target: CellAddress,
    prototype: FormulaInstance,
    production: &FormulaReference,
) -> Result<(), Box<dyn Error>> {
    let FormulaReference::Cell(production) = production else {
        return Err("live prototype target is not a production cell target".into());
    };
    assert_eq!(
        production.sheet(),
        &formula_sheet_reference(prototype.effective_sheet())
    );
    let descriptor = prototype.shape().reference();
    assert_eq!(
        production.row(),
        encoded_axis(
            descriptor.row(),
            owner.coordinate().row(),
            target.coordinate().row()
        )?
    );
    assert_eq!(
        production.column(),
        encoded_axis(
            descriptor.column(),
            owner.coordinate().column(),
            target.coordinate().column()
        )?
    );
    Ok(())
}

fn compare_invalid_reference(
    prototype: FormulaInstance,
    production: &FormulaReference,
) -> Result<(), Box<dyn Error>> {
    let FormulaReference::Cell(production) = production else {
        return Err("invalid prototype target is not retained production cell intent".into());
    };
    let ReferenceBinding::InvalidRelative { row, column } = prototype.binding() else {
        return Err("prototype invalid result has no encoded binding".into());
    };
    assert_eq!(production.row(), formula_axis(row));
    assert_eq!(production.column(), formula_axis(column));
    assert_eq!(
        production.sheet(),
        &formula_sheet_reference(prototype.effective_sheet())
    );
    Ok(())
}

fn formula_sheet_reference(sheet: EffectiveSheetReference) -> FormulaSheetReference {
    match sheet {
        EffectiveSheetReference::Current => FormulaSheetReference::Current,
        EffectiveSheetReference::Explicit(sheet) => FormulaSheetReference::Sheet(sheet),
    }
}

const fn formula_axis(axis: EncodedAxis) -> AxisReference {
    match axis {
        EncodedAxis::Absolute(coordinate) => AxisReference::Absolute(coordinate),
        EncodedAxis::Relative(offset) => AxisReference::Relative(offset),
    }
}

fn model_formula_text(
    model: &AnchorModel,
    owner: CellAddress,
    formula: FormulaInstance,
) -> Result<String, Box<dyn Error>> {
    let prefix = match formula.effective_sheet() {
        EffectiveSheetReference::Current => String::new(),
        EffectiveSheetReference::Explicit(sheet_id) => {
            format!("'{}'!", sheet_name(sheet_id))
        }
    };
    let axes = match formula.binding() {
        ReferenceBinding::Anchor(anchor) => match model.anchor_state(anchor) {
            Some(AnchorState::Live(target)) => {
                let descriptor = formula.shape().reference();
                Some((
                    encoded_axis(
                        descriptor.row(),
                        owner.coordinate().row(),
                        target.coordinate().row(),
                    )?,
                    encoded_axis(
                        descriptor.column(),
                        owner.coordinate().column(),
                        target.coordinate().column(),
                    )?,
                ))
            }
            Some(AnchorState::Deleted) | None => None,
        },
        ReferenceBinding::InvalidRelative { row, column } => {
            Some((formula_axis(row), formula_axis(column)))
        }
        ReferenceBinding::BrokenSheet => {
            return Err("broken sheet is outside generator scope".into());
        }
    };
    Ok(axes.map_or_else(
        || String::from("=#REF!"),
        |(row, column)| format!("={prefix}{}{}", axis_text('R', row), axis_text('C', column)),
    ))
}

fn axis_text(axis: char, reference: AxisReference) -> String {
    match reference {
        AxisReference::Absolute(index) => format!("{axis}{}", u64::from(index) + 1),
        AxisReference::Relative(offset) => format!("{axis}[{offset}]"),
    }
}

fn sheet_name(sheet_id: SheetId) -> &'static str {
    if sheet_id.token() == 1 {
        "sheet1"
    } else {
        "sheet2"
    }
}

#[test]
fn generated_direct_cell_sequences_match_the_production_engine() -> Result<(), Box<dyn Error>> {
    let mut exercised_classes = 0_u16;
    for seed in SEEDS {
        let mut engine = engine()?;
        let mut model = AnchorModel::new();
        let mut random_state = seed;
        for step in 0..STEPS {
            let command = generated_step(&mut random_state, step)?;
            exercised_classes |= command_class(command);
            apply_step(&mut model, &mut engine, command, u128::try_from(step)? + 3)?;
            compare_state(&model, &engine.current_version(), seed, step)?;
        }
    }
    assert_eq!(exercised_classes, ALL_COMMAND_CLASSES);
    Ok(())
}

#[test]
fn copied_invalid_relative_intent_recovers_like_production() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let target = address(sheet_id, 0, 0);
    let source_owner = address(sheet_id, 0, 1);
    let recovered_owner = address(sheet_id, 0, 2);
    let single_cell = |address: CellAddress| {
        CellRange::new(
            address.sheet_id(),
            address.coordinate(),
            CellCoordinate::new(
                address.coordinate().row() + 1,
                address.coordinate().column() + 1,
            ),
        )
    };
    let commands = [
        StepCommand::SetLiteral(target, 7),
        StepCommand::SetFormula {
            owner: source_owner,
            target,
            shape: FormulaShape::new(
                0,
                ReferenceDescriptor::new(
                    AxisMode::Relative,
                    AxisMode::Relative,
                    SheetIntent::Current,
                ),
            ),
        },
        StepCommand::CopyRange(RangeCopy::new(single_cell(source_owner)?, target)?),
        StepCommand::CopyRange(RangeCopy::new(single_cell(target)?, recovered_owner)?),
    ];
    let mut engine = engine()?;
    let mut model = AnchorModel::new();
    for (step, command) in commands.into_iter().enumerate() {
        apply_step(&mut model, &mut engine, command, u128::try_from(step)? + 3)?;
        compare_state(&model, &engine.current_version(), 0, step)?;
    }
    assert_eq!(
        model.resolve_formula_reference(recovered_owner),
        Some(ResolvedReference::Cell(source_owner))
    );
    Ok(())
}
