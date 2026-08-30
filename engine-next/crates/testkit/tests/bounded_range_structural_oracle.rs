//! Seeded differential coverage for bounded ranges across structural commands.

use std::collections::BTreeSet;
use std::error::Error;
use std::io;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaLookupName,
    FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference,
    ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

const SEED: u64 = 0x1A5E_3008_2026_0036;
const STEPS: usize = 120;
const COMMAND_ROWS: u32 = 12;
const COMMAND_COLUMNS: u32 = 10;
const CHECKED_ROWS: u32 = 48;
const CHECKED_COLUMNS: u32 = 32;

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

fn initial_sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    Ok(WorkbookEngine::new(
        RuntimeId::new(93)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial_sheet()?),
        epoch(1)?,
    )?)
}

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn encoded_axis(target: u32, owner: u32, relative: bool) -> Result<AxisReference, Box<dyn Error>> {
    if relative {
        Ok(AxisReference::Relative(i32::try_from(
            i64::from(target) - i64::from(owner),
        )?))
    } else {
        Ok(AxisReference::Absolute(target))
    }
}

fn sum_formula(random: u64, owner: CellAddress) -> Result<ParsedFormula, Box<dyn Error>> {
    let referenced_sheet = 1 + ((random >> 8) & 1);
    let first_row = u32::try_from((random >> 16) % u64::from(COMMAND_ROWS - 2))?;
    let first_column = u32::try_from((random >> 24) % u64::from(COMMAND_COLUMNS - 2))?;
    let second_row = first_row + u32::try_from((random >> 32) % 3)?;
    let second_column = first_column + u32::try_from((random >> 36) % 3)?;
    let (first_row, second_row) = if random & (1 << 40) == 0 {
        (first_row, second_row)
    } else {
        (second_row, first_row)
    };
    let (first_column, second_column) = if random & (1 << 41) == 0 {
        (first_column, second_column)
    } else {
        (second_column, first_column)
    };
    let sheet = if owner.sheet_id() == SheetId::new(u128::from(referenced_sheet))? {
        ParsedSheetReference::Current
    } else {
        ParsedSheetReference::Named(FormulaLookupName::from_normalized(
            if referenced_sheet == 1 {
                "sheet1"
            } else {
                "other"
            },
        )?)
    };
    let owner_coordinate = owner.coordinate();
    let range = ParsedRangeReference::new(
        sheet,
        encoded_axis(first_row, owner_coordinate.row(), random & (1 << 42) != 0)?,
        encoded_axis(
            first_column,
            owner_coordinate.column(),
            random & (1 << 43) != 0,
        )?,
        encoded_axis(second_row, owner_coordinate.row(), random & (1 << 44) != 0)?,
        encoded_axis(
            second_column,
            owner_coordinate.column(),
            random & (1 << 45) != 0,
        )?,
    );
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::SUM,
                arguments: vec![FormulaArgument::Expression(Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Reference(ParsedReference::Range(range)),
                )))],
            },
        ),
    )?)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn random_range(random: u64) -> Result<CellRange, Box<dyn Error>> {
    let sheet = 1 + ((random >> 8) & 1);
    let height = u32::try_from(1 + ((random >> 10) & 1))?;
    let width = u32::try_from(1 + ((random >> 11) & 1))?;
    let row = u32::try_from((random >> 16) % u64::from(COMMAND_ROWS - height + 1))?;
    let column = u32::try_from((random >> 24) % u64::from(COMMAND_COLUMNS - width + 1))?;
    Ok(CellRange::new(
        SheetId::new(u128::from(sheet))?,
        CellCoordinate::new(row, column),
        CellCoordinate::new(row + height, column + width),
    )?)
}

#[allow(
    clippy::too_many_lines,
    reason = "one deterministic generator keeps the complete mixed structural command distribution inspectable"
)]
fn generated_command(state: &mut u64, step: usize) -> Result<WorkbookCommand, Box<dyn Error>> {
    let random = next_random(state);
    let sheet = 1 + ((random >> 7) & 1);
    let sheet_id = SheetId::new(u128::from(sheet))?;
    let row = u32::try_from((random >> 16) % u64::from(COMMAND_ROWS))?;
    let column = u32::try_from((random >> 24) % u64::from(COMMAND_COLUMNS))?;
    let target = address(u128::from(sheet), row, column)?;
    if step.is_multiple_of(6) {
        return Ok(WorkbookCommand::SetCellFormula {
            address: target,
            formula: sum_formula(random, target)?,
        });
    }
    let lane_start_column = u32::try_from((random >> 32) % 8)?;
    let lane_start_row = u32::try_from((random >> 36) % 10)?;
    Ok(match random % 14 {
        0 => WorkbookCommand::InsertRows {
            sheet_id,
            start_row: row,
            count: NonZeroU32::MIN,
        },
        1 => WorkbookCommand::DeleteRows {
            sheet_id,
            start_row: row,
            count: NonZeroU32::MIN,
        },
        2 => WorkbookCommand::InsertColumns {
            sheet_id,
            start_column: column,
            count: NonZeroU32::MIN,
        },
        3 => WorkbookCommand::DeleteColumns {
            sheet_id,
            start_column: column,
            count: NonZeroU32::MIN,
        },
        4 => WorkbookCommand::InsertCellsDown {
            sheet_id,
            start_row: lane_start_row,
            count: NonZeroU32::MIN,
            start_column: lane_start_column,
            column_count: NonZeroU32::new(2).ok_or("fixture lane must be non-empty")?,
        },
        5 => WorkbookCommand::DeleteCellsUp {
            sheet_id,
            start_row: lane_start_row,
            count: NonZeroU32::MIN,
            start_column: lane_start_column,
            column_count: NonZeroU32::new(2).ok_or("fixture lane must be non-empty")?,
        },
        6 => WorkbookCommand::InsertCellsRight {
            sheet_id,
            start_row: lane_start_row,
            row_count: NonZeroU32::new(2).ok_or("fixture lane must be non-empty")?,
            start_column: lane_start_column,
            count: NonZeroU32::MIN,
        },
        7 => WorkbookCommand::DeleteCellsLeft {
            sheet_id,
            start_row: lane_start_row,
            row_count: NonZeroU32::new(2).ok_or("fixture lane must be non-empty")?,
            start_column: lane_start_column,
            count: NonZeroU32::MIN,
        },
        8 => WorkbookCommand::MoveRange {
            source: random_range(random)?,
            target_start: address(
                u128::from(1 + ((random >> 9) & 1)),
                u32::try_from((random >> 40) % u64::from(COMMAND_ROWS - 1))?,
                u32::try_from((random >> 48) % u64::from(COMMAND_COLUMNS - 1))?,
            )?,
        },
        9 => WorkbookCommand::CopyRange {
            source: random_range(random)?,
            target_start: address(
                u128::from(1 + ((random >> 9) & 1)),
                u32::try_from((random >> 40) % u64::from(COMMAND_ROWS - 1))?,
                u32::try_from((random >> 48) % u64::from(COMMAND_COLUMNS - 1))?,
            )?,
            name_conflict_resolutions: Vec::new(),
        },
        10 => WorkbookCommand::SetCellLiteral {
            address: target,
            value: number(f64::from(u32::try_from(step % 17)?))?,
        },
        11 => WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Boolean(step.is_multiple_of(2)),
        },
        12 => WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Text(format!("value-{step}")),
        },
        _ => WorkbookCommand::ClearCell { address: target },
    })
}

fn expand_range(range: CellRange, addresses: &mut Vec<CellAddress>) {
    for row in range.start().row()..range.end_exclusive().row() {
        for column in range.start().column()..range.end_exclusive().column() {
            addresses.push(CellAddress::new(
                range.sheet_id(),
                CellCoordinate::new(row, column),
            ));
        }
    }
}

fn compare_state(
    engine: &WorkbookEngine,
    oracle: &EagerWorkbookOracle,
    step: usize,
) -> Result<(), Box<dyn Error>> {
    let version = engine.current_version();
    let mut addresses = oracle.cells().keys().copied().collect::<BTreeSet<_>>();
    for sheet in 1..=2 {
        for row in 0..CHECKED_ROWS {
            for column in 0..CHECKED_COLUMNS {
                addresses.insert(address(sheet, row, column)?);
            }
        }
    }
    for address in addresses {
        assert!(
            oracle.content_matches(address, version.canonical().cell(address)),
            "canonical divergence at seed {SEED}, step {step}, address {address:?}"
        );
        assert_eq!(
            version.calculation().cell_value(address),
            oracle.calculated_value(address),
            "calculation divergence at seed {SEED}, step {step}, address {address:?}"
        );
        let mut precedents = version.precedents(address).to_vec();
        for range in version.range_precedents(address) {
            expand_range(*range, &mut precedents);
        }
        precedents.sort_unstable();
        precedents.dedup();
        assert_eq!(
            precedents,
            oracle.precedents(address),
            "precedent divergence at seed {SEED}, step {step}, address {address:?}"
        );
        let mut dependents = version.dependents(address).to_vec();
        dependents.extend(version.range_dependents(address));
        dependents.sort_unstable();
        dependents.dedup();
        assert_eq!(
            dependents,
            oracle.dependents(address),
            "dependent divergence at seed {SEED}, step {step}, address {address:?}"
        );
    }
    Ok(())
}

#[test]
fn seeded_structural_ranges_match_the_independent_eager_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let add_sheet = WorkbookCommand::AddSheet {
        name: SheetName::from_normalized("other")?,
    };
    let add_epoch = epoch(2)?;
    let expected = oracle.apply(add_sheet.clone(), &add_epoch)?;
    let prepared = engine.prepare_command(add_sheet, add_epoch)?;
    assert_eq!(prepared.command_result(), &expected);
    engine.publish(prepared)?;

    let mut setup_commands = Vec::new();
    for sheet in 1..=2 {
        for row in 0..6 {
            setup_commands.push(WorkbookCommand::SetCellLiteral {
                address: address(sheet, row, row % 3)?,
                value: number(f64::from(row + u32::try_from(sheet)?))?,
            });
        }
    }
    let setup = WorkbookCommand::Batch {
        commands: setup_commands,
    };
    let setup_epoch = epoch(3)?;
    let expected = oracle.apply(setup.clone(), &setup_epoch)?;
    let prepared = engine.prepare_command(setup, setup_epoch)?;
    assert_eq!(prepared.command_result(), &expected);
    engine.publish(prepared)?;

    let mut random_state = SEED;
    for step in 0..STEPS {
        let command = generated_command(&mut random_state, step)?;
        let calculation_epoch = epoch(u128::try_from(step)? + 4)?;
        let retained = engine.current_version();
        let expected = oracle.apply(command.clone(), &calculation_epoch);
        let actual = engine.prepare_command(command, calculation_epoch);
        match (actual, expected) {
            (Ok(prepared), Ok(expected_result)) => {
                assert_eq!(prepared.command_result(), &expected_result);
                engine.publish(prepared)?;
            }
            (Err(actual), Err(expected)) => {
                assert_eq!(actual, expected, "seed {SEED}, step {step}");
                assert_eq!(engine.current_version().id(), retained.id());
            }
            (actual, expected) => {
                return Err(io::Error::other(format!(
                    "oracle divergence at seed {SEED}, step {step}: engine={actual:?}, oracle={expected:?}"
                ))
                .into());
            }
        }
        compare_state(&engine, &oracle, step)?;
    }
    Ok(())
}
