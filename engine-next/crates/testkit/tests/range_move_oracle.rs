//! Seeded differential coverage for rectangular range moves.

use std::error::Error;
use std::io;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedCellReference, ParsedFormula, ParsedNameReference, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, DefinedNameName, DefinedNameScope, SheetName, WorkbookCommand,
    WorkbookEngine, Worksheet,
};

const SEED: u64 = 0x1A5E_2905_0829_0029;
const STEPS: usize = 180;
const CHECKED_ROWS: u32 = 12;
const CHECKED_COLUMNS: u32 = 20;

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
        RuntimeId::new(90)?,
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

fn reference_formula(
    sheet: ParsedSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                sheet, row, column,
            ))),
        ),
    )?)
}

fn contextual_name(name: &str) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Name(ParsedNameReference::Contextual(
                FormulaLookupName::from_normalized(name)?,
            ))),
        ),
    )?)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn move_command(random: u64) -> Result<WorkbookCommand, Box<dyn Error>> {
    let source_sheet = 1 + ((random >> 8) & 1);
    let target_sheet = 1 + ((random >> 9) & 1);
    let height = u32::try_from(1 + ((random >> 10) & 1))?;
    let width = u32::try_from(1 + ((random >> 11) & 1))?;
    let source_row = u32::try_from((random >> 16) % u64::from(CHECKED_ROWS - height + 1))?;
    let source_column = u32::try_from((random >> 24) % u64::from(CHECKED_COLUMNS - width + 1))?;
    let target_row = u32::try_from((random >> 32) % u64::from(CHECKED_ROWS - height + 1))?;
    let target_column = u32::try_from((random >> 40) % u64::from(CHECKED_COLUMNS - width + 1))?;
    Ok(WorkbookCommand::MoveRange {
        source: CellRange::new(
            SheetId::new(u128::from(source_sheet))?,
            CellCoordinate::new(source_row, source_column),
            CellCoordinate::new(source_row + height, source_column + width),
        )?,
        target_start: address(u128::from(target_sheet), target_row, target_column)?,
    })
}

fn generated_command(state: &mut u64, step: usize) -> Result<WorkbookCommand, Box<dyn Error>> {
    let random = next_random(state);
    let sheet = 1 + ((random >> 7) & 1);
    let row = u32::try_from((random >> 16) % u64::from(CHECKED_ROWS))?;
    let column = u32::try_from((random >> 24) % u64::from(CHECKED_COLUMNS))?;
    let target = address(u128::from(sheet), row, column)?;
    Ok(match random % 12 {
        0..=2 => move_command(random)?,
        3 => WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Text(format!("value-{step}")),
        },
        4 => WorkbookCommand::ClearCell { address: target },
        5 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: reference_formula(
                ParsedSheetReference::Current,
                AxisReference::Absolute(u32::try_from((random >> 32) % u64::from(CHECKED_ROWS))?),
                AxisReference::Absolute(u32::try_from(
                    (random >> 40) % u64::from(CHECKED_COLUMNS),
                )?),
            )?,
        },
        6 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: reference_formula(
                ParsedSheetReference::Named(FormulaLookupName::from_normalized(if sheet == 1 {
                    "other"
                } else {
                    "sheet1"
                })?),
                AxisReference::Absolute(u32::try_from((random >> 32) % u64::from(CHECKED_ROWS))?),
                AxisReference::Absolute(u32::try_from(
                    (random >> 40) % u64::from(CHECKED_COLUMNS),
                )?),
            )?,
        },
        7 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: reference_formula(
                ParsedSheetReference::Current,
                AxisReference::Relative(i32::try_from((random >> 32) % 7)? - 3),
                AxisReference::Relative(i32::try_from((random >> 40) % 7)? - 3),
            )?,
        },
        8 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: contextual_name("named")?,
        },
        9 => WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Boolean(step.is_multiple_of(2)),
                },
                move_command(random)?,
            ],
        },
        10 => WorkbookCommand::Batch {
            commands: vec![
                move_command(random)?,
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Boolean(step.is_multiple_of(2)),
                },
            ],
        },
        _ => WorkbookCommand::Recalculate,
    })
}

fn compare_state(
    engine: &WorkbookEngine,
    oracle: &EagerWorkbookOracle,
    step: usize,
) -> Result<(), Box<dyn Error>> {
    let version = engine.current_version();
    assert_eq!(version.canonical().defined_names(), oracle.defined_names());
    for sheet in 1..=2 {
        for row in 0..CHECKED_ROWS {
            for column in 0..CHECKED_COLUMNS {
                let address = address(sheet, row, column)?;
                assert!(
                    oracle.content_matches(address, version.canonical().cell(address)),
                    "canonical divergence at seed {SEED}, step {step}, address {address:?}"
                );
                assert_eq!(
                    version.calculation().cell_value(address),
                    oracle.calculated_value(address),
                    "calculation divergence at seed {SEED}, step {step}, address {address:?}"
                );
                assert_eq!(
                    version.precedents(address),
                    oracle.precedents(address),
                    "precedent divergence at seed {SEED}, step {step}, address {address:?}"
                );
            }
        }
    }
    Ok(())
}

#[test]
fn seeded_range_moves_match_the_independent_eager_oracle() -> Result<(), Box<dyn Error>> {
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

    let setup = WorkbookCommand::Batch {
        commands: vec![
            WorkbookCommand::SetCellLiteral {
                address: address(1, 2, 3)?,
                value: ScalarValue::Text("named".to_owned()),
            },
            WorkbookCommand::DefineName {
                name: DefinedNameName::from_normalized("named")?,
                scope: DefinedNameScope::Workbook,
                target: address(1, 2, 3)?,
            },
            WorkbookCommand::DefineName {
                name: DefinedNameName::from_normalized("local")?,
                scope: DefinedNameScope::Worksheet(SheetId::new(1)?),
                target: address(1, 2, 3)?,
            },
        ],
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
