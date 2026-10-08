//! Independent eager-oracle coverage for bounded range aggregation.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetNumber,
    TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn epoch(token: u128) -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(token)?,
        i64::try_from(token)?,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([u8::try_from(token)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn aggregate_formula(function_id: FormulaFunctionId) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id,
                arguments: vec![FormulaArgument::Expression(Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Reference(ParsedReference::Range(ParsedRangeReference::new(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(9_999),
                        AxisReference::Absolute(0),
                    ))),
                )))],
            },
        ),
    )?)
}

#[test]
fn production_matches_independent_sparse_range_oracle() -> Result<(), Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(92)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings, sheet()?),
        epoch(1)?,
    )?;
    let mut oracle = EagerWorkbookOracle::new(sheet()?)?;
    let functions = [
        (FormulaFunctionId::SUM, 7.0),
        (FormulaFunctionId::COUNT, 2.0),
        (FormulaFunctionId::COUNTA, 5.0),
        (FormulaFunctionId::MIN, 2.0),
        (FormulaFunctionId::MAX, 5.0),
        (FormulaFunctionId::AVERAGE, 3.5),
    ];
    let mut commands = vec![
        WorkbookCommand::SetCellLiteral {
            address: address(0, 0)?,
            value: number(2.0)?,
        },
        WorkbookCommand::SetCellLiteral {
            address: address(8_000, 0)?,
            value: number(5.0)?,
        },
        WorkbookCommand::SetCellLiteral {
            address: address(100, 0)?,
            value: ScalarValue::Boolean(true),
        },
        WorkbookCommand::SetCellLiteral {
            address: address(200, 0)?,
            value: ScalarValue::Text(String::from("3")),
        },
        WorkbookCommand::SetCellLiteral {
            address: address(300, 0)?,
            value: ScalarValue::Text(String::new()),
        },
    ];
    for (index, (function_id, _)) in functions.iter().enumerate() {
        commands.push(WorkbookCommand::SetCellFormula {
            address: address(0, u32::try_from(index + 1)?)?,
            formula: aggregate_formula(*function_id)?,
        });
    }
    let command = WorkbookCommand::Batch {
        commands: commands.clone(),
    };
    let next_epoch = epoch(2)?;
    let prepared = engine.prepare_command(command, next_epoch.clone())?;
    engine.publish(prepared)?;
    oracle.apply(WorkbookCommand::Batch { commands }, &next_epoch)?;

    for (index, (_, expected)) in functions.iter().enumerate() {
        let target = address(0, u32::try_from(index + 1)?)?;
        assert_eq!(
            engine.current_version().calculation().cell_value(target),
            oracle.calculated_value(target)
        );
        assert_eq!(oracle.calculated_value(target), Some(&number(*expected)?));
    }
    Ok(())
}
