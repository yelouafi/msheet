//! Independent bounded-selection oracle for reference-form `INDEX`.

use std::collections::BTreeMap;
use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetError, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings,
    WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

#[derive(Clone, Copy)]
enum OracleReference {
    Cell(CellAddress),
    Range(CellRange),
    Error(SpreadsheetError),
}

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

fn range(
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row + 1, end_column + 1),
    )?)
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

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(95)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn scalar_node(id: usize, value: u32) -> Result<FormulaNode<ParsedReference>, Box<dyn Error>> {
    Ok(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Scalar(number(f64::from(value))?),
    ))
}

fn index_sum_formula(
    source: (u32, u32, u32, u32),
    row: u32,
    column: Option<u32>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let source = FormulaNode::new(
        FormulaNodeId::new(0),
        FormulaNodeKind::Reference(ParsedReference::Range(ParsedRangeReference::new(
            ParsedSheetReference::Current,
            AxisReference::Absolute(source.0),
            AxisReference::Absolute(source.1),
            AxisReference::Absolute(source.2),
            AxisReference::Absolute(source.3),
        ))),
    );
    let mut arguments = vec![
        FormulaArgument::Expression(Box::new(source)),
        FormulaArgument::Expression(Box::new(scalar_node(1, row)?)),
    ];
    if let Some(column) = column {
        arguments.push(FormulaArgument::Expression(Box::new(scalar_node(
            2, column,
        )?)));
    }
    let index_id = arguments.len();
    let index = FormulaNode::new(
        FormulaNodeId::new(index_id),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::INDEX,
            arguments,
        },
    );
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(index_id + 1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::SUM,
                arguments: vec![FormulaArgument::Expression(Box::new(index))],
            },
        ),
    )?)
}

fn oracle_index(source: CellRange, row: u32, column: Option<u32>) -> OracleReference {
    let height = source.end_exclusive().row() - source.start().row();
    let width = source.end_exclusive().column() - source.start().column();
    let (row, column) = match column {
        Some(column) => (row, column),
        None if height == 1 => (1, row),
        None if width == 1 => (row, 1),
        None => (row, 0),
    };
    if row > height || column > width {
        return OracleReference::Error(SpreadsheetError::Reference);
    }
    match (row, column) {
        (0, 0) => OracleReference::Range(source),
        (0, column) => oracle_range(
            source,
            source.start().row(),
            source.start().column() + column - 1,
            source.end_exclusive().row(),
            source.start().column() + column,
        ),
        (row, 0) => oracle_range(
            source,
            source.start().row() + row - 1,
            source.start().column(),
            source.start().row() + row,
            source.end_exclusive().column(),
        ),
        (row, column) => OracleReference::Cell(CellAddress::new(
            source.sheet_id(),
            CellCoordinate::new(
                source.start().row() + row - 1,
                source.start().column() + column - 1,
            ),
        )),
    }
}

fn oracle_range(
    source: CellRange,
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> OracleReference {
    CellRange::new(
        source.sheet_id(),
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )
    .map_or(
        OracleReference::Error(SpreadsheetError::Reference),
        OracleReference::Range,
    )
}

fn oracle_sum(
    reference: OracleReference,
    values: &BTreeMap<CellAddress, ScalarValue>,
) -> ScalarValue {
    let sum = match reference {
        OracleReference::Cell(address) => numeric_value(values.get(&address)),
        OracleReference::Range(range) => values
            .iter()
            .filter(|(address, _)| range.contains(**address))
            .map(|(_, value)| numeric_value(Some(value)))
            .sum(),
        OracleReference::Error(error) => return ScalarValue::Error(error),
    };
    SpreadsheetNumber::new(sum).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}

fn numeric_value(value: Option<&ScalarValue>) -> f64 {
    match value {
        Some(ScalarValue::Number(number)) => number.get(),
        Some(
            ScalarValue::Blank
            | ScalarValue::Text(_)
            | ScalarValue::Boolean(_)
            | ScalarValue::Error(_),
        )
        | None => 0.0,
    }
}

#[test]
fn production_matches_independent_bounded_index_selection() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut values = BTreeMap::new();
    let mut commands = Vec::new();
    for (row, column, value) in [
        (0, 0, 1.0),
        (1, 0, 2.0),
        (2, 0, 3.0),
        (0, 1, 10.0),
        (1, 1, 20.0),
        (2, 1, 30.0),
    ] {
        let address = address(row, column)?;
        let value = number(value)?;
        values.insert(address, value.clone());
        commands.push(WorkbookCommand::SetCellLiteral { address, value });
    }
    let cases = [
        ((0, 0, 2, 1), 2, Some(2)),
        ((0, 0, 2, 1), 0, Some(2)),
        ((0, 0, 2, 1), 2, None),
        ((0, 0, 0, 1), 2, None),
        ((0, 0, 2, 0), 2, None),
        ((0, 0, 1, 1), 3, Some(1)),
        ((0, 0, 2, 1), 0, Some(0)),
    ];
    for (index, (source, row, column)) in cases.iter().enumerate() {
        commands.push(WorkbookCommand::SetCellFormula {
            address: address(10, u32::try_from(index)?)?,
            formula: index_sum_formula(*source, *row, *column)?,
        });
    }
    let publication =
        engine.publish(engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?)?;
    let version = publication.version();
    for (index, (source, row, column)) in cases.into_iter().enumerate() {
        let target = address(10, u32::try_from(index)?)?;
        let expected_reference =
            oracle_index(range(source.0, source.1, source.2, source.3)?, row, column);
        assert_eq!(
            version.calculation().cell_value(target),
            Some(&oracle_sum(expected_reference, &values))
        );
        match expected_reference {
            OracleReference::Cell(expected) => {
                assert_eq!(version.precedents(target), &[expected]);
                assert!(version.range_precedents(target).is_empty());
            }
            OracleReference::Range(expected) => {
                assert!(version.precedents(target).is_empty());
                assert_eq!(version.range_precedents(target), &[expected]);
            }
            OracleReference::Error(_) => {
                assert!(version.precedents(target).is_empty());
                assert!(version.range_precedents(target).is_empty());
            }
        }
    }
    Ok(())
}
