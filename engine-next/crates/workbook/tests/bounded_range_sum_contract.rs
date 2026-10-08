//! Black-box contracts for bounded references and sparse `SUM` evaluation.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference, ParsedReference,
    ParsedSheetReference, ReferenceKernelFormulaError,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, PrepareError, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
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

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(91)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn range_node(
    id: usize,
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> FormulaNode<ParsedReference> {
    FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Reference(ParsedReference::Range(ParsedRangeReference::new(
            ParsedSheetReference::Current,
            AxisReference::Absolute(start_row),
            AxisReference::Absolute(start_column),
            AxisReference::Absolute(end_row),
            AxisReference::Absolute(end_column),
        ))),
    )
}

fn scalar_node(id: usize, value: ScalarValue) -> FormulaNode<ParsedReference> {
    FormulaNode::new(FormulaNodeId::new(id), FormulaNodeKind::Scalar(value))
}

fn formula(root: FormulaNode<ParsedReference>) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        root,
    )?)
}

fn sum_formula(
    range: (u32, u32, u32, u32),
    extra_arguments: Vec<ScalarValue>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let mut arguments = vec![FormulaArgument::Expression(Box::new(range_node(
        0, range.0, range.1, range.2, range.3,
    )))];
    for (index, value) in extra_arguments.into_iter().enumerate() {
        arguments.push(FormulaArgument::Expression(Box::new(scalar_node(
            index + 1,
            value,
        ))));
    }
    let root_id = arguments.len();
    formula(FormulaNode::new(
        FormulaNodeId::new(root_id),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::SUM,
            arguments,
        },
    ))
}

#[test]
fn sum_streams_sparse_range_values_and_retains_one_dependency_descriptor()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let sum = address(0, 1)?;
    let nested = address(1, 0)?;
    let nested_formula = formula(FormulaNode::new(
        FormulaNodeId::new(1),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::ABS,
            arguments: vec![FormulaArgument::Expression(Box::new(scalar_node(
                0,
                number(-3.0)?,
            )))],
        },
    ))?;
    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: address(0, 0)?,
                    value: number(1.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: nested,
                    formula: nested_formula,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 0)?,
                    value: ScalarValue::Boolean(true),
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(4_999, 0)?,
                    value: number(2.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: sum,
                    formula: sum_formula(
                        (0, 0, 9_999, 0),
                        vec![ScalarValue::Boolean(true), number(4.0)?],
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;
    let version = publication.version();
    let expected_range = CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(0, 0),
        CellCoordinate::new(10_000, 1),
    )?;

    assert_eq!(version.calculation().cell_value(sum), Some(&number(11.0)?));
    assert_eq!(version.precedents(sum), &[]);
    assert_eq!(version.range_precedents(sum), &[expected_range]);
    assert_eq!(version.range_dependents(address(4_000, 0)?), vec![sum]);
    assert_eq!(
        version.canonical().formula_text(sum),
        Some(String::from("=SUM(R1C1:R10000C1,TRUE,4)"))
    );
    Ok(())
}

#[test]
fn a_formula_inside_its_own_range_is_circular() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let sum = address(0, 0)?;
    let prepared = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: sum,
            formula: sum_formula((0, 0, 1, 0), Vec::new())?,
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;
    assert_eq!(
        publication.version().calculation().cell_value(sum),
        Some(&ScalarValue::Error(
            msheet_next_semantics::SpreadsheetError::CircularReference
        ))
    );
    Ok(())
}

#[test]
fn structural_edits_update_rectangles_or_reject_non_rectangular_results()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let sum = address(0, 2)?;
    let prepared = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: sum,
            formula: sum_formula((0, 0, 4, 0), Vec::new())?,
        },
        epoch(2)?,
    )?;
    engine.publish(prepared)?;

    let prepared = engine.prepare_command(
        WorkbookCommand::InsertRows {
            sheet_id: SheetId::new(1)?,
            start_row: 2,
            count: NonZeroU32::new(2).ok_or("non-zero fixture")?,
        },
        epoch(3)?,
    )?;
    let publication = engine.publish(prepared)?;
    assert_eq!(
        publication.version().canonical().formula_text(sum),
        Some(String::from("=SUM(R1C1:R7C1)"))
    );

    let result = engine.prepare_command(
        WorkbookCommand::InsertCellsDown {
            sheet_id: SheetId::new(1)?,
            start_row: 1,
            count: NonZeroU32::new(1).ok_or("non-zero fixture")?,
            start_column: 0,
            column_count: NonZeroU32::new(1).ok_or("non-zero fixture")?,
        },
        epoch(4)?,
    );
    assert!(
        result.is_ok(),
        "a lane covering the full range width is rectangular"
    );

    let partial = engine.prepare_command(
        WorkbookCommand::InsertCellsRight {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            row_count: NonZeroU32::new(1).ok_or("non-zero fixture")?,
            start_column: 0,
            count: NonZeroU32::new(1).ok_or("non-zero fixture")?,
        },
        epoch(5)?,
    );
    assert_eq!(
        partial.err(),
        Some(PrepareError::StructuralEditSplitsRangeReference {
            formula_address: sum,
        })
    );
    Ok(())
}

#[test]
fn ranges_are_rejected_outside_reference_aware_function_arguments() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let root_range = formula(range_node(0, 0, 0, 1, 0))?;
    let error = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: address(0, 1)?,
            formula: root_range,
        },
        epoch(2)?,
    );
    assert_eq!(
        error.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::UnsupportedRangeReference {
                node: FormulaNodeId::new(0),
            }
        ))
    );
    Ok(())
}
