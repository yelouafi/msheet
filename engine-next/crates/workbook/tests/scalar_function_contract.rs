//! Black-box contracts for the first Phase 3 scalar function family.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedCellReference, ParsedFormula, ParsedReference,
    ParsedSheetReference, ReferenceKernelFormulaError,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, PrepareError, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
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
        DeterministicRandomSeed::new([u8::try_from(token)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    Ok(WorkbookEngine::new(
        RuntimeId::new(41)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings()?,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn scalar_node(id: usize, value: f64) -> Result<FormulaNode<ParsedReference>, Box<dyn Error>> {
    Ok(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Scalar(number(value)?),
    ))
}

fn reference_node(id: usize, row: u32, column: u32) -> FormulaNode<ParsedReference> {
    FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
            ParsedSheetReference::Current,
            AxisReference::Absolute(row),
            AxisReference::Absolute(column),
        ))),
    )
}

fn function_formula(
    function_id: FormulaFunctionId,
    arguments: Vec<FormulaArgument<ParsedReference>>,
    root_id: usize,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(root_id),
            FormulaNodeKind::Function {
                function_id,
                arguments,
            },
        ),
    )?)
}

fn unary_literal(
    function_id: FormulaFunctionId,
    value: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    function_formula(
        function_id,
        vec![FormulaArgument::Expression(Box::new(scalar_node(
            0, value,
        )?))],
        1,
    )
}

fn round_formula(value: f64, digits: f64) -> Result<ParsedFormula, Box<dyn Error>> {
    function_formula(
        FormulaFunctionId::ROUND,
        vec![
            FormulaArgument::Expression(Box::new(scalar_node(0, value)?)),
            FormulaArgument::Expression(Box::new(scalar_node(1, digits)?)),
        ],
        2,
    )
}

#[test]
fn scalar_math_evaluates_and_prints_from_stable_metadata() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let abs = address(0, 0)?;
    let sign = address(0, 1)?;
    let sqrt = address(0, 2)?;
    let round = address(0, 3)?;
    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: abs,
                    formula: unary_literal(FormulaFunctionId::ABS, -2.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: sign,
                    formula: unary_literal(FormulaFunctionId::SIGN, -0.000_01)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: sqrt,
                    formula: unary_literal(FormulaFunctionId::SQRT, 16.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: round,
                    formula: round_formula(-1.475, 2.0)?,
                },
            ],
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;
    let version = publication.version();

    assert_eq!(version.calculation().cell_value(abs), Some(&number(2.0)?));
    assert_eq!(version.calculation().cell_value(sign), Some(&number(-1.0)?));
    assert_eq!(version.calculation().cell_value(sqrt), Some(&number(4.0)?));
    assert_eq!(
        version.calculation().cell_value(round),
        Some(&number(-1.48)?)
    );
    assert_eq!(
        version.canonical().formula_text(abs),
        Some(String::from("=ABS(-2)"))
    );
    assert_eq!(
        version.canonical().formula_text(round),
        Some(String::from("=ROUND(-1.475,2)"))
    );
    Ok(())
}

#[test]
fn function_arguments_participate_in_dependencies_and_error_coercion() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    let source = address(1, 0)?;
    let absolute = address(1, 1)?;
    let square_root = address(1, 2)?;
    let text_source = address(1, 3)?;
    let text_absolute = address(1, 4)?;
    let absolute_formula = function_formula(
        FormulaFunctionId::ABS,
        vec![FormulaArgument::Expression(Box::new(reference_node(
            0, 1, 0,
        )))],
        1,
    )?;
    let text_formula = function_formula(
        FormulaFunctionId::ABS,
        vec![FormulaArgument::Expression(Box::new(reference_node(
            0, 1, 3,
        )))],
        1,
    )?;
    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source,
                    value: number(-16.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: text_source,
                    value: ScalarValue::Text(String::from("not numeric")),
                },
                WorkbookCommand::SetCellFormula {
                    address: absolute,
                    formula: absolute_formula,
                },
                WorkbookCommand::SetCellFormula {
                    address: square_root,
                    formula: unary_literal(FormulaFunctionId::SQRT, -16.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: text_absolute,
                    formula: text_formula,
                },
            ],
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;
    let version = publication.version();

    assert_eq!(version.precedents(absolute), &[source]);
    assert_eq!(version.dependents(source), &[absolute]);
    assert_eq!(
        version.calculation().cell_value(absolute),
        Some(&number(16.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(square_root),
        Some(&ScalarValue::Error(SpreadsheetError::Number))
    );
    assert_eq!(
        version.calculation().cell_value(text_absolute),
        Some(&ScalarValue::Error(SpreadsheetError::Value))
    );
    Ok(())
}

#[test]
fn metadata_enforces_exact_arity_and_required_positions() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let target = address(0, 0)?;
    let absent = function_formula(FormulaFunctionId::ABS, Vec::new(), 0)?;
    let omitted = function_formula(
        FormulaFunctionId::ROUND,
        vec![
            FormulaArgument::Expression(Box::new(scalar_node(0, 2.15)?)),
            FormulaArgument::Omitted,
        ],
        1,
    )?;

    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: target,
                    formula: absent,
                },
                epoch(2)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::InvalidFunctionArity {
                node: FormulaNodeId::new(0),
                function_id: FormulaFunctionId::ABS,
                expected: 1,
                actual: 0,
            }
        ))
    );
    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: target,
                    formula: omitted,
                },
                epoch(2)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::MissingRequiredFunctionArgument {
                node: FormulaNodeId::new(1),
                function_id: FormulaFunctionId::ROUND,
                argument_index: 1,
            }
        ))
    );
    Ok(())
}
