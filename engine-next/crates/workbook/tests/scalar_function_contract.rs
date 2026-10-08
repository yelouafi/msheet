//! Black-box contracts for migrated Phase 3 scalar function families.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionArity, FormulaFunctionId, FormulaIrVersion,
    FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedCellReference, ParsedFormula,
    ParsedReference, ParsedSheetReference, ReferenceKernelFormulaError,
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
    binary_literal(FormulaFunctionId::ROUND, value, digits)
}

fn binary_literal(
    function_id: FormulaFunctionId,
    left: f64,
    right: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    function_formula(
        function_id,
        vec![
            FormulaArgument::Expression(Box::new(scalar_node(0, left)?)),
            FormulaArgument::Expression(Box::new(scalar_node(1, right)?)),
        ],
        2,
    )
}

fn omitted_optional_literal(
    function_id: FormulaFunctionId,
    value: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    function_formula(
        function_id,
        vec![
            FormulaArgument::Expression(Box::new(scalar_node(0, value)?)),
            FormulaArgument::Omitted,
        ],
        1,
    )
}

fn set_formula(address: CellAddress, formula: ParsedFormula) -> WorkbookCommand {
    WorkbookCommand::SetCellFormula { address, formula }
}

#[test]
fn exponential_and_logarithm_family_evaluates_through_the_workbook() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let pi = address(5, 0)?;
    let exp = address(5, 1)?;
    let ln = address(5, 2)?;
    let log10 = address(5, 3)?;
    let log = address(5, 4)?;
    let default_log = address(5, 5)?;
    let omitted_log = address(5, 6)?;
    let invalid_ln = address(5, 7)?;
    let invalid_base = address(5, 8)?;
    let overflow = address(5, 9)?;
    let omitted_log_formula = omitted_optional_literal(FormulaFunctionId::LOG, 1000.0)?;
    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_formula(pi, function_formula(FormulaFunctionId::PI, Vec::new(), 0)?),
                set_formula(exp, unary_literal(FormulaFunctionId::EXP, 2.0)?),
                set_formula(ln, unary_literal(FormulaFunctionId::LN, 1.0)?),
                set_formula(log10, unary_literal(FormulaFunctionId::LOG10, 100_000.0)?),
                set_formula(log, binary_literal(FormulaFunctionId::LOG, 8.0, 2.0)?),
                set_formula(default_log, unary_literal(FormulaFunctionId::LOG, 1000.0)?),
                set_formula(omitted_log, omitted_log_formula),
                set_formula(invalid_ln, unary_literal(FormulaFunctionId::LN, 0.0)?),
                set_formula(
                    invalid_base,
                    binary_literal(FormulaFunctionId::LOG, 10.0, 1.0)?,
                ),
                set_formula(overflow, unary_literal(FormulaFunctionId::EXP, 1000.0)?),
            ],
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;
    let version = publication.version();

    for (address, expected) in [
        (pi, number(std::f64::consts::PI)?),
        (exp, number(2.0_f64.exp())?),
        (ln, number(0.0)?),
        (log10, number(5.0)?),
        (log, number(3.0)?),
        (default_log, number(3.0)?),
        (omitted_log, ScalarValue::Error(SpreadsheetError::Number)),
        (invalid_ln, ScalarValue::Error(SpreadsheetError::Number)),
        (
            invalid_base,
            ScalarValue::Error(SpreadsheetError::DivisionByZero),
        ),
        (overflow, ScalarValue::Error(SpreadsheetError::Number)),
    ] {
        assert_eq!(version.calculation().cell_value(address), Some(&expected));
    }
    assert_eq!(
        version.canonical().formula_text(pi),
        Some(String::from("=PI()"))
    );
    assert_eq!(
        version.canonical().formula_text(default_log),
        Some(String::from("=LOG(1000)"))
    );
    assert_eq!(
        version.canonical().formula_text(omitted_log),
        Some(String::from("=LOG(1000,)"))
    );
    Ok(())
}

#[test]
fn integer_remainder_and_power_family_evaluates_through_the_workbook() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    let int = address(3, 0)?;
    let trunc_default = address(3, 1)?;
    let trunc_digits = address(3, 2)?;
    let modulo = address(3, 3)?;
    let power = address(3, 4)?;
    let invalid_power = address(3, 5)?;
    let zero_divisor = address(3, 6)?;
    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: int,
                    formula: unary_literal(FormulaFunctionId::INT, -8.9)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: trunc_default,
                    formula: unary_literal(FormulaFunctionId::TRUNC, -8.9)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: trunc_digits,
                    formula: binary_literal(FormulaFunctionId::TRUNC, 31_415.926_54, -2.9)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: modulo,
                    formula: binary_literal(FormulaFunctionId::MOD, 3.0, -2.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: power,
                    formula: binary_literal(FormulaFunctionId::POWER, 2.0, 10.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: invalid_power,
                    formula: binary_literal(FormulaFunctionId::POWER, -1.0, 0.5)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: zero_divisor,
                    formula: binary_literal(FormulaFunctionId::MOD, 5.0, 0.0)?,
                },
            ],
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;
    let version = publication.version();

    assert_eq!(version.calculation().cell_value(int), Some(&number(-9.0)?));
    assert_eq!(
        version.calculation().cell_value(trunc_default),
        Some(&number(-8.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(trunc_digits),
        Some(&number(31_400.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(modulo),
        Some(&number(-1.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(power),
        Some(&number(1024.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(invalid_power),
        Some(&ScalarValue::Error(SpreadsheetError::Number))
    );
    assert_eq!(
        version.calculation().cell_value(zero_divisor),
        Some(&ScalarValue::Error(SpreadsheetError::DivisionByZero))
    );
    assert_eq!(
        version.canonical().formula_text(trunc_default),
        Some(String::from("=TRUNC(-8.9)"))
    );
    assert_eq!(
        version.canonical().formula_text(modulo),
        Some(String::from("=MOD(3,-2)"))
    );
    Ok(())
}

#[test]
fn trunc_accepts_an_omitted_optional_digits_position() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(4, 0)?;
    let formula = function_formula(
        FormulaFunctionId::TRUNC,
        vec![
            FormulaArgument::Expression(Box::new(scalar_node(0, 2.5678)?)),
            FormulaArgument::Omitted,
        ],
        1,
    )?;
    let prepared = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: target,
            formula,
        },
        epoch(2)?,
    )?;
    let publication = engine.publish(prepared)?;

    assert_eq!(
        publication.version().calculation().cell_value(target),
        Some(&number(2.0)?)
    );
    assert_eq!(
        publication.version().canonical().formula_text(target),
        Some(String::from("=TRUNC(2.5678,)"))
    );
    Ok(())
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
                expected: FormulaFunctionArity::Exact(1),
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

#[test]
fn metadata_enforces_optional_arity_and_its_required_prefix() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let target = address(0, 0)?;
    let absent_trunc = function_formula(FormulaFunctionId::TRUNC, Vec::new(), 0)?;
    let omitted_trunc_number =
        function_formula(FormulaFunctionId::TRUNC, vec![FormulaArgument::Omitted], 0)?;

    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: target,
                    formula: absent_trunc,
                },
                epoch(2)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::InvalidFunctionArity {
                node: FormulaNodeId::new(0),
                function_id: FormulaFunctionId::TRUNC,
                expected: FormulaFunctionArity::Inclusive {
                    minimum: 1,
                    maximum: 2,
                },
                actual: 0,
            }
        ))
    );
    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: target,
                    formula: omitted_trunc_number,
                },
                epoch(2)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::MissingRequiredFunctionArgument {
                node: FormulaNodeId::new(0),
                function_id: FormulaFunctionId::TRUNC,
                argument_index: 0,
            }
        ))
    );
    Ok(())
}
