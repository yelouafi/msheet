//! Black-box contracts for the reference-free canonical-formula vertical.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, BinaryOperator, CanonicalFormula, FormulaArgument, FormulaFunctionId,
    FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind, LosslessFormulaSyntax,
    PresentationOrigin, ReferenceFreeFormulaError, SyntaxToken, SyntaxTokenRole,
    UnboundCellReference, UnboundFormula, UnboundReference, UnboundSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, Change, CommandResult, FormulaCommandInput, PrepareError,
    SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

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
        RuntimeId::new(10)?,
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

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn scalar<Target>(id: usize, value: f64) -> Result<FormulaNode<Target>, Box<dyn Error>> {
    Ok(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Scalar(number(value)?),
    ))
}

fn binary<Target>(
    operator: BinaryOperator,
    left: f64,
    right: f64,
) -> Result<msheet_next_formula::FormulaAst<Target>, Box<dyn Error>> {
    Ok(msheet_next_formula::FormulaAst::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Binary {
                operator,
                left: Box::new(scalar(0, left)?),
                right: Box::new(scalar(1, right)?),
            },
        ),
    )?)
}

fn retained_sum() -> Result<LosslessFormulaSyntax, Box<dyn Error>> {
    Ok(LosslessFormulaSyntax::new(vec![
        SyntaxToken::new(SyntaxTokenRole::Punctuation, "=", None)?,
        SyntaxToken::new(SyntaxTokenRole::Literal, "1", Some(FormulaNodeId::new(0)))?,
        SyntaxToken::new(SyntaxTokenRole::Trivia, " ", None)?,
        SyntaxToken::new(SyntaxTokenRole::Operator, "+", Some(FormulaNodeId::new(2)))?,
        SyntaxToken::new(SyntaxTokenRole::Trivia, "  ", None)?,
        SyntaxToken::new(SyntaxTokenRole::Literal, "2", Some(FormulaNodeId::new(1)))?,
    ])?)
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    epoch_token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let prepared = engine.prepare_command(command, epoch(epoch_token)?)?;
    Ok(engine.publish(prepared)?)
}

#[test]
fn unbound_formula_is_canonicalized_with_lossless_presentation_and_result()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(2, 3)?;
    let formula: UnboundFormula = binary(BinaryOperator::Add, 1.0, 2.0)?;
    let presentation = retained_sum()?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: target,
            input: FormulaCommandInput::unbound(formula, Some(presentation.clone())),
        },
        2,
    )?;

    let Some(CellContent::Formula {
        canonical,
        presentation: stored,
    }) = publication.version().canonical().cell(target)
    else {
        return Err("formula content was not stored".into());
    };
    assert_eq!(
        canonical.semantic_contract(),
        SemanticContractVersion::MsheetFormulaV1
    );
    assert_eq!(stored.origin(), PresentationOrigin::Preserved);
    assert_eq!(stored.syntax(), &presentation);
    assert_eq!(
        publication.version().calculation().cell_value(target),
        Some(&number(3.0)?)
    );
    assert_eq!(
        publication.command_result(),
        &CommandResult::CellFormulaSet { address: target }
    );
    assert_eq!(
        publication.version().calculation().version_id(),
        publication.version().id()
    );
    Ok(())
}

#[test]
fn direct_canonical_arithmetic_generates_presentation_and_spreadsheet_errors()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let quotient = address(0, 0)?;
    let power = address(0, 1)?;
    let quotient_formula: CanonicalFormula = binary(BinaryOperator::Divide, 7.0, 0.0)?;
    let power_formula: CanonicalFormula = binary(BinaryOperator::Power, 2.0, 3.0)?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: quotient,
                    input: FormulaCommandInput::canonical(quotient_formula, None),
                },
                WorkbookCommand::SetCellFormula {
                    address: power,
                    input: FormulaCommandInput::canonical(power_formula, None),
                },
            ],
        },
        2,
    )?;

    assert_eq!(
        publication.version().calculation().cell_value(quotient),
        Some(&ScalarValue::Error(SpreadsheetError::DivisionByZero))
    );
    assert_eq!(
        publication.version().calculation().cell_value(power),
        Some(&number(8.0)?)
    );
    let Some(CellContent::Formula { presentation, .. }) =
        publication.version().canonical().cell(power)
    else {
        return Err("formula content was not stored".into());
    };
    assert_eq!(presentation.origin(), PresentationOrigin::Generated);
    assert_eq!(presentation.syntax().source(), "=(2^3)");
    Ok(())
}

#[test]
fn mixed_batches_are_atomic_and_formula_writes_coalesce_base_to_final() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    let formula_cell = address(4, 0)?;
    let literal_cell = address(4, 1)?;
    let final_formula: CanonicalFormula = binary(BinaryOperator::Multiply, 3.0, 4.0)?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: formula_cell,
                    value: ScalarValue::Boolean(true),
                },
                WorkbookCommand::ClearCell {
                    address: formula_cell,
                },
                WorkbookCommand::SetCellFormula {
                    address: formula_cell,
                    input: FormulaCommandInput::canonical(final_formula.clone(), None),
                },
                WorkbookCommand::SetCellLiteral {
                    address: literal_cell,
                    value: ScalarValue::Text(String::from("temporary")),
                },
                WorkbookCommand::ClearCell {
                    address: literal_cell,
                },
            ],
        },
        2,
    )?;

    let cell_changes: Vec<_> = publication
        .change_set()
        .changes()
        .iter()
        .filter(|change| matches!(change, Change::CellChanged { .. }))
        .collect();
    assert_eq!(cell_changes.len(), 1);
    assert!(matches!(
        cell_changes[0],
        Change::CellChanged {
            address,
            previous: None,
            next: Some(CellContent::Formula { canonical, .. }),
        } if *address == formula_cell && canonical == &final_formula
    ));
    assert_eq!(publication.version().canonical().cell(literal_cell), None);
    assert_eq!(
        publication.version().calculation().cell_value(formula_cell),
        Some(&number(12.0)?)
    );
    Ok(())
}

#[test]
fn unsupported_formula_in_a_batch_discards_prior_literal_and_clear_writes()
-> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let literal = address(6, 0)?;
    let formula_target = address(6, 1)?;
    let retained = engine.current_version();
    let reference = UnboundReference::Cell(UnboundCellReference::new(
        UnboundSheetReference::Current,
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    ));
    let formula = UnboundFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?;

    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: literal,
                    value: ScalarValue::Boolean(true),
                },
                WorkbookCommand::ClearCell { address: literal },
                WorkbookCommand::SetCellFormula {
                    address: formula_target,
                    input: FormulaCommandInput::unbound(formula, None),
                },
            ],
        },
        epoch(2)?,
    );

    assert_eq!(
        prepared.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceFreeFormulaError::Reference {
                node: FormulaNodeId::new(0),
            }
        ))
    );
    assert_eq!(engine.current_version().id(), retained.id());
    assert_eq!(engine.current_version().canonical().cell(literal), None);
    assert_eq!(
        engine.current_version().canonical().cell(formula_target),
        None
    );
    Ok(())
}

#[test]
fn functions_and_non_arithmetic_operators_fail_candidate_validation() -> Result<(), Box<dyn Error>>
{
    let engine = engine()?;
    let target = address(7, 0)?;
    let function = UnboundFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::new(1)?,
                arguments: Vec::<FormulaArgument<UnboundReference>>::new(),
            },
        ),
    )?;
    let concatenation: CanonicalFormula = binary(BinaryOperator::Concatenate, 1.0, 2.0)?;

    let function_error = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: target,
            input: FormulaCommandInput::unbound(function, None),
        },
        epoch(2)?,
    );
    let operator_error = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: target,
            input: FormulaCommandInput::canonical(concatenation, None),
        },
        epoch(2)?,
    );

    assert_eq!(
        function_error.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceFreeFormulaError::Function {
                node: FormulaNodeId::new(0),
            }
        ))
    );
    assert_eq!(
        operator_error.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceFreeFormulaError::UnsupportedBinaryOperator {
                node: FormulaNodeId::new(2),
                operator: BinaryOperator::Concatenate,
            }
        ))
    );
    Ok(())
}

#[test]
fn later_formula_and_literal_edits_cannot_affect_a_retained_formula_version()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(8, 8)?;
    let first_formula: CanonicalFormula = binary(BinaryOperator::Subtract, 10.0, 3.0)?;
    let first = publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: target,
            input: FormulaCommandInput::canonical(first_formula.clone(), None),
        },
        2,
    )?;
    let retained = first.version().clone();

    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Text(String::from("later")),
        },
        3,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::ClearCell { address: target },
        4,
    )?;

    assert!(matches!(
        retained.canonical().cell(target),
        Some(CellContent::Formula { canonical, .. }) if canonical == &first_formula
    ));
    assert_eq!(
        retained.calculation().cell_value(target),
        Some(&number(7.0)?)
    );
    assert_eq!(retained.calculation().version_id(), retained.id());
    assert_eq!(engine.current_version().canonical().cell(target), None);
    Ok(())
}
