//! Black-box contracts for formula commands and retained presentation.

use std::error::Error;
use std::sync::Arc;

use msheet_next_formula::{
    AxisReference, BinaryOperator, FormulaArgument, FormulaFunctionId, FormulaIrVersion,
    FormulaNode, FormulaNodeId, FormulaNodeKind, FormulaPresentation, LosslessFormulaSyntax,
    ParsedCellReference, ParsedFormula, ParsedReference, ParsedSheetReference, PresentationOrigin,
    ReferenceKernelFormulaError, SyntaxToken, SyntaxTokenRole, UnaryOperator,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, Change, CommandResult, PrepareError, SheetName,
    WorkbookCommand, WorkbookEngine, WorkbookVersion, Worksheet,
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
    epoch_with_seed(token, u8::try_from(token)?)
}

fn epoch_with_seed(token: u128, seed_byte: u8) -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(token)?,
        i64::try_from(token)?,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([seed_byte; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn rand_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::RAND,
                arguments: Vec::new(),
            },
        ),
    )?)
}

fn rand_difference_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Binary {
                operator: BinaryOperator::Subtract,
                left: Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Function {
                        function_id: FormulaFunctionId::RAND,
                        arguments: Vec::new(),
                    },
                )),
                right: Box::new(FormulaNode::new(
                    FormulaNodeId::new(1),
                    FormulaNodeKind::Function {
                        function_id: FormulaFunctionId::RAND,
                        arguments: Vec::new(),
                    },
                )),
            },
        ),
    )?)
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

fn number_bits(value: Option<&ScalarValue>) -> Option<u64> {
    match value {
        Some(ScalarValue::Number(value)) => Some(value.get().to_bits()),
        _ => None,
    }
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

fn scalar_formula(value: f64) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        scalar(0, value)?,
    )?)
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

fn reference_sum(left: (u32, u32), right: (u32, u32)) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Binary {
                operator: BinaryOperator::Add,
                left: Box::new(reference_node(0, left.0, left.1)),
                right: Box::new(reference_node(1, right.0, right.1)),
            },
        ),
    )?)
}

fn relative_precedent_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                ParsedSheetReference::Current,
                AxisReference::Relative(-1),
                AxisReference::Relative(0),
            ))),
        ),
    )?)
}

fn retained_relative_precedent(spacing: &str) -> Result<LosslessFormulaSyntax, Box<dyn Error>> {
    Ok(LosslessFormulaSyntax::new(vec![
        SyntaxToken::new(SyntaxTokenRole::Punctuation, "=", None)?,
        SyntaxToken::new(SyntaxTokenRole::Trivia, spacing, None)?,
        SyntaxToken::new(
            SyntaxTokenRole::Reference,
            "R[-1]C",
            Some(FormulaNodeId::new(0)),
        )?,
    ])?)
}

fn reference_plus_number(
    reference: (u32, u32),
    value: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Binary {
                operator: BinaryOperator::Add,
                left: Box::new(reference_node(0, reference.0, reference.1)),
                right: Box::new(scalar(1, value)?),
            },
        ),
    )?)
}

fn nested_unary_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(4),
            FormulaNodeKind::Unary {
                operator: UnaryOperator::Negate,
                operand: Box::new(FormulaNode::new(
                    FormulaNodeId::new(3),
                    FormulaNodeKind::Unary {
                        operator: UnaryOperator::Percent,
                        operand: Box::new(FormulaNode::new(
                            FormulaNodeId::new(2),
                            FormulaNodeKind::Binary {
                                operator: BinaryOperator::Add,
                                left: Box::new(scalar(0, 4.0)?),
                                right: Box::new(scalar(1, 2.0)?),
                            },
                        )),
                    },
                )),
            },
        ),
    )?)
}

fn unary_text_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Unary {
                operator: UnaryOperator::Positive,
                operand: Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Scalar(ScalarValue::Text(String::from("not a number"))),
                )),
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

fn publish_rand_fixture(
    engine: &mut WorkbookEngine,
    reverse_command_order: bool,
) -> Result<WorkbookVersion, Box<dyn Error>> {
    let mut commands = vec![
        WorkbookCommand::SetCellFormula {
            address: address(0, 0)?,
            formula: rand_formula()?,
            presentation: None,
        },
        WorkbookCommand::SetCellFormula {
            address: address(9, 9)?,
            formula: rand_formula()?,
            presentation: None,
        },
        WorkbookCommand::SetCellFormula {
            address: address(10, 10)?,
            formula: rand_difference_formula()?,
            presentation: None,
        },
    ];
    if reverse_command_order {
        commands.reverse();
    }
    let prepared =
        engine.prepare_command(WorkbookCommand::Batch { commands }, epoch_with_seed(2, 7)?)?;
    Ok(engine.publish(prepared)?.version().clone())
}

fn stored_formula(
    version: &WorkbookVersion,
    address: CellAddress,
) -> Result<(&Arc<msheet_next_formula::Formula>, &FormulaPresentation), Box<dyn Error>> {
    match version.canonical().cell(address) {
        Some(CellContent::Formula {
            formula,
            presentation,
        }) => Ok((formula, presentation)),
        Some(CellContent::Literal(_)) | None => Err("formula content was not stored".into()),
    }
}

fn assert_formula_context(
    version: &WorkbookVersion,
    formula: CellAddress,
    precedent: CellAddress,
    expected: &ScalarValue,
) {
    assert_eq!(version.precedents(formula), &[precedent]);
    assert_eq!(version.calculation().cell_value(formula), Some(expected));
}

#[test]
fn parsed_formula_preserves_lossless_presentation_and_calculates() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(2, 3)?;
    let formula: ParsedFormula = binary(BinaryOperator::Add, 1.0, 2.0)?;
    let presentation = retained_sum()?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: target,
            formula,
            presentation: Some(presentation.clone()),
        },
        2,
    )?;

    let Some(CellContent::Formula {
        formula,
        presentation: stored,
    }) = publication.version().canonical().cell(target)
    else {
        return Err("formula content was not stored".into());
    };
    assert_eq!(
        formula.semantic_contract(),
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
fn equivalent_relative_formulas_share_storage_without_sharing_context_or_presentation()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let left_source = address(0, 0)?;
    let right_source = address(0, 2)?;
    let left_formula = address(1, 0)?;
    let right_formula = address(1, 2)?;
    let left_presentation = retained_relative_precedent(" ")?;
    let right_presentation = retained_relative_precedent("  ")?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: left_source,
                    value: number(10.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: right_source,
                    value: number(20.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: left_formula,
                    formula: relative_precedent_formula()?,
                    presentation: Some(left_presentation.clone()),
                },
                WorkbookCommand::SetCellFormula {
                    address: right_formula,
                    formula: relative_precedent_formula()?,
                    presentation: Some(right_presentation.clone()),
                },
            ],
        },
        2,
    )?;
    let retained = publication.version().clone();
    let (left_stored, left_stored_presentation) = stored_formula(&retained, left_formula)?;
    let (right_stored, right_stored_presentation) = stored_formula(&retained, right_formula)?;

    assert_eq!(left_stored, right_stored);
    assert!(Arc::ptr_eq(left_stored, right_stored));
    assert_eq!(left_stored_presentation.syntax(), &left_presentation);
    assert_eq!(right_stored_presentation.syntax(), &right_presentation);
    assert_formula_context(&retained, left_formula, left_source, &number(10.0)?);
    assert_formula_context(&retained, right_formula, right_source, &number(20.0)?);

    let replacement = publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: left_formula,
            value: number(99.0)?,
        },
        3,
    )?;
    let (current_right, current_right_presentation) =
        stored_formula(replacement.version(), right_formula)?;

    assert!(Arc::ptr_eq(right_stored, current_right));
    assert_eq!(current_right_presentation.syntax(), &right_presentation);
    assert_formula_context(
        replacement.version(),
        right_formula,
        right_source,
        &number(20.0)?,
    );
    assert_eq!(
        retained.calculation().cell_value(left_formula),
        Some(&number(10.0)?)
    );
    Ok(())
}

#[test]
fn converging_formula_dag_is_not_classified_as_circular() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let a1 = address(0, 0)?;
    let b1 = address(0, 1)?;
    let c1 = address(0, 2)?;
    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: a1,
                    formula: reference_sum((0, 1), (0, 2))?,
                    presentation: None,
                },
                WorkbookCommand::SetCellFormula {
                    address: b1,
                    formula: reference_plus_number((0, 2), 1.0)?,
                    presentation: None,
                },
                WorkbookCommand::SetCellFormula {
                    address: c1,
                    formula: scalar_formula(1.0)?,
                    presentation: None,
                },
            ],
        },
        2,
    )?;

    let calculation = publication.version().calculation();
    assert_eq!(calculation.cell_value(a1), Some(&number(3.0)?));
    assert_eq!(calculation.cell_value(b1), Some(&number(2.0)?));
    assert_eq!(calculation.cell_value(c1), Some(&number(1.0)?));
    Ok(())
}

#[test]
fn same_epoch_precedent_edit_reports_changed_dependent_calculation() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let precedent = address(0, 0)?;
    let dependent = address(0, 1)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: precedent,
                    value: number(1.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: dependent,
                    formula: reference_plus_number((0, 0), 1.0)?,
                    presentation: None,
                },
            ],
        },
        2,
    )?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: precedent,
            value: number(7.0)?,
        },
        2,
    )?;
    let calculated_changes = publication
        .change_set()
        .changes()
        .iter()
        .filter(|change| matches!(change, Change::CalculatedCellChanged { .. }))
        .cloned()
        .collect::<Vec<_>>();

    assert_eq!(
        calculated_changes,
        vec![
            Change::CalculatedCellChanged {
                address: precedent,
                previous: Some(number(1.0)?),
                next: Some(number(7.0)?),
            },
            Change::CalculatedCellChanged {
                address: dependent,
                previous: Some(number(2.0)?),
                next: Some(number(8.0)?),
            },
        ]
    );
    assert!(publication.change_set().changes().iter().all(|change| {
        !matches!(change, Change::CellChanged { address, .. } if *address == dependent)
            && !matches!(change, Change::Recalculated { .. })
    }));
    Ok(())
}

#[test]
fn parsed_arithmetic_generates_presentation_and_spreadsheet_errors() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let quotient = address(0, 0)?;
    let power = address(0, 1)?;
    let nested_unary = address(0, 2)?;
    let type_error = address(0, 3)?;
    let quotient_formula: ParsedFormula = binary(BinaryOperator::Divide, 7.0, 0.0)?;
    let power_formula: ParsedFormula = binary(BinaryOperator::Power, 2.0, 3.0)?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: quotient,
                    formula: quotient_formula,
                    presentation: None,
                },
                WorkbookCommand::SetCellFormula {
                    address: power,
                    formula: power_formula,
                    presentation: None,
                },
                WorkbookCommand::SetCellFormula {
                    address: nested_unary,
                    formula: nested_unary_formula()?,
                    presentation: None,
                },
                WorkbookCommand::SetCellFormula {
                    address: type_error,
                    formula: unary_text_formula()?,
                    presentation: None,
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
    assert_eq!(
        publication.version().calculation().cell_value(nested_unary),
        Some(&number(-0.06)?)
    );
    assert_eq!(
        publication.version().calculation().cell_value(type_error),
        Some(&ScalarValue::Error(SpreadsheetError::Value))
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
    let final_formula: ParsedFormula = binary(BinaryOperator::Multiply, 3.0, 4.0)?;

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
                    formula: final_formula.clone(),
                    presentation: None,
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
            next: Some(CellContent::Formula { .. }),
        } if *address == formula_cell
    ));
    assert_eq!(publication.version().canonical().cell(literal_cell), None);
    assert_eq!(
        publication.version().calculation().cell_value(formula_cell),
        Some(&number(12.0)?)
    );
    Ok(())
}

#[test]
fn direct_reference_in_a_batch_is_supported() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let literal = address(6, 0)?;
    let formula_target = address(6, 1)?;
    let reference = ParsedReference::Cell(ParsedCellReference::new(
        ParsedSheetReference::Current,
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    ));
    let formula = ParsedFormula::new(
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
                    formula,
                    presentation: None,
                },
            ],
        },
        epoch(2)?,
    );

    let publication = engine.publish(prepared?)?;
    assert_eq!(engine.current_version().canonical().cell(literal), None);
    assert!(
        engine
            .current_version()
            .canonical()
            .cell(formula_target)
            .is_some()
    );
    assert_eq!(
        publication
            .version()
            .calculation()
            .cell_value(formula_target),
        Some(&ScalarValue::Blank)
    );
    Ok(())
}

#[test]
fn unsupported_functions_and_non_arithmetic_operators_fail_candidate_validation()
-> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let target = address(7, 0)?;
    let function = ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::new(99)?,
                arguments: Vec::<FormulaArgument<ParsedReference>>::new(),
            },
        ),
    )?;
    let concatenation: ParsedFormula = binary(BinaryOperator::Concatenate, 1.0, 2.0)?;

    let function_error = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: target,
            formula: function,
            presentation: None,
        },
        epoch(2)?,
    );
    let operator_error = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: target,
            formula: concatenation,
            presentation: None,
        },
        epoch(2)?,
    );

    assert_eq!(
        function_error.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::Function {
                node: FormulaNodeId::new(0),
                function_id: FormulaFunctionId::new(99)?,
            }
        ))
    );
    assert_eq!(
        operator_error.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::UnsupportedBinaryOperator {
                node: FormulaNodeId::new(2),
                operator: BinaryOperator::Concatenate,
            }
        ))
    );
    Ok(())
}

#[test]
fn rand_values_use_occurrence_keys_not_command_order() -> Result<(), Box<dyn Error>> {
    let lower = address(0, 0)?;
    let higher = address(9, 9)?;
    let nested = address(10, 10)?;
    let mut reverse_command_engine = engine()?;
    let reverse = publish_rand_fixture(&mut reverse_command_engine, true)?;
    let reverse_lower = reverse.calculation().cell_value(lower).cloned();
    let reverse_higher = reverse.calculation().cell_value(higher).cloned();
    let reverse_nested = reverse.calculation().cell_value(nested).cloned();
    assert_ne!(reverse_lower, reverse_higher);
    assert_eq!(
        number_bits(reverse_lower.as_ref()),
        Some(0x3fef_17ef_64e2_b9a9)
    );
    assert_eq!(
        number_bits(reverse_higher.as_ref()),
        Some(0x3fc4_7185_e32a_c82c)
    );
    assert_eq!(
        number_bits(reverse_nested.as_ref()),
        Some(0x3fe8_db3d_382a_f033)
    );
    let Some(CellContent::Formula { presentation, .. }) = reverse.canonical().cell(lower) else {
        return Err("RAND formula content was not stored".into());
    };
    assert_eq!(presentation.syntax().source(), "=RAND()");

    let mut forward_command_engine = engine()?;
    let forward = publish_rand_fixture(&mut forward_command_engine, false)?;
    assert_eq!(
        forward.calculation().cell_value(lower),
        reverse_lower.as_ref()
    );
    assert_eq!(
        forward.calculation().cell_value(higher),
        reverse_higher.as_ref()
    );
    assert_eq!(
        forward.calculation().cell_value(nested),
        reverse_nested.as_ref()
    );
    Ok(())
}

#[test]
fn unrelated_rand_edits_do_not_shift_an_existing_occurrence() -> Result<(), Box<dyn Error>> {
    let earlier = address(0, 0)?;
    let retained = address(9, 9)?;
    let mut engine = engine()?;
    let first = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: retained,
            formula: rand_formula()?,
            presentation: None,
        },
        epoch_with_seed(2, 7)?,
    )?;
    let first = engine.publish(first)?;
    let retained_value = first.version().calculation().cell_value(retained).cloned();

    let inserted = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: earlier,
            formula: rand_formula()?,
            presentation: None,
        },
        epoch_with_seed(3, 7)?,
    )?;
    let inserted = engine.publish(inserted)?;

    assert_eq!(
        inserted.version().calculation().cell_value(retained),
        retained_value.as_ref()
    );
    assert_ne!(
        inserted.version().calculation().cell_value(earlier),
        retained_value.as_ref()
    );
    Ok(())
}

#[test]
fn rand_recalculation_and_restoration_follow_the_recorded_seed() -> Result<(), Box<dyn Error>> {
    let lower = address(0, 0)?;
    let mut engine = engine()?;
    let retained = publish_rand_fixture(&mut engine, false)?;
    let retained_value = retained.calculation().cell_value(lower).cloned();

    let same_seed = engine.prepare_command(WorkbookCommand::Recalculate, epoch_with_seed(3, 7)?)?;
    let same_seed = engine.publish(same_seed)?;
    assert_eq!(
        same_seed.version().calculation().cell_value(lower),
        retained_value.as_ref()
    );
    assert!(
        same_seed
            .change_set()
            .changes()
            .iter()
            .all(|change| !matches!(change, Change::CalculatedCellChanged { .. }))
    );
    let different_seed =
        engine.prepare_command(WorkbookCommand::Recalculate, epoch_with_seed(4, 8)?)?;
    let different_seed = engine.publish(different_seed)?;
    assert_ne!(
        different_seed.version().calculation().cell_value(lower),
        retained_value.as_ref()
    );
    assert!(different_seed.change_set().changes().iter().any(|change| {
        matches!(
            change,
            Change::CalculatedCellChanged { address, .. } if *address == lower
        )
    }));

    let restoration = engine.prepare_restoration(&retained)?;
    let restored = engine.publish_restoration(restoration)?;
    assert_eq!(restored.version().calculation(), retained.calculation());
    Ok(())
}

#[test]
fn rand_rejects_arguments_without_changing_the_runtime() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let retained = engine.current_version();
    let formula = ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::RAND,
                arguments: vec![FormulaArgument::Expression(Box::new(scalar(0, 1.0)?))],
            },
        ),
    )?;

    let result = engine.prepare_command(
        WorkbookCommand::SetCellFormula {
            address: address(0, 0)?,
            formula,
            presentation: None,
        },
        epoch(2)?,
    );

    assert_eq!(
        result.err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::InvalidFunctionArity {
                node: FormulaNodeId::new(1),
                function_id: FormulaFunctionId::RAND,
                expected: 0,
                actual: 1,
            }
        ))
    );
    assert_eq!(engine.current_version().id(), retained.id());
    Ok(())
}

#[test]
fn later_formula_and_literal_edits_cannot_affect_a_retained_formula_version()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(8, 8)?;
    let first_formula: ParsedFormula = binary(BinaryOperator::Subtract, 10.0, 3.0)?;
    let first = publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: target,
            formula: first_formula.clone(),
            presentation: None,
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
        Some(CellContent::Formula { .. })
    ));
    assert_eq!(
        retained.calculation().cell_value(target),
        Some(&number(7.0)?)
    );
    assert_eq!(retained.calculation().version_id(), retained.id());
    assert_eq!(engine.current_version().canonical().cell(target), None);
    Ok(())
}
