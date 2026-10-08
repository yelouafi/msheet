//! Black-box contracts for bounded literal exact-mode `MATCH`.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionArity, FormulaFunctionId, FormulaIrVersion,
    FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedCellReference, ParsedFormula,
    ParsedRangeReference, ParsedReference, ParsedSheetReference, ReferenceKernelFormulaError,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetError, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings,
    WorkbookVersionId,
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
        RuntimeId::new(96)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn scalar_node(id: usize, value: ScalarValue) -> FormulaNode<ParsedReference> {
    FormulaNode::new(FormulaNodeId::new(id), FormulaNodeKind::Scalar(value))
}

fn cell_node(id: usize, row: u32, column: u32) -> FormulaNode<ParsedReference> {
    FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
            ParsedSheetReference::Current,
            AxisReference::Absolute(row),
            AxisReference::Absolute(column),
        ))),
    )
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

fn formula(root: FormulaNode<ParsedReference>) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        root,
    )?)
}

fn match_node(
    id: usize,
    lookup_value: FormulaNode<ParsedReference>,
    lookup_source: FormulaNode<ParsedReference>,
    match_type: FormulaNode<ParsedReference>,
) -> FormulaNode<ParsedReference> {
    FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::MATCH,
            arguments: vec![
                FormulaArgument::Expression(Box::new(lookup_value)),
                FormulaArgument::Expression(Box::new(lookup_source)),
                FormulaArgument::Expression(Box::new(match_type)),
            ],
        },
    )
}

fn match_formula(
    lookup_value: FormulaNode<ParsedReference>,
    lookup_source: FormulaNode<ParsedReference>,
    match_type: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    formula(match_node(
        3,
        lookup_value,
        lookup_source,
        scalar_node(2, number(match_type)?),
    ))
}

fn index_match_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    let matched = match_node(
        4,
        cell_node(1, 0, 3),
        range_node(2, 0, 0, 2, 0),
        scalar_node(3, number(0.0)?),
    );
    formula(FormulaNode::new(
        FormulaNodeId::new(5),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::INDEX,
            arguments: vec![
                FormulaArgument::Expression(Box::new(range_node(0, 0, 1, 2, 1))),
                FormulaArgument::Expression(Box::new(matched)),
            ],
        },
    ))
}

fn set_literal(
    row: u32,
    column: u32,
    value: ScalarValue,
) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::SetCellLiteral {
        address: address(row, column)?,
        value,
    })
}

#[test]
fn exact_match_returns_first_positions_for_vertical_and_horizontal_vectors()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let text_match = address(0, 5)?;
    let number_match = address(1, 5)?;
    let missing = address(2, 5)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, ScalarValue::Text(String::from("Bananas")))?,
                set_literal(1, 0, ScalarValue::Text(String::from("Apples")))?,
                set_literal(2, 0, ScalarValue::Text(String::from("BANANAS")))?,
                set_literal(0, 1, number(10.0)?)?,
                set_literal(0, 2, number(20.0)?)?,
                set_literal(0, 3, number(30.0)?)?,
                WorkbookCommand::SetCellFormula {
                    address: text_match,
                    formula: match_formula(
                        scalar_node(0, ScalarValue::Text(String::from("bananas"))),
                        range_node(1, 0, 0, 2, 0),
                        0.0,
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: number_match,
                    formula: match_formula(
                        scalar_node(0, number(20.0)?),
                        range_node(1, 0, 1, 0, 3),
                        0.0,
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: missing,
                    formula: match_formula(
                        scalar_node(0, ScalarValue::Text(String::from("missing"))),
                        range_node(1, 0, 0, 2, 0),
                        0.0,
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let version = publication.version();
    assert_eq!(
        version.calculation().cell_value(text_match),
        Some(&number(1.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(number_match),
        Some(&number(2.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(missing),
        Some(&ScalarValue::Error(SpreadsheetError::NotAvailable))
    );
    assert_eq!(
        version.range_precedents(text_match),
        &[CellRange::new(
            SheetId::new(1)?,
            CellCoordinate::new(0, 0),
            CellCoordinate::new(3, 1),
        )?]
    );
    Ok(())
}

#[test]
fn exact_match_counts_blank_positions_without_matching_them() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let blank_match = address(0, 5)?;
    let empty_text_match = address(1, 5)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(1, 4, ScalarValue::Text(String::new()))?,
                set_literal(2, 4, number(7.0)?)?,
                WorkbookCommand::SetCellFormula {
                    address: blank_match,
                    formula: match_formula(
                        scalar_node(0, ScalarValue::Blank),
                        range_node(1, 0, 4, 2, 4),
                        0.0,
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: empty_text_match,
                    formula: match_formula(
                        scalar_node(0, ScalarValue::Text(String::new())),
                        range_node(1, 0, 4, 2, 4),
                        0.0,
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let version = publication.version();
    assert_eq!(
        version.calculation().cell_value(blank_match),
        Some(&ScalarValue::Error(SpreadsheetError::NotAvailable))
    );
    assert_eq!(
        version.calculation().cell_value(empty_text_match),
        Some(&number(2.0)?)
    );
    Ok(())
}

#[test]
fn wildcard_exact_match_supports_star_question_and_tilde_escapes() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let cases = [
        ("A*", (0, 0, 3, 0), 1.0),
        ("a~*", (0, 0, 3, 0), 2.0),
        ("a?", (0, 0, 3, 0), 2.0),
        ("a~?", (0, 0, 3, 0), 3.0),
        ("a~~", (0, 0, 3, 0), 4.0),
        ("*", (0, 4, 1, 4), 2.0),
    ];
    let mut commands = vec![
        set_literal(0, 0, ScalarValue::Text(String::from("apple")))?,
        set_literal(1, 0, ScalarValue::Text(String::from("a*")))?,
        set_literal(2, 0, ScalarValue::Text(String::from("a?")))?,
        set_literal(3, 0, ScalarValue::Text(String::from("a~")))?,
        set_literal(1, 4, ScalarValue::Text(String::new()))?,
    ];
    for (index, (pattern, source, _)) in cases.iter().enumerate() {
        commands.push(WorkbookCommand::SetCellFormula {
            address: address(u32::try_from(index)?, 2)?,
            formula: match_formula(
                scalar_node(0, ScalarValue::Text(String::from(*pattern))),
                range_node(1, source.0, source.1, source.2, source.3),
                0.0,
            )?,
        });
    }
    let publication =
        engine.publish(engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?)?;
    for (index, (_, _, expected)) in cases.iter().enumerate() {
        assert_eq!(
            publication
                .version()
                .calculation()
                .cell_value(address(u32::try_from(index)?, 2)?),
            Some(&number(*expected)?)
        );
    }
    Ok(())
}

#[test]
fn index_consumes_match_and_replaces_only_its_selected_value_dependency()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let lookup = address(0, 3)?;
    let result = address(0, 4)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, ScalarValue::Text(String::from("apples")))?,
                set_literal(1, 0, ScalarValue::Text(String::from("bananas")))?,
                set_literal(2, 0, ScalarValue::Text(String::from("pears")))?,
                set_literal(0, 1, number(10.0)?)?,
                set_literal(1, 1, number(20.0)?)?,
                set_literal(2, 1, number(30.0)?)?,
                set_literal(0, 3, ScalarValue::Text(String::from("bananas")))?,
                WorkbookCommand::SetCellFormula {
                    address: result,
                    formula: index_match_formula()?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let first = engine.current_version();
    assert_eq!(first.calculation().cell_value(result), Some(&number(20.0)?));
    assert_eq!(first.precedents(result), &[lookup, address(1, 1)?]);
    assert_eq!(
        first.range_precedents(result),
        &[CellRange::new(
            SheetId::new(1)?,
            CellCoordinate::new(0, 0),
            CellCoordinate::new(3, 1),
        )?]
    );

    let publication = engine.publish(engine.prepare_command(
        set_literal(0, 3, ScalarValue::Text(String::from("pears")))?,
        epoch(3)?,
    )?)?;
    let second = publication.version();
    assert_eq!(
        second.calculation().cell_value(result),
        Some(&number(30.0)?)
    );
    assert_eq!(second.precedents(result), &[lookup, address(2, 1)?]);
    assert!(!second.dependents(address(1, 1)?).contains(&result));
    assert!(second.dependents(address(2, 1)?).contains(&result));
    Ok(())
}

#[test]
fn lookup_range_membership_is_a_semantic_cycle_even_before_the_first_match()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let formula_cell = address(1, 0)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, number(7.0)?)?,
                set_literal(2, 0, number(9.0)?)?,
                WorkbookCommand::SetCellFormula {
                    address: formula_cell,
                    formula: match_formula(
                        scalar_node(0, number(7.0)?),
                        range_node(1, 0, 0, 2, 0),
                        0.0,
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    assert_eq!(
        publication.version().calculation().cell_value(formula_cell),
        Some(&ScalarValue::Error(SpreadsheetError::CircularReference))
    );
    Ok(())
}

#[test]
fn exact_match_rejects_unsupported_shape_mode_and_source() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let two_dimensional = address(3, 3)?;
    let approximate_mode = address(4, 3)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, number(1.0)?)?,
                set_literal(0, 1, number(2.0)?)?,
                set_literal(1, 0, number(3.0)?)?,
                set_literal(1, 1, number(4.0)?)?,
                WorkbookCommand::SetCellFormula {
                    address: two_dimensional,
                    formula: match_formula(
                        scalar_node(0, number(1.0)?),
                        range_node(1, 0, 0, 1, 1),
                        0.0,
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: approximate_mode,
                    formula: match_formula(
                        scalar_node(0, number(1.0)?),
                        range_node(1, 0, 0, 1, 0),
                        1.0,
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    for target in [two_dimensional, approximate_mode] {
        assert_eq!(
            publication.version().calculation().cell_value(target),
            Some(&ScalarValue::Error(SpreadsheetError::Value))
        );
    }

    let invalid_source = formula(match_node(
        3,
        scalar_node(0, number(1.0)?),
        scalar_node(1, number(1.0)?),
        scalar_node(2, number(0.0)?),
    ))?;
    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: address(7, 3)?,
                    formula: invalid_source,
                },
                epoch(3)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::DirectReferenceFunctionArgumentRequired {
                node: FormulaNodeId::new(3),
                function_id: FormulaFunctionId::MATCH,
                argument_index: 1,
            }
        ))
    );
    Ok(())
}

#[test]
fn fractional_modes_are_not_truncated_into_exact_mode() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let positive = address(2, 3)?;
    let negative = address(3, 3)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, number(1.0)?)?,
                set_literal(1, 0, number(2.0)?)?,
                WorkbookCommand::SetCellFormula {
                    address: positive,
                    formula: match_formula(
                        scalar_node(0, number(1.0)?),
                        range_node(1, 0, 0, 1, 0),
                        0.9,
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: negative,
                    formula: match_formula(
                        scalar_node(0, number(1.0)?),
                        range_node(1, 0, 0, 1, 0),
                        -0.9,
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    for target in [positive, negative] {
        assert_eq!(
            publication.version().calculation().cell_value(target),
            Some(&ScalarValue::Error(SpreadsheetError::Value))
        );
    }
    Ok(())
}

#[test]
fn exact_match_requires_all_three_argument_positions() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let two_argument_match = formula(FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::MATCH,
            arguments: vec![
                FormulaArgument::Expression(Box::new(scalar_node(0, number(1.0)?))),
                FormulaArgument::Expression(Box::new(range_node(1, 0, 0, 1, 0))),
            ],
        },
    ))?;
    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: address(8, 3)?,
                    formula: two_argument_match,
                },
                epoch(4)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::InvalidFunctionArity {
                node: FormulaNodeId::new(2),
                function_id: FormulaFunctionId::MATCH,
                expected: FormulaFunctionArity::Exact(3),
                actual: 2,
            }
        ))
    );
    assert_eq!(
        msheet_next_formula::function_metadata(FormulaFunctionId::MATCH)
            .ok_or("MATCH metadata")?
            .arity(),
        FormulaFunctionArity::Exact(3)
    );
    Ok(())
}
