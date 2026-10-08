//! Black-box contracts for bounded reference-form `INDEX`.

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
        RuntimeId::new(94)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn scalar_node(id: usize, value: f64) -> Result<FormulaNode<ParsedReference>, Box<dyn Error>> {
    Ok(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Scalar(number(value)?),
    ))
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

fn index_node(
    source: FormulaNode<ParsedReference>,
    row: FormulaNode<ParsedReference>,
    column: Option<FormulaNode<ParsedReference>>,
) -> FormulaNode<ParsedReference> {
    let mut arguments = vec![
        FormulaArgument::Expression(Box::new(source)),
        FormulaArgument::Expression(Box::new(row)),
    ];
    if let Some(column) = column {
        arguments.push(FormulaArgument::Expression(Box::new(column)));
    }
    FormulaNode::new(
        FormulaNodeId::new(arguments.len()),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::INDEX,
            arguments,
        },
    )
}

fn formula(root: FormulaNode<ParsedReference>) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        root,
    )?)
}

fn index_formula(
    source: (u32, u32, u32, u32),
    row: FormulaNode<ParsedReference>,
    column: Option<FormulaNode<ParsedReference>>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    formula(index_node(
        range_node(0, source.0, source.1, source.2, source.3),
        row,
        column,
    ))
}

fn index_cell_formula(
    source_row: u32,
    source_column: u32,
    row: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    formula(index_node(
        cell_node(0, source_row, source_column),
        scalar_node(1, row)?,
        None,
    ))
}

fn aggregate_index_formula(
    source: (u32, u32, u32, u32),
    row: f64,
    column: Option<f64>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let index = index_node(
        range_node(0, source.0, source.1, source.2, source.3),
        scalar_node(1, row)?,
        column.map(|value| scalar_node(2, value)).transpose()?,
    );
    formula(FormulaNode::new(
        FormulaNodeId::new(if column.is_some() { 4 } else { 3 }),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::SUM,
            arguments: vec![FormulaArgument::Expression(Box::new(index))],
        },
    ))
}

fn set_literal(row: u32, column: u32, value: f64) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::SetCellLiteral {
        address: address(row, column)?,
        value: number(value)?,
    })
}

#[test]
fn index_returns_cell_row_and_column_references_to_consumers() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let cell_result = address(0, 2)?;
    let row_sum = address(1, 2)?;
    let column_sum = address(2, 2)?;
    let row_vector = address(3, 2)?;
    let column_vector = address(4, 2)?;
    let commands = vec![
        set_literal(0, 0, 1.0)?,
        set_literal(1, 0, 2.0)?,
        set_literal(2, 0, 3.0)?,
        set_literal(0, 1, 10.0)?,
        set_literal(1, 1, 20.0)?,
        set_literal(2, 1, 30.0)?,
        WorkbookCommand::SetCellFormula {
            address: cell_result,
            formula: index_formula(
                (0, 0, 2, 1),
                scalar_node(1, 2.0)?,
                Some(scalar_node(2, 2.0)?),
            )?,
        },
        WorkbookCommand::SetCellFormula {
            address: row_sum,
            formula: aggregate_index_formula((0, 0, 2, 1), 2.0, None)?,
        },
        WorkbookCommand::SetCellFormula {
            address: column_sum,
            formula: aggregate_index_formula((0, 0, 2, 1), 0.0, Some(2.0))?,
        },
        WorkbookCommand::SetCellFormula {
            address: row_vector,
            formula: index_formula((0, 0, 0, 1), scalar_node(1, 2.0)?, None)?,
        },
        WorkbookCommand::SetCellFormula {
            address: column_vector,
            formula: index_formula((0, 0, 2, 0), scalar_node(1, 2.0)?, None)?,
        },
    ];
    let publication =
        engine.publish(engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?)?;
    let version = publication.version();
    assert_eq!(
        version.calculation().cell_value(cell_result),
        Some(&number(20.0)?)
    );
    assert_eq!(version.precedents(cell_result), &[address(1, 1)?]);
    assert_eq!(
        version.calculation().cell_value(row_sum),
        Some(&number(22.0)?)
    );
    assert_eq!(
        version.range_precedents(row_sum),
        &[CellRange::new(
            SheetId::new(1)?,
            CellCoordinate::new(1, 0),
            CellCoordinate::new(2, 2),
        )?]
    );
    assert_eq!(
        version.calculation().cell_value(column_sum),
        Some(&number(60.0)?)
    );
    assert_eq!(
        version.range_precedents(column_sum),
        &[CellRange::new(
            SheetId::new(1)?,
            CellCoordinate::new(0, 1),
            CellCoordinate::new(3, 2),
        )?]
    );
    assert_eq!(
        version.calculation().cell_value(row_vector),
        Some(&number(10.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(column_vector),
        Some(&number(2.0)?)
    );
    Ok(())
}

#[test]
fn index_accepts_a_direct_cell_source_and_prints_its_stable_name() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let source = address(0, 0)?;
    let result = address(0, 2)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, 9.0)?,
                WorkbookCommand::SetCellFormula {
                    address: result,
                    formula: index_cell_formula(0, 0, 1.0)?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let version = publication.version();
    assert_eq!(
        version.calculation().cell_value(result),
        Some(&number(9.0)?)
    );
    assert_eq!(version.precedents(result), &[source]);
    assert_eq!(
        version.canonical().formula_text(result),
        Some(String::from("=INDEX(R1C1,1)"))
    );
    Ok(())
}

#[test]
fn selector_changes_replace_the_exact_selected_dependency() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let selector = address(0, 1)?;
    let result = address(0, 2)?;
    let formula = index_formula((0, 0, 1, 0), cell_node(1, 0, 1), None)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, 10.0)?,
                set_literal(1, 0, 20.0)?,
                set_literal(0, 1, 1.0)?,
                WorkbookCommand::SetCellFormula {
                    address: result,
                    formula,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let first = engine.current_version();
    assert_eq!(first.calculation().cell_value(result), Some(&number(10.0)?));
    assert_eq!(first.precedents(result), &[address(0, 0)?, selector]);
    assert!(first.range_precedents(result).is_empty());

    let publication =
        engine.publish(engine.prepare_command(set_literal(0, 1, 2.0)?, epoch(3)?)?)?;
    let second = publication.version();
    assert_eq!(
        second.calculation().cell_value(result),
        Some(&number(20.0)?)
    );
    assert_eq!(second.precedents(result), &[selector, address(1, 0)?]);
    assert!(!second.dependents(address(0, 0)?).contains(&result));
    assert!(second.dependents(address(1, 0)?).contains(&result));
    Ok(())
}

#[test]
fn source_membership_is_not_a_cycle_until_index_selects_the_formula() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    let formula_cell = address(1, 0)?;
    let selector = address(0, 1)?;
    let formula = index_formula((0, 0, 1, 0), cell_node(1, 0, 1), None)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, 7.0)?,
                set_literal(0, 1, 1.0)?,
                WorkbookCommand::SetCellFormula {
                    address: formula_cell,
                    formula,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let first = engine.current_version();
    assert_eq!(
        first.calculation().cell_value(formula_cell),
        Some(&number(7.0)?)
    );
    assert_eq!(first.precedents(formula_cell), &[address(0, 0)?, selector]);

    let publication =
        engine.publish(engine.prepare_command(set_literal(0, 1, 2.0)?, epoch(3)?)?)?;
    let second = publication.version();
    assert_eq!(
        second.calculation().cell_value(formula_cell),
        Some(&ScalarValue::Error(SpreadsheetError::CircularReference))
    );
    assert_eq!(second.precedents(formula_cell), &[selector, formula_cell]);
    Ok(())
}

#[test]
fn index_truncates_selectors_and_returns_reference_errors_for_invalid_bounds()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let truncated = address(3, 2)?;
    let negative = address(4, 2)?;
    let out_of_bounds = address(5, 2)?;
    let publication = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_literal(0, 0, 4.0)?,
                set_literal(1, 0, 8.0)?,
                set_literal(0, 1, 40.0)?,
                set_literal(1, 1, 80.0)?,
                WorkbookCommand::SetCellFormula {
                    address: truncated,
                    formula: index_formula((0, 0, 1, 0), scalar_node(1, 1.9)?, None)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: negative,
                    formula: index_formula((0, 0, 1, 0), scalar_node(1, -1.0)?, None)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: out_of_bounds,
                    formula: index_formula(
                        (0, 0, 1, 1),
                        scalar_node(1, 1.0)?,
                        Some(scalar_node(2, 3.0)?),
                    )?,
                },
            ],
        },
        epoch(2)?,
    )?)?;
    let version = publication.version();
    assert_eq!(
        version.calculation().cell_value(truncated),
        Some(&number(4.0)?)
    );
    assert_eq!(version.precedents(truncated), &[address(0, 0)?]);
    for target in [negative, out_of_bounds] {
        assert_eq!(
            version.calculation().cell_value(target),
            Some(&ScalarValue::Error(SpreadsheetError::Reference))
        );
        assert!(version.precedents(target).is_empty());
        assert!(version.range_precedents(target).is_empty());
    }
    Ok(())
}

#[test]
fn index_rejects_non_reference_sources_and_missing_rows() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let scalar_source = formula(index_node(scalar_node(0, 1.0)?, scalar_node(1, 1.0)?, None))?;
    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: address(0, 2)?,
                    formula: scalar_source,
                },
                epoch(2)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::DirectReferenceFunctionArgumentRequired {
                node: FormulaNodeId::new(2),
                function_id: FormulaFunctionId::INDEX,
                argument_index: 0,
            }
        ))
    );

    let missing_row = formula(FormulaNode::new(
        FormulaNodeId::new(1),
        FormulaNodeKind::Function {
            function_id: FormulaFunctionId::INDEX,
            arguments: vec![
                FormulaArgument::Expression(Box::new(range_node(0, 0, 0, 1, 0))),
                FormulaArgument::Omitted,
            ],
        },
    ))?;
    assert_eq!(
        engine
            .prepare_command(
                WorkbookCommand::SetCellFormula {
                    address: address(0, 2)?,
                    formula: missing_row,
                },
                epoch(2)?,
            )
            .err(),
        Some(PrepareError::UnsupportedFormula(
            ReferenceKernelFormulaError::MissingRequiredFunctionArgument {
                node: FormulaNodeId::new(1),
                function_id: FormulaFunctionId::INDEX,
                argument_index: 1,
            }
        ))
    );
    assert_eq!(
        msheet_next_formula::function_metadata(FormulaFunctionId::INDEX)
            .ok_or("INDEX metadata")?
            .arity(),
        FormulaFunctionArity::Inclusive {
            minimum: 2,
            maximum: 3,
        }
    );
    Ok(())
}
