//! Differential oracle coverage for the direct-cell-reference vertical.

use std::collections::BTreeSet;
use std::error::Error;

use msheet_next_formula::{
    AxisReference, BinaryOperator, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, LosslessFormulaSyntax, ParsedCellReference, ParsedFormula, ParsedReference,
    ParsedSheetReference, SyntaxToken, SyntaxTokenRole,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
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

fn initial_sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn cell_reference(
    sheet: ParsedSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> ParsedReference {
    ParsedReference::Cell(ParsedCellReference::new(sheet, row, column))
}

fn reference_formula(reference: ParsedReference) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn retained_reference(source: &str) -> Result<LosslessFormulaSyntax, Box<dyn Error>> {
    Ok(LosslessFormulaSyntax::new(vec![
        SyntaxToken::new(SyntaxTokenRole::Punctuation, "=", None)?,
        SyntaxToken::new(
            SyntaxTokenRole::Reference,
            source,
            Some(FormulaNodeId::new(0)),
        )?,
    ])?)
}

fn add_formula(
    left: ParsedReference,
    right: FormulaNodeKind<ParsedReference>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Binary {
                operator: BinaryOperator::Add,
                left: Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Reference(left),
                )),
                right: Box::new(FormulaNode::new(FormulaNodeId::new(1), right)),
            },
        ),
    )?)
}

fn absolute_current(row: u32, column: u32) -> ParsedReference {
    cell_reference(
        ParsedSheetReference::Current,
        AxisReference::Absolute(row),
        AxisReference::Absolute(column),
    )
}

fn apply_and_compare(
    engine: &mut WorkbookEngine,
    oracle: &mut EagerWorkbookOracle,
    command: WorkbookCommand,
    epoch_token: u128,
) -> Result<(), Box<dyn Error>> {
    let calculation_epoch = epoch(epoch_token)?;
    let expected = oracle.apply(command.clone(), &calculation_epoch)?;
    let transaction = engine.prepare_command(command, calculation_epoch)?;
    let publication = engine.publish(transaction)?;
    assert_eq!(publication.command_result(), &expected);
    let version = publication.version();
    assert_eq!(version.canonical().sheets().len(), oracle.sheets().len());
    for (actual, expected) in version.canonical().sheets().iter().zip(oracle.sheets()) {
        assert_eq!(actual.id(), expected.id());
        assert_eq!(actual.name(), expected.name());
    }
    let addresses = oracle.cells().keys().copied().collect::<BTreeSet<_>>();
    for address in addresses {
        assert!(oracle.content_matches(address, version.canonical().cell(address)));
        assert_eq!(
            version.calculation().cell_value(address),
            oracle.calculated_value(address),
            "calculation mismatch at {address:?}"
        );
        assert_eq!(
            version.precedents(address),
            oracle.precedents(address),
            "precedent mismatch at {address:?}"
        );
        assert_eq!(
            version.dependents(address),
            oracle.dependents(address),
            "dependent mismatch at {address:?}"
        );
        for precedent in oracle.precedents(address) {
            assert_eq!(
                version.dependents(*precedent),
                oracle.dependents(*precedent),
                "reverse-edge mismatch at {precedent:?}"
            );
        }
    }
    Ok(())
}

fn set_formula(address: CellAddress, formula: ParsedFormula) -> WorkbookCommand {
    WorkbookCommand::SetCellFormula {
        address,
        formula,
        presentation: None,
    }
}

fn set_number(address: CellAddress, value: f64) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::SetCellLiteral {
        address,
        value: number(value)?,
    })
}

fn add_scalar(row: u32, column: u32, value: f64) -> Result<ParsedFormula, Box<dyn Error>> {
    add_formula(
        absolute_current(row, column),
        FormulaNodeKind::Scalar(number(value)?),
    )
}

struct Harness {
    engine: WorkbookEngine,
    oracle: EagerWorkbookOracle,
    next_epoch: u128,
}

impl Harness {
    fn new() -> Result<Self, Box<dyn Error>> {
        let initial = initial_sheet()?;
        Ok(Self {
            engine: WorkbookEngine::new(
                RuntimeId::new(77)?,
                WorkbookVersionId::new(1)?,
                CanonicalWorkbook::new(settings()?, initial.clone()),
                epoch(1)?,
            )?,
            oracle: EagerWorkbookOracle::new(initial)?,
            next_epoch: 2,
        })
    }

    fn apply(&mut self, command: WorkbookCommand) -> Result<(), Box<dyn Error>> {
        apply_and_compare(&mut self.engine, &mut self.oracle, command, self.next_epoch)?;
        self.next_epoch += 1;
        Ok(())
    }
}

#[test]
fn chains_diamonds_batch_order_and_retained_versions_match() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    let a1 = address(1, 0, 0)?;
    let b1 = address(1, 0, 1)?;
    let c1 = address(1, 0, 2)?;
    let d1 = address(1, 0, 3)?;
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(b1, add_scalar(0, 0, 1.0)?),
            set_formula(c1, add_scalar(0, 0, 2.0)?),
            set_formula(
                d1,
                add_formula(
                    absolute_current(0, 1),
                    FormulaNodeKind::Reference(absolute_current(0, 2)),
                )?,
            ),
            set_number(a1, 1.0)?,
        ],
    })?;
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(d1),
        Some(&number(5.0)?)
    );
    let retained = harness.engine.current_version();
    assert_eq!(retained.precedents(d1), &[b1, c1]);
    assert_eq!(retained.dependents(a1), &[b1, c1]);
    harness.apply(set_number(a1, 10.0)?)?;
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(d1),
        Some(&number(23.0)?)
    );
    assert_eq!(retained.calculation().cell_value(d1), Some(&number(5.0)?));
    assert_eq!(retained.precedents(d1), &[b1, c1]);
    assert_eq!(retained.dependents(a1), &[b1, c1]);
    Ok(())
}

#[test]
fn exact_dependencies_cover_empty_literal_invalid_and_removed_targets() -> Result<(), Box<dyn Error>>
{
    let mut harness = Harness::new()?;
    let empty_target = address(1, 0, 0)?;
    let dependent = address(1, 0, 1)?;
    let invalid = address(1, 0, 2)?;

    harness.apply(set_formula(
        dependent,
        reference_formula(absolute_current(0, 0))?,
    ))?;
    let version = harness.engine.current_version();
    assert_eq!(version.precedents(dependent), &[empty_target]);
    assert_eq!(version.dependents(empty_target), &[dependent]);

    harness.apply(set_number(empty_target, 7.0)?)?;
    assert_eq!(
        harness.engine.current_version().precedents(dependent),
        &[empty_target]
    );

    harness.apply(set_formula(
        invalid,
        reference_formula(cell_reference(
            ParsedSheetReference::Current,
            AxisReference::Relative(-1),
            AxisReference::Absolute(0),
        ))?,
    ))?;
    assert!(
        harness
            .engine
            .current_version()
            .precedents(invalid)
            .is_empty()
    );

    harness.apply(set_number(dependent, 9.0)?)?;
    let version = harness.engine.current_version();
    assert!(version.precedents(dependent).is_empty());
    assert!(version.dependents(empty_target).is_empty());
    assert!(harness.oracle.precedents(dependent).is_empty());
    assert!(harness.oracle.dependents(empty_target).is_empty());
    Ok(())
}

#[test]
fn cross_sheet_relative_and_rename_reads_match() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    harness.apply(WorkbookCommand::AddSheet {
        name: SheetName::from_normalized("data")?,
    })?;
    let a1 = address(1, 0, 0)?;
    let data_a1 = address(2, 0, 0)?;
    let cross_sheet = address(1, 1, 0)?;
    let relative = address(1, 2, 2)?;
    let cross_reference = cell_reference(
        ParsedSheetReference::Named(FormulaLookupName::from_normalized("data")?),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    );
    let relative_reference = cell_reference(
        ParsedSheetReference::Current,
        AxisReference::Relative(-2),
        AxisReference::Relative(-2),
    );
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_number(a1, 10.0)?,
            set_number(data_a1, 7.0)?,
            set_formula(cross_sheet, reference_formula(cross_reference)?),
            set_formula(relative, reference_formula(relative_reference)?),
        ],
    })?;
    let retained = harness.engine.current_version();
    let (_, retained_presentation) = retained
        .canonical()
        .cell(cross_sheet)
        .and_then(msheet_next_workbook::CellContent::as_formula)
        .ok_or("cross-sheet formula was not stored")?;
    assert_eq!(retained_presentation.syntax().source(), "='data'!R1C1");

    harness.apply(WorkbookCommand::RenameSheet {
        sheet_id: SheetId::new(2)?,
        name: SheetName::from_normalized("renamed-data")?,
    })?;
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(cross_sheet),
        Some(&number(7.0)?)
    );
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(relative),
        Some(&number(10.0)?)
    );
    let current = harness.engine.current_version();
    let (_, current_presentation) = current
        .canonical()
        .cell(cross_sheet)
        .and_then(msheet_next_workbook::CellContent::as_formula)
        .ok_or("renamed cross-sheet formula was not stored")?;
    assert_eq!(
        current_presentation.syntax().source(),
        "='renamed-data'!R1C1"
    );
    assert_eq!(retained_presentation.syntax().source(), "='data'!R1C1");
    Ok(())
}

#[test]
fn ordered_batches_resolve_sheet_names_at_formula_entry() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    let broken = address(1, 0, 4)?;
    let resolved = address(1, 0, 5)?;
    let future_value = address(2, 0, 0)?;
    let later_value = address(3, 0, 0)?;
    let future_reference = || {
        reference_formula(cell_reference(
            ParsedSheetReference::Named(FormulaLookupName::from_normalized("future")?),
            AxisReference::Absolute(0),
            AxisReference::Absolute(0),
        ))
    };
    let later_reference = || {
        reference_formula(cell_reference(
            ParsedSheetReference::Named(FormulaLookupName::from_normalized("later")?),
            AxisReference::Absolute(0),
            AxisReference::Absolute(0),
        ))
    };

    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(broken, future_reference()?),
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("future")?,
            },
            set_number(future_value, 11.0)?,
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("later")?,
            },
            set_number(later_value, 13.0)?,
            set_formula(resolved, later_reference()?),
        ],
    })?;

    let current = harness.engine.current_version();
    assert_eq!(
        current.calculation().cell_value(broken),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        current.calculation().cell_value(resolved),
        Some(&number(13.0)?)
    );
    Ok(())
}

#[test]
fn cycles_do_not_block_unrelated_evaluation() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    let cycle_a = address(1, 4, 0)?;
    let cycle_b = address(1, 4, 1)?;
    let unrelated = address(1, 4, 2)?;
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(cycle_a, add_scalar(4, 1, 1.0)?),
            set_formula(cycle_b, add_scalar(4, 0, 1.0)?),
            set_formula(unrelated, add_scalar(9, 9, 5.0)?),
        ],
    })?;
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(cycle_a),
        Some(&ScalarValue::Error(SpreadsheetError::CircularReference))
    );
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(unrelated),
        Some(&number(5.0)?)
    );
    Ok(())
}

#[test]
fn formulas_downstream_of_cycles_still_evaluate_error_precedence() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    let cycle_a = address(1, 4, 0)?;
    let cycle_b = address(1, 4, 1)?;
    let downstream = address(1, 5, 0)?;
    let invalid_reference = cell_reference(
        ParsedSheetReference::Current,
        AxisReference::Relative(-10),
        AxisReference::Absolute(0),
    );
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(cycle_a, add_scalar(4, 1, 1.0)?),
            set_formula(cycle_b, add_scalar(4, 0, 1.0)?),
            set_formula(
                downstream,
                add_formula(
                    invalid_reference,
                    FormulaNodeKind::Reference(absolute_current(4, 0)),
                )?,
            ),
        ],
    })?;

    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(downstream),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        harness.oracle.calculated_value(downstream),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    Ok(())
}

#[test]
fn missing_invalid_and_deleted_targets_are_reference_errors() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    harness.apply(WorkbookCommand::AddSheet {
        name: SheetName::from_normalized("data")?,
    })?;
    let data_a1 = address(2, 0, 0)?;
    let cross_sheet = address(1, 1, 0)?;
    let invalid = address(1, 0, 8)?;
    let missing = address(1, 0, 9)?;
    let explicit = cell_reference(
        ParsedSheetReference::Named(FormulaLookupName::from_normalized("data")?),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    );
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_number(data_a1, 7.0)?,
            set_formula(cross_sheet, reference_formula(explicit)?),
        ],
    })?;
    let invalid_reference = cell_reference(
        ParsedSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Absolute(0),
    );
    let missing_reference = cell_reference(
        ParsedSheetReference::Named(FormulaLookupName::from_normalized("missing")?),
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    );
    let missing_presentation = retained_reference("'missing'!R1C1")?;
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(invalid, reference_formula(invalid_reference)?),
            WorkbookCommand::SetCellFormula {
                address: missing,
                formula: reference_formula(missing_reference)?,
                presentation: Some(missing_presentation),
            },
            WorkbookCommand::ClearCell { address: data_a1 },
            set_number(data_a1, 9.0)?,
            WorkbookCommand::DeleteSheet {
                sheet_id: SheetId::new(2)?,
            },
        ],
    })?;
    assert_eq!(
        harness
            .engine
            .current_version()
            .calculation()
            .cell_value(invalid),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    let current = harness.engine.current_version();
    let reference_error = Some(&ScalarValue::Error(SpreadsheetError::Reference));
    assert_eq!(
        current.calculation().cell_value(cross_sheet),
        reference_error
    );
    assert_eq!(current.calculation().cell_value(missing), reference_error);
    assert_eq!(current.formula_count(), 3);

    let (_, deleted_presentation) = current
        .canonical()
        .cell(cross_sheet)
        .and_then(msheet_next_workbook::CellContent::as_formula)
        .ok_or("deleted-sheet formula was not stored")?;
    let (_, missing_presentation) = current
        .canonical()
        .cell(missing)
        .and_then(msheet_next_workbook::CellContent::as_formula)
        .ok_or("missing-sheet formula was not stored")?;
    assert_eq!(deleted_presentation.syntax().source(), "=#REF!R1C1");
    assert_eq!(missing_presentation.syntax().source(), "=#REF!R1C1");

    Ok(())
}

#[test]
fn same_name_creation_never_repairs_old_references() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    harness.apply(WorkbookCommand::AddSheet {
        name: SheetName::from_normalized("data")?,
    })?;
    let deleted_reference = address(1, 2, 0)?;
    let initially_broken = address(1, 2, 1)?;
    let named_reference = |name: &str| {
        reference_formula(cell_reference(
            ParsedSheetReference::Named(FormulaLookupName::from_normalized(name)?),
            AxisReference::Absolute(0),
            AxisReference::Absolute(0),
        ))
    };
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(deleted_reference, named_reference("data")?),
            set_formula(initially_broken, named_reference("future")?),
            WorkbookCommand::DeleteSheet {
                sheet_id: SheetId::new(2)?,
            },
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("data")?,
            },
            set_number(address(3, 0, 0)?, 17.0)?,
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("future")?,
            },
            set_number(address(4, 0, 0)?, 19.0)?,
        ],
    })?;

    let current = harness.engine.current_version();
    let reference_error = Some(&ScalarValue::Error(SpreadsheetError::Reference));
    assert_eq!(
        current.calculation().cell_value(deleted_reference),
        reference_error
    );
    assert_eq!(
        current.calculation().cell_value(initially_broken),
        reference_error
    );
    Ok(())
}
