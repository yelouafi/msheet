//! Black-box contracts for rectangular range copies.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedCellReference, ParsedFormula, ParsedNameReference, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CommandResult, DefinedNameName, DefinedNameScope, DefinedNameTarget,
    PrepareError, RangeCopyCreatedName, RangeCopyNameConflictResolution, SheetName,
    WorkbookCommand, WorkbookEngine, Worksheet,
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
        RuntimeId::new(67)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings()?,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn range(
    sheet: u128,
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )?)
}

fn reference_formula(
    sheet: ParsedSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                sheet, row, column,
            ))),
        ),
    )?)
}

fn contextual_name(name: &str) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Name(ParsedNameReference::Contextual(
                FormulaLookupName::from_normalized(name)?,
            ))),
        ),
    )?)
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let prepared = engine.prepare_command(command, epoch(token)?)?;
    Ok(engine.publish(prepared)?)
}

fn preparation_error(
    result: Result<msheet_next_workbook::PreparedTransaction, PrepareError>,
) -> Result<PrepareError, Box<dyn Error>> {
    match result {
        Ok(_) => Err("command unexpectedly prepared successfully".into()),
        Err(error) => Ok(error),
    }
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one publication fixture keeps overlap, blank overwrite, formula rebasing, fixed external targets, names, and restoration together"
)]
fn copy_retains_source_rebases_copied_formulas_and_leaves_external_targets_fixed()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let source_literal = address(1, 0, 0)?;
    let source_formula = address(1, 0, 1)?;
    let external_source = address(1, 4, 0)?;
    let external_destination = address(1, 4, 1)?;
    let target_literal = address(1, 1, 2)?;
    let target_formula = address(1, 1, 3)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source_literal,
                    value: ScalarValue::Text("source".to_owned()),
                },
                WorkbookCommand::SetCellFormula {
                    address: source_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Relative(0),
                        AxisReference::Relative(-1),
                    )?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 2, 2)?,
                    value: ScalarValue::Text("clear-me".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 2, 3)?,
                    value: ScalarValue::Text("clear-me-too".to_owned()),
                },
                WorkbookCommand::SetCellFormula {
                    address: external_source,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(0),
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: external_destination,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(1),
                        AxisReference::Absolute(2),
                    )?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("source_name")?,
                    scope: DefinedNameScope::Workbook,
                    target: source_literal,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("destination_name")?,
                    scope: DefinedNameScope::Workbook,
                    target: target_literal,
                },
            ],
        },
        2,
    )?;
    let before = engine.current_version();
    let source = range(1, 0, 0, 2, 2)?;
    let publication = publish(
        &mut engine,
        WorkbookCommand::CopyRange {
            source,
            target_start: target_literal,
            name_conflict_resolutions: Vec::new(),
        },
        3,
    )?;
    assert_eq!(
        publication.command_result(),
        &CommandResult::RangeCopied {
            source,
            target: range(1, 1, 2, 3, 4)?,
            created_names: Vec::new(),
        }
    );
    let version = publication.version();
    assert_eq!(
        version
            .canonical()
            .cell(source_literal)
            .and_then(|content| content.as_literal()),
        Some(&ScalarValue::Text("source".to_owned()))
    );
    assert_eq!(
        version
            .canonical()
            .cell(target_literal)
            .and_then(|content| content.as_literal()),
        Some(&ScalarValue::Text("source".to_owned()))
    );
    assert_eq!(version.precedents(source_formula), &[source_literal]);
    assert_eq!(version.precedents(target_formula), &[target_literal]);
    assert_eq!(version.precedents(external_source), &[source_literal]);
    assert_eq!(version.precedents(external_destination), &[target_literal]);
    assert_eq!(version.canonical().cell(address(1, 2, 2)?), None);
    assert_eq!(version.canonical().cell(address(1, 2, 3)?), None);
    assert_eq!(
        version.canonical().defined_names()[0].target(),
        DefinedNameTarget::Cell(source_literal)
    );
    assert_eq!(
        version.canonical().defined_names()[1].target(),
        DefinedNameTarget::Cell(target_literal)
    );

    let restored = engine.publish_restoration(engine.prepare_restoration(&before)?)?;
    assert_eq!(restored.version().canonical(), before.canonical());
    assert_eq!(restored.version().calculation(), before.calculation());
    Ok(())
}

#[test]
fn overlapping_copy_reads_the_complete_before_state() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: ["a", "b", "c"]
                .into_iter()
                .enumerate()
                .map(|(column, value)| {
                    Ok(WorkbookCommand::SetCellLiteral {
                        address: address(1, 0, u32::try_from(column)?)?,
                        value: ScalarValue::Text(value.to_owned()),
                    })
                })
                .collect::<Result<Vec<_>, Box<dyn Error>>>()?,
        },
        2,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::CopyRange {
            source: range(1, 0, 0, 1, 2)?,
            target_start: address(1, 0, 1)?,
            name_conflict_resolutions: Vec::new(),
        },
        3,
    )?;
    let version = engine.current_version();
    for (column, expected) in ["a", "a", "b"].into_iter().enumerate() {
        assert_eq!(
            version
                .canonical()
                .cell(address(1, 0, u32::try_from(column)?)?)
                .and_then(|content| content.as_literal()),
            Some(&ScalarValue::Text(expected.to_owned()))
        );
    }
    Ok(())
}

#[test]
fn invalid_copy_geometry_and_resolution_lists_reject_atomically() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let retained = engine.current_version();
    let source_name_id = msheet_next_semantics::DefinedNameId::new(9)?;

    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::CopyRange {
                source: range(1, 0, 0, 1, 1)?,
                target_start: address(9, 0, 0)?,
                name_conflict_resolutions: Vec::new(),
            },
            epoch(2)?,
        ))?,
        PrepareError::UnknownSheet(SheetId::new(9)?)
    );
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::CopyRange {
                source: range(1, 0, 0, 2, 2)?,
                target_start: address(1, u32::MAX, u32::MAX)?,
                name_conflict_resolutions: Vec::new(),
            },
            epoch(3)?,
        ))?,
        PrepareError::StructuralEditCoordinateOverflow(address(1, u32::MAX, u32::MAX)?)
    );
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::CopyRange {
                source: range(1, 0, 0, 1, 1)?,
                target_start: address(1, 1, 1)?,
                name_conflict_resolutions: vec![
                    RangeCopyNameConflictResolution::UseDestination { source_name_id },
                    RangeCopyNameConflictResolution::UseDestination { source_name_id },
                ],
            },
            epoch(4)?,
        ))?,
        PrepareError::DuplicateRangeCopyNameConflictResolution { source_name_id }
    );
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::CopyRange {
                source: range(1, 0, 0, 1, 1)?,
                target_start: address(1, 1, 1)?,
                name_conflict_resolutions: vec![RangeCopyNameConflictResolution::UseDestination {
                    source_name_id
                },],
            },
            epoch(5)?,
        ))?,
        PrepareError::UnusedRangeCopyNameConflictResolution { source_name_id }
    );
    assert_eq!(engine.current_version().id(), retained.id());
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one local-name fixture keeps the automatic and both explicit Excel conflict branches together"
)]
fn cross_sheet_copy_exposes_both_excel_local_name_conflict_outcomes() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("other")?,
        },
        2,
    )?;
    let source_value = address(1, 0, 0)?;
    let destination_value = address(2, 0, 0)?;
    let source_formula = address(1, 1, 1)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source_value,
                    value: ScalarValue::Text("source-rate".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: destination_value,
                    value: ScalarValue::Text("destination-rate".to_owned()),
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("rate")?,
                    scope: DefinedNameScope::Worksheet(SheetId::new(1)?),
                    target: source_value,
                },
                WorkbookCommand::SetCellFormula {
                    address: source_formula,
                    formula: contextual_name("rate")?,
                },
            ],
        },
        3,
    )?;
    let source_name_id = engine.current_version().canonical().defined_names()[0].id();

    let automatic_target = address(2, 3, 4)?;
    let automatic = publish(
        &mut engine,
        WorkbookCommand::CopyRange {
            source: range(1, 1, 1, 2, 2)?,
            target_start: automatic_target,
            name_conflict_resolutions: Vec::new(),
        },
        4,
    )?;
    let copied_local_id = automatic.version().canonical().defined_names()[1].id();
    assert_eq!(
        automatic.command_result(),
        &CommandResult::RangeCopied {
            source: range(1, 1, 1, 2, 2)?,
            target: range(2, 3, 4, 4, 5)?,
            created_names: vec![RangeCopyCreatedName {
                source_name_id,
                copied_name_id: copied_local_id,
            }],
        }
    );
    let copied_local = &automatic.version().canonical().defined_names()[1];
    assert_eq!(
        copied_local.scope(),
        DefinedNameScope::Worksheet(SheetId::new(2)?)
    );
    assert_eq!(
        copied_local.target(),
        DefinedNameTarget::Cell(destination_value)
    );
    assert_eq!(
        automatic
            .version()
            .calculation()
            .cell_value(automatic_target),
        Some(&ScalarValue::Text("destination-rate".to_owned()))
    );

    let unresolved_target = address(2, 4, 4)?;
    let retained = engine.current_version();
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::CopyRange {
                source: range(1, 1, 1, 2, 2)?,
                target_start: unresolved_target,
                name_conflict_resolutions: Vec::new(),
            },
            epoch(5)?,
        ))?,
        PrepareError::RangeCopyNameConflict {
            source_name_id,
            destination_name_id: copied_local_id,
            destination_sheet_id: SheetId::new(2)?,
        }
    );
    assert_eq!(engine.current_version().id(), retained.id());

    let use_destination_target = address(2, 5, 4)?;
    let use_destination = publish(
        &mut engine,
        WorkbookCommand::CopyRange {
            source: range(1, 1, 1, 2, 2)?,
            target_start: use_destination_target,
            name_conflict_resolutions: vec![RangeCopyNameConflictResolution::UseDestination {
                source_name_id,
            }],
        },
        6,
    )?;
    assert_eq!(
        use_destination
            .version()
            .calculation()
            .cell_value(use_destination_target),
        Some(&ScalarValue::Text("destination-rate".to_owned()))
    );
    assert_eq!(
        use_destination
            .version()
            .canonical()
            .formula_text(use_destination_target),
        Some("=rate".to_owned())
    );

    let renamed_target = address(2, 6, 4)?;
    let renamed = publish(
        &mut engine,
        WorkbookCommand::CopyRange {
            source: range(1, 1, 1, 2, 2)?,
            target_start: renamed_target,
            name_conflict_resolutions: vec![RangeCopyNameConflictResolution::RenameCopied {
                source_name_id,
                name: DefinedNameName::from_normalized("rate_copy")?,
            }],
        },
        7,
    )?;
    let copied_workbook_name = renamed.version().canonical().defined_names()[2].clone();
    assert_eq!(copied_workbook_name.scope(), DefinedNameScope::Workbook);
    assert_eq!(
        copied_workbook_name.target(),
        DefinedNameTarget::Cell(destination_value)
    );
    assert_eq!(
        renamed.version().canonical().formula_text(renamed_target),
        Some("=rate_copy".to_owned())
    );
    assert_eq!(
        renamed.version().calculation().cell_value(renamed_target),
        Some(&ScalarValue::Text("destination-rate".to_owned()))
    );
    assert_eq!(
        renamed.command_result(),
        &CommandResult::RangeCopied {
            source: range(1, 1, 1, 2, 2)?,
            target: range(2, 6, 4, 7, 5)?,
            created_names: vec![RangeCopyCreatedName {
                source_name_id,
                copied_name_id: copied_workbook_name.id(),
            }],
        }
    );

    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::CopyRange {
                source: range(1, 1, 1, 2, 2)?,
                target_start: address(2, 7, 4)?,
                name_conflict_resolutions: vec![RangeCopyNameConflictResolution::RenameCopied {
                    source_name_id,
                    name: DefinedNameName::from_normalized("rate")?,
                },],
            },
            epoch(8)?,
        ))?,
        PrepareError::RangeCopyRenameConflict {
            source_name_id,
            name: DefinedNameName::from_normalized("rate")?,
        }
    );
    Ok(())
}
