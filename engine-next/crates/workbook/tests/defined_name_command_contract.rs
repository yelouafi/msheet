//! Black-box contracts for stable and contextual defined-name semantics.

use std::error::Error;

use msheet_next_formula::{
    FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaReference, ParsedFormula, ParsedNameReference, ParsedReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, CommandResult, DefinedNameName, DefinedNameScope, SheetName,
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

fn name_formula(reference: ParsedNameReference) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Name(reference)),
        ),
    )?)
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let transaction = engine.prepare_command(command, epoch(token)?)?;
    Ok(engine.publish(transaction)?)
}

fn define(
    engine: &mut WorkbookEngine,
    name: &str,
    scope: DefinedNameScope,
    target: CellAddress,
    token: u128,
) -> Result<msheet_next_semantics::DefinedNameId, Box<dyn Error>> {
    let publication = publish(
        engine,
        WorkbookCommand::DefineName {
            name: DefinedNameName::from_normalized(name)?,
            scope,
            target,
        },
        token,
    )?;
    match publication.command_result() {
        CommandResult::NameDefined { name_id } => Ok(*name_id),
        result => Err(format!("unexpected definition result: {result:?}").into()),
    }
}

fn formula_presentation_text(
    version: &WorkbookVersion,
    address: CellAddress,
) -> Result<String, Box<dyn Error>> {
    let Some(CellContent::Formula { presentation, .. }) = version.canonical().cell(address) else {
        return Err("expected formula presentation".into());
    };
    Ok(presentation
        .syntax()
        .tokens()
        .iter()
        .map(msheet_next_formula::SyntaxToken::text)
        .collect())
}

#[test]
fn contextual_add_delete_and_shadowing_rebind_existing_formulas() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        2,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 0, 0)?,
                    value: number(10.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 0, 0)?,
                    value: number(20.0)?,
                },
            ],
        },
        3,
    )?;
    define(
        &mut engine,
        "budget",
        DefinedNameScope::Workbook,
        address(1, 0, 0)?,
        4,
    )?;
    let contextual = name_formula(ParsedNameReference::Contextual(
        FormulaLookupName::from_normalized("budget")?,
    ))?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: address(2, 0, 1)?,
            formula: contextual,
            presentation: None,
        },
        5,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(2, 0, 1)?),
        Some(&number(10.0)?)
    );

    let local_id = define(
        &mut engine,
        "budget",
        DefinedNameScope::Worksheet(SheetId::new(2)?),
        address(2, 0, 0)?,
        6,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(2, 0, 1)?),
        Some(&number(20.0)?)
    );

    publish(
        &mut engine,
        WorkbookCommand::DeleteDefinedName { name_id: local_id },
        7,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(2, 0, 1)?),
        Some(&number(10.0)?)
    );
    Ok(())
}

#[test]
fn unresolved_and_deleted_explicit_names_never_rebind_on_add() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(1, 0, 0)?;
    let formula_address = address(1, 0, 1)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: number(7.0)?,
        },
        2,
    )?;
    let explicit = name_formula(ParsedNameReference::WorkbookQualified(
        FormulaLookupName::from_normalized("future")?,
    ))?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: formula_address,
            formula: explicit.clone(),
            presentation: None,
        },
        3,
    )?;
    let first_id = define(&mut engine, "future", DefinedNameScope::Workbook, target, 4)?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );

    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: formula_address,
            formula: explicit,
            presentation: None,
        },
        5,
    )?;
    let retained_bound = engine.current_version();
    let Some(CellContent::Formula { formula, .. }) =
        retained_bound.canonical().cell(formula_address)
    else {
        return Err("expected bound formula".into());
    };
    assert!(matches!(
        formula.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Name(
            msheet_next_formula::FormulaNameReference::Explicit(id)
        )) if *id == first_id
    ));

    publish(
        &mut engine,
        WorkbookCommand::DeleteDefinedName { name_id: first_id },
        6,
    )?;
    let second_id = define(&mut engine, "future", DefinedNameScope::Workbook, target, 7)?;
    assert_ne!(first_id, second_id);
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );
    assert_eq!(
        formula_presentation_text(&engine.current_version(), formula_address)?,
        "=#NAME?"
    );
    assert_eq!(
        retained_bound.calculation().cell_value(formula_address),
        Some(&number(7.0)?)
    );
    Ok(())
}

#[test]
fn explicit_rename_preserves_identity_updates_presentation_and_dependencies()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let precedent = address(1, 2, 3)?;
    let dependent = address(1, 4, 5)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: precedent,
            value: number(11.0)?,
        },
        2,
    )?;
    let name_id = define(
        &mut engine,
        "budget",
        DefinedNameScope::Workbook,
        precedent,
        3,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: dependent,
            formula: name_formula(ParsedNameReference::WorkbookQualified(
                FormulaLookupName::from_normalized("budget")?,
            ))?,
            presentation: None,
        },
        4,
    )?;
    let renamed = publish(
        &mut engine,
        WorkbookCommand::RenameDefinedName {
            name_id,
            name: DefinedNameName::from_normalized("forecast")?,
        },
        5,
    )?;

    assert_eq!(renamed.version().precedents(dependent), &[precedent]);
    assert_eq!(renamed.version().dependents(precedent), &[dependent]);
    assert_eq!(
        renamed.version().calculation().cell_value(dependent),
        Some(&number(11.0)?)
    );
    assert_eq!(
        formula_presentation_text(renamed.version(), dependent)?,
        "=WORKBOOK!forecast"
    );
    Ok(())
}

#[test]
fn worksheet_scoped_explicit_names_keep_qualification_through_renames() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        2,
    )?;
    let name_id = define(
        &mut engine,
        "budget",
        DefinedNameScope::Worksheet(SheetId::new(2)?),
        address(2, 0, 0)?,
        3,
    )?;
    let dependent = address(1, 0, 0)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: dependent,
            formula: name_formula(ParsedNameReference::WorksheetQualified {
                sheet: FormulaLookupName::from_normalized("sheet2")?,
                name: FormulaLookupName::from_normalized("budget")?,
            })?,
            presentation: None,
        },
        4,
    )?;
    assert_eq!(
        formula_presentation_text(&engine.current_version(), dependent)?,
        "='sheet2'!budget"
    );

    publish(
        &mut engine,
        WorkbookCommand::RenameDefinedName {
            name_id,
            name: DefinedNameName::from_normalized("forecast")?,
        },
        5,
    )?;
    assert_eq!(
        formula_presentation_text(&engine.current_version(), dependent)?,
        "='sheet2'!forecast"
    );

    publish(
        &mut engine,
        WorkbookCommand::RenameSheet {
            sheet_id: SheetId::new(2)?,
            name: SheetName::new(
                "Revenue 2026",
                FormulaLookupName::from_normalized("revenue")?,
            )?,
        },
        6,
    )?;
    assert_eq!(
        formula_presentation_text(&engine.current_version(), dependent)?,
        "='Revenue 2026'!forecast"
    );
    Ok(())
}

#[test]
fn deleting_a_sheet_removes_its_scoped_names_but_not_workbook_definitions()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        2,
    )?;
    let workbook_id = define(
        &mut engine,
        "work_target",
        DefinedNameScope::Workbook,
        address(2, 0, 0)?,
        3,
    )?;
    let local_id = define(
        &mut engine,
        "local_target",
        DefinedNameScope::Worksheet(SheetId::new(2)?),
        address(2, 0, 0)?,
        4,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: address(1, 0, 0)?,
                    formula: name_formula(ParsedNameReference::WorkbookQualified(
                        FormulaLookupName::from_normalized("work_target")?,
                    ))?,
                    presentation: None,
                },
                WorkbookCommand::SetCellFormula {
                    address: address(1, 0, 1)?,
                    formula: name_formula(ParsedNameReference::WorksheetQualified {
                        sheet: FormulaLookupName::from_normalized("sheet2")?,
                        name: FormulaLookupName::from_normalized("local_target")?,
                    })?,
                    presentation: None,
                },
            ],
        },
        5,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::DeleteSheet {
            sheet_id: SheetId::new(2)?,
        },
        6,
    )?;
    let version = engine.current_version();
    assert!(version.canonical().defined_name(workbook_id).is_some());
    assert!(version.canonical().defined_name(local_id).is_none());
    assert_eq!(
        version.calculation().cell_value(address(1, 0, 0)?),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        version.calculation().cell_value(address(1, 0, 1)?),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );
    Ok(())
}

#[test]
fn deleting_a_qualifying_sheet_refreshes_an_unresolved_worksheet_name() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        2,
    )?;
    let formula_address = address(1, 0, 0)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: formula_address,
            formula: name_formula(ParsedNameReference::WorksheetQualified {
                sheet: FormulaLookupName::from_normalized("sheet2")?,
                name: FormulaLookupName::from_normalized("missing")?,
            })?,
            presentation: None,
        },
        3,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );
    assert_eq!(
        formula_presentation_text(&engine.current_version(), formula_address)?,
        "='sheet2'!missing"
    );

    publish(
        &mut engine,
        WorkbookCommand::DeleteSheet {
            sheet_id: SheetId::new(2)?,
        },
        4,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        formula_presentation_text(&engine.current_version(), formula_address)?,
        "=#REF!missing"
    );
    Ok(())
}

#[test]
fn missing_qualifying_sheet_calculates_and_prints_a_reference_error() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine()?;
    let formula_address = address(1, 0, 0)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: formula_address,
            formula: name_formula(ParsedNameReference::WorksheetQualified {
                sheet: FormulaLookupName::from_normalized("missing_sheet")?,
                name: FormulaLookupName::from_normalized("budget")?,
            })?,
            presentation: None,
        },
        2,
    )?;

    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        formula_presentation_text(&engine.current_version(), formula_address)?,
        "=#REF!budget"
    );
    Ok(())
}

#[test]
fn batches_bind_explicit_names_at_formula_command_order() -> Result<(), Box<dyn Error>> {
    let target = address(1, 0, 0)?;
    let formula_address = address(1, 0, 1)?;
    let explicit = || {
        name_formula(ParsedNameReference::WorkbookQualified(
            FormulaLookupName::from_normalized("ordered")?,
        ))
    };

    let mut formula_first = engine()?;
    publish(
        &mut formula_first,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: number(3.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: formula_address,
                    formula: explicit()?,
                    presentation: None,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("ordered")?,
                    scope: DefinedNameScope::Workbook,
                    target,
                },
            ],
        },
        2,
    )?;
    assert_eq!(
        formula_first
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );

    let mut definition_first = engine()?;
    publish(
        &mut definition_first,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: number(3.0)?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("ordered")?,
                    scope: DefinedNameScope::Workbook,
                    target,
                },
                WorkbookCommand::SetCellFormula {
                    address: formula_address,
                    formula: explicit()?,
                    presentation: None,
                },
            ],
        },
        2,
    )?;
    assert_eq!(
        definition_first
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&number(3.0)?)
    );
    Ok(())
}
