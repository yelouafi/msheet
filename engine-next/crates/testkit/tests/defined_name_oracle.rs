//! Differential oracle coverage for defined-name lifecycle and resolution.

use std::collections::BTreeSet;
use std::error::Error;

use msheet_next_formula::{
    FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId, FormulaNodeKind,
    ParsedFormula, ParsedNameReference, ParsedReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, DefinedNameName, DefinedNameScope, SheetName, WorkbookCommand,
    WorkbookEngine, Worksheet,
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

fn apply_and_compare(
    engine: &mut WorkbookEngine,
    oracle: &mut EagerWorkbookOracle,
    command: WorkbookCommand,
    token: u128,
) -> Result<(), Box<dyn Error>> {
    let calculation_epoch = epoch(token)?;
    let expected = oracle.apply(command.clone(), &calculation_epoch)?;
    let transaction = engine.prepare_command(command, calculation_epoch)?;
    let publication = engine.publish(transaction)?;
    assert_eq!(publication.command_result(), &expected);
    let version = publication.version();
    assert_eq!(version.canonical().defined_names(), oracle.defined_names());
    let addresses = version
        .canonical()
        .sheets()
        .iter()
        .flat_map(|sheet| {
            oracle
                .cells()
                .keys()
                .filter(move |address| address.sheet_id() == sheet.id())
                .copied()
        })
        .chain(oracle.cells().keys().copied())
        .collect::<BTreeSet<_>>();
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

#[test]
fn name_lifecycle_shadowing_and_non_rebinding_match_oracle() -> Result<(), Box<dyn Error>> {
    let sheet = initial_sheet()?;
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(10)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, sheet.clone()),
        epoch(1)?,
    )?;
    let mut oracle = EagerWorkbookOracle::new(sheet)?;
    let contextual = name_formula(ParsedNameReference::Contextual(
        FormulaLookupName::from_normalized("budget")?,
    ))?;
    let explicit = name_formula(ParsedNameReference::WorkbookQualified(
        FormulaLookupName::from_normalized("future")?,
    ))?;
    let commands = vec![
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        WorkbookCommand::SetCellLiteral {
            address: address(1, 0, 0)?,
            value: number(10.0)?,
        },
        WorkbookCommand::SetCellLiteral {
            address: address(2, 0, 0)?,
            value: number(20.0)?,
        },
        WorkbookCommand::DefineName {
            name: DefinedNameName::from_normalized("budget")?,
            scope: DefinedNameScope::Workbook,
            target: address(1, 0, 0)?,
        },
        WorkbookCommand::SetCellFormula {
            address: address(2, 0, 1)?,
            formula: contextual,
            presentation: None,
        },
        WorkbookCommand::DefineName {
            name: DefinedNameName::from_normalized("budget")?,
            scope: DefinedNameScope::Worksheet(SheetId::new(2)?),
            target: address(2, 0, 0)?,
        },
        WorkbookCommand::SetCellFormula {
            address: address(1, 0, 1)?,
            formula: explicit,
            presentation: None,
        },
        WorkbookCommand::DefineName {
            name: DefinedNameName::from_normalized("future")?,
            scope: DefinedNameScope::Workbook,
            target: address(1, 0, 0)?,
        },
    ];
    for (index, command) in commands.into_iter().enumerate() {
        apply_and_compare(
            &mut engine,
            &mut oracle,
            command,
            u128::try_from(index)? + 2,
        )?;
    }
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(2, 0, 1)?),
        Some(&number(20.0)?)
    );
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(1, 0, 1)?),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );
    Ok(())
}

#[test]
fn a_name_targeting_its_formula_participates_in_cycle_detection() -> Result<(), Box<dyn Error>> {
    let sheet = initial_sheet()?;
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(10)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, sheet.clone()),
        epoch(1)?,
    )?;
    let mut oracle = EagerWorkbookOracle::new(sheet)?;
    apply_and_compare(
        &mut engine,
        &mut oracle,
        WorkbookCommand::DefineName {
            name: DefinedNameName::from_normalized("self")?,
            scope: DefinedNameScope::Workbook,
            target: address(1, 0, 0)?,
        },
        2,
    )?;
    apply_and_compare(
        &mut engine,
        &mut oracle,
        WorkbookCommand::SetCellFormula {
            address: address(1, 0, 0)?,
            formula: name_formula(ParsedNameReference::Contextual(
                FormulaLookupName::from_normalized("self")?,
            ))?,
            presentation: None,
        },
        3,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(1, 0, 0)?),
        Some(&ScalarValue::Error(SpreadsheetError::CircularReference))
    );
    Ok(())
}
