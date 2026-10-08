//! Public regressions for invalid relative references under placement-moving edits.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind,
    ParsedCellReference, ParsedFormula, ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetError, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

struct Scenario {
    label: &'static str,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    rebound_address: CellAddress,
    row: AxisReference,
    column: AxisReference,
    command: WorkbookCommand,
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

fn sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn formula(row: AxisReference, column: AxisReference) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                ParsedSheetReference::Current,
                row,
                column,
            ))),
        ),
    )?)
}

fn apply_differentially(
    engine: &mut WorkbookEngine,
    oracle: &mut EagerWorkbookOracle,
    command: WorkbookCommand,
    token: u128,
) -> Result<(), Box<dyn Error>> {
    let command_epoch = epoch(token)?;
    let expected = oracle.apply(command.clone(), &command_epoch)?;
    let prepared = engine.prepare_command(command, command_epoch)?;
    assert_eq!(prepared.command_result(), &expected);
    engine.publish(prepared)?;
    Ok(())
}

#[allow(
    clippy::too_many_lines,
    reason = "the explicit command matrix keeps each affected structural geometry auditable"
)]
fn scenarios() -> Result<Vec<Scenario>, Box<dyn Error>> {
    let sheet_id = SheetId::new(1)?;
    let one = NonZeroU32::MIN;
    let origin = address(0, 0)?;
    let down = address(1, 0)?;
    let right = address(0, 1)?;
    let bottom = address(u32::MAX, 0)?;
    let bottom_shifted = address(u32::MAX - 1, 0)?;
    let right_edge = address(0, u32::MAX)?;
    let right_edge_shifted = address(0, u32::MAX - 1)?;

    Ok(vec![
        Scenario {
            label: "insert rows",
            formula_address: origin,
            transformed_formula_address: down,
            rebound_address: origin,
            row: AxisReference::Relative(-1),
            column: AxisReference::Relative(0),
            command: WorkbookCommand::InsertRows {
                sheet_id,
                start_row: 0,
                count: one,
            },
        },
        Scenario {
            label: "insert columns",
            formula_address: origin,
            transformed_formula_address: right,
            rebound_address: origin,
            row: AxisReference::Relative(0),
            column: AxisReference::Relative(-1),
            command: WorkbookCommand::InsertColumns {
                sheet_id,
                start_column: 0,
                count: one,
            },
        },
        Scenario {
            label: "insert cells down",
            formula_address: origin,
            transformed_formula_address: down,
            rebound_address: origin,
            row: AxisReference::Relative(-1),
            column: AxisReference::Relative(0),
            command: WorkbookCommand::InsertCellsDown {
                sheet_id,
                start_row: 0,
                count: one,
                start_column: 0,
                column_count: one,
            },
        },
        Scenario {
            label: "insert cells right",
            formula_address: origin,
            transformed_formula_address: right,
            rebound_address: origin,
            row: AxisReference::Relative(0),
            column: AxisReference::Relative(-1),
            command: WorkbookCommand::InsertCellsRight {
                sheet_id,
                start_row: 0,
                row_count: one,
                start_column: 0,
                count: one,
            },
        },
        Scenario {
            label: "delete rows",
            formula_address: bottom,
            transformed_formula_address: bottom_shifted,
            rebound_address: bottom,
            row: AxisReference::Relative(1),
            column: AxisReference::Relative(0),
            command: WorkbookCommand::DeleteRows {
                sheet_id,
                start_row: 0,
                count: one,
            },
        },
        Scenario {
            label: "delete columns",
            formula_address: right_edge,
            transformed_formula_address: right_edge_shifted,
            rebound_address: right_edge,
            row: AxisReference::Relative(0),
            column: AxisReference::Relative(1),
            command: WorkbookCommand::DeleteColumns {
                sheet_id,
                start_column: 0,
                count: one,
            },
        },
        Scenario {
            label: "delete cells up",
            formula_address: bottom,
            transformed_formula_address: bottom_shifted,
            rebound_address: bottom,
            row: AxisReference::Relative(1),
            column: AxisReference::Relative(0),
            command: WorkbookCommand::DeleteCellsUp {
                sheet_id,
                start_row: 0,
                count: one,
                start_column: 0,
                column_count: one,
            },
        },
        Scenario {
            label: "delete cells left",
            formula_address: right_edge,
            transformed_formula_address: right_edge_shifted,
            rebound_address: right_edge,
            row: AxisReference::Relative(0),
            column: AxisReference::Relative(1),
            command: WorkbookCommand::DeleteCellsLeft {
                sheet_id,
                start_row: 0,
                row_count: one,
                start_column: 0,
                count: one,
            },
        },
        Scenario {
            label: "move range",
            formula_address: origin,
            transformed_formula_address: down,
            rebound_address: origin,
            row: AxisReference::Relative(-1),
            column: AxisReference::Relative(0),
            command: WorkbookCommand::MoveRange {
                source: CellRange::new(
                    sheet_id,
                    CellCoordinate::new(0, 0),
                    CellCoordinate::new(1, 1),
                )?,
                target_start: down,
            },
        },
    ])
}

fn assert_invalid_without_dependencies(
    engine: &WorkbookEngine,
    oracle: &EagerWorkbookOracle,
    formula_address: CellAddress,
    rebound_address: CellAddress,
    label: &str,
) {
    let expected = ScalarValue::Error(SpreadsheetError::Reference);
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        Some(&expected),
        "{label}: production calculation"
    );
    assert_eq!(
        oracle.calculated_value(formula_address),
        Some(&expected),
        "{label}: oracle calculation"
    );
    assert!(
        engine
            .current_version()
            .precedents(formula_address)
            .is_empty(),
        "{label}: production precedents"
    );
    assert!(
        oracle.precedents(formula_address).is_empty(),
        "{label}: oracle precedents"
    );
    assert!(
        engine
            .current_version()
            .dependents(rebound_address)
            .is_empty(),
        "{label}: production dependents"
    );
    assert!(
        oracle.dependents(rebound_address).is_empty(),
        "{label}: oracle dependents"
    );
}

#[test]
fn placement_moving_structural_edits_never_rebind_invalid_relative_targets()
-> Result<(), Box<dyn Error>> {
    for (index, scenario) in scenarios()?.into_iter().enumerate() {
        let initial_sheet = sheet()?;
        let mut engine = WorkbookEngine::new(
            RuntimeId::new(u128::try_from(index)? + 1)?,
            WorkbookVersionId::new(1)?,
            CanonicalWorkbook::new(settings()?, initial_sheet.clone()),
            epoch(1)?,
        )?;
        let mut oracle = EagerWorkbookOracle::new(initial_sheet)?;
        let setup = WorkbookCommand::SetCellFormula {
            address: scenario.formula_address,
            formula: formula(scenario.row, scenario.column)?,
        };
        let setup_epoch = epoch(2)?;
        let expected = oracle.apply(setup.clone(), &setup_epoch)?;
        let prepared = engine.prepare_command(setup, setup_epoch)?;
        assert_eq!(prepared.command_result(), &expected, "{}", scenario.label);
        engine.publish(prepared)?;
        assert_invalid_without_dependencies(
            &engine,
            &oracle,
            scenario.formula_address,
            scenario.rebound_address,
            scenario.label,
        );

        let edit_epoch = epoch(3)?;
        let expected = oracle.apply(scenario.command.clone(), &edit_epoch)?;
        let prepared = engine.prepare_command(scenario.command, edit_epoch)?;
        assert_eq!(prepared.command_result(), &expected, "{}", scenario.label);
        engine.publish(prepared)?;

        assert_invalid_without_dependencies(
            &engine,
            &oracle,
            scenario.transformed_formula_address,
            scenario.rebound_address,
            scenario.label,
        );
        assert_eq!(
            engine
                .current_version()
                .canonical()
                .formula_text(scenario.transformed_formula_address),
            Some("=#REF!".to_owned()),
            "{}: durable formula text",
            scenario.label
        );
        assert!(
            oracle.content_matches(
                scenario.transformed_formula_address,
                engine
                    .current_version()
                    .canonical()
                    .cell(scenario.transformed_formula_address)
            )
        );
    }
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "the sequence keeps raw-copy rebinding, marker materialization, marker copying, and exact restoration auditable together"
)]
fn range_copy_rebinds_raw_invalid_references_but_preserves_materialized_markers()
-> Result<(), Box<dyn Error>> {
    let initial_sheet = sheet()?;
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(20)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial_sheet.clone()),
        epoch(1)?,
    )?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet)?;
    let one = NonZeroU32::MIN;
    let sheet_id = SheetId::new(1)?;
    let raw_source = address(0, 0)?;
    let rebinding_literal = address(1, 0)?;
    let rebound_copy = address(2, 0)?;

    apply_differentially(
        &mut engine,
        &mut oracle,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellFormula {
                    address: raw_source,
                    formula: formula(AxisReference::Relative(-1), AxisReference::Relative(0))?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: rebinding_literal,
                    value: ScalarValue::Text("rebound".to_owned()),
                },
            ],
        },
        2,
    )?;
    assert_invalid_without_dependencies(&engine, &oracle, raw_source, raw_source, "raw source");
    assert_eq!(
        engine
            .current_version()
            .canonical()
            .formula_text(raw_source),
        Some("=R[-1]C[0]".to_owned())
    );

    apply_differentially(
        &mut engine,
        &mut oracle,
        WorkbookCommand::CopyRange {
            source: CellRange::new(sheet_id, raw_source.coordinate(), CellCoordinate::new(1, 1))?,
            target_start: rebound_copy,
            name_conflict_resolutions: Vec::new(),
        },
        3,
    )?;
    let rebound_value = ScalarValue::Text("rebound".to_owned());
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(rebound_copy),
        Some(&rebound_value)
    );
    assert_eq!(oracle.calculated_value(rebound_copy), Some(&rebound_value));
    assert_eq!(
        engine.current_version().precedents(rebound_copy),
        &[rebinding_literal]
    );
    assert_eq!(oracle.precedents(rebound_copy), &[rebinding_literal]);
    assert!(oracle.content_matches(
        rebound_copy,
        engine.current_version().canonical().cell(rebound_copy)
    ));

    apply_differentially(
        &mut engine,
        &mut oracle,
        WorkbookCommand::InsertRows {
            sheet_id,
            start_row: 0,
            count: one,
        },
        4,
    )?;
    let marker_source = address(1, 0)?;
    let moved_literal = address(2, 0)?;
    let moved_rebound_copy = address(3, 0)?;
    assert_invalid_without_dependencies(
        &engine,
        &oracle,
        marker_source,
        raw_source,
        "materialized marker",
    );
    assert_eq!(
        engine
            .current_version()
            .canonical()
            .formula_text(marker_source),
        Some("=#REF!".to_owned())
    );
    assert_eq!(
        engine.current_version().precedents(moved_rebound_copy),
        &[moved_literal]
    );
    assert_eq!(oracle.precedents(moved_rebound_copy), &[moved_literal]);
    let before_marker_copy = engine.current_version();

    let marker_copy = address(4, 0)?;
    apply_differentially(
        &mut engine,
        &mut oracle,
        WorkbookCommand::CopyRange {
            source: CellRange::new(
                sheet_id,
                marker_source.coordinate(),
                CellCoordinate::new(2, 1),
            )?,
            target_start: marker_copy,
            name_conflict_resolutions: Vec::new(),
        },
        5,
    )?;
    assert_invalid_without_dependencies(
        &engine,
        &oracle,
        marker_copy,
        moved_rebound_copy,
        "copied marker",
    );
    assert_eq!(
        engine
            .current_version()
            .canonical()
            .formula_text(marker_copy),
        Some("=#REF!".to_owned())
    );
    assert!(oracle.content_matches(
        marker_copy,
        engine.current_version().canonical().cell(marker_copy)
    ));
    let copied_marker = engine.current_version();

    let restored_before =
        engine.publish_restoration(engine.prepare_restoration(&before_marker_copy)?)?;
    assert_eq!(restored_before.version().id(), before_marker_copy.id());
    assert_eq!(
        restored_before.version().canonical(),
        before_marker_copy.canonical()
    );
    assert_eq!(
        restored_before.version().calculation(),
        before_marker_copy.calculation()
    );
    assert_eq!(
        restored_before.version().precedents(moved_rebound_copy),
        before_marker_copy.precedents(moved_rebound_copy)
    );
    assert_eq!(
        restored_before.version().canonical().cell(marker_copy),
        None
    );

    let restored_copy = engine.publish_restoration(engine.prepare_restoration(&copied_marker)?)?;
    assert_eq!(restored_copy.version().id(), copied_marker.id());
    assert_eq!(
        restored_copy.version().canonical(),
        copied_marker.canonical()
    );
    assert_eq!(
        restored_copy.version().calculation(),
        copied_marker.calculation()
    );
    assert_eq!(
        restored_copy.version().precedents(marker_copy),
        copied_marker.precedents(marker_copy)
    );
    assert_eq!(
        restored_copy.version().dependents(moved_literal),
        copied_marker.dependents(moved_literal)
    );
    assert!(oracle.content_matches(
        marker_copy,
        restored_copy.version().canonical().cell(marker_copy)
    ));
    Ok(())
}
