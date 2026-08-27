//! Adversarial differential fixtures for the independent Phase-1 formula oracle.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, BinaryOperator, FormulaArgument, FormulaFunctionId, FormulaIrVersion,
    FormulaLookupName, FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedCellReference,
    ParsedFormula, ParsedNameReference, ParsedReference, ParsedSheetReference, UnaryOperator,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::{EagerWorkbookOracle, OracleCellContent};
use msheet_next_workbook::{
    CanonicalWorkbook, DefinedNameName, DefinedNameScope, PrepareError, SheetName, WorkbookCommand,
    WorkbookEngine, Worksheet,
};

struct Harness {
    engine: WorkbookEngine,
    oracle: EagerWorkbookOracle,
    next_epoch: u128,
}

impl Harness {
    fn new() -> Result<Self, Box<dyn Error>> {
        let sheet = Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?);
        Ok(Self {
            engine: WorkbookEngine::new(
                RuntimeId::new(91)?,
                WorkbookVersionId::new(1)?,
                CanonicalWorkbook::new(settings()?, sheet.clone()),
                epoch(1)?,
            )?,
            oracle: EagerWorkbookOracle::new(sheet)?,
            next_epoch: 2,
        })
    }

    fn apply(&mut self, command: WorkbookCommand) -> Result<(), Box<dyn Error>> {
        let calculation_epoch = epoch(self.next_epoch)?;
        self.next_epoch += 1;
        let expected = self.oracle.apply(command.clone(), &calculation_epoch)?;
        let prepared = self.engine.prepare_command(command, calculation_epoch)?;
        let publication = self.engine.publish(prepared)?;
        assert_eq!(publication.command_result(), &expected);
        for address in self.oracle.cells().keys().copied() {
            assert!(
                self.oracle
                    .content_matches(address, publication.version().canonical().cell(address)),
                "canonical divergence at {address:?}"
            );
            assert_eq!(
                self.oracle.calculated_value(address),
                publication.version().calculation().cell_value(address),
                "calculation divergence at {address:?}"
            );
        }
        Ok(())
    }

    fn reject(&mut self, command: WorkbookCommand) -> Result<PrepareError, Box<dyn Error>> {
        let calculation_epoch = epoch(self.next_epoch)?;
        self.next_epoch += 1;
        let expected = self
            .oracle
            .apply(command.clone(), &calculation_epoch)
            .err()
            .ok_or("oracle unexpectedly accepted invalid formula")?;
        let actual = self
            .engine
            .prepare_command(command, calculation_epoch)
            .err()
            .ok_or("engine unexpectedly accepted invalid formula")?;
        assert_eq!(actual, expected);
        Ok(actual)
    }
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

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture must be finite".into())
}

fn formula(root: FormulaNode<ParsedReference>) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        root,
    )?)
}

fn name_formula(reference: ParsedNameReference) -> Result<ParsedFormula, Box<dyn Error>> {
    formula(FormulaNode::new(
        FormulaNodeId::new(0),
        FormulaNodeKind::Reference(ParsedReference::Name(reference)),
    ))
}

fn set_formula(address: CellAddress, formula: ParsedFormula) -> WorkbookCommand {
    WorkbookCommand::SetCellFormula {
        address,
        formula,
        presentation: None,
    }
}

fn binary_formula(
    operator: BinaryOperator,
    left: ScalarValue,
    right: ScalarValue,
) -> Result<ParsedFormula, Box<dyn Error>> {
    formula(FormulaNode::new(
        FormulaNodeId::new(2),
        FormulaNodeKind::Binary {
            operator,
            left: Box::new(FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(left),
            )),
            right: Box::new(FormulaNode::new(
                FormulaNodeId::new(1),
                FormulaNodeKind::Scalar(right),
            )),
        },
    ))
}

fn oracle_source(oracle: &EagerWorkbookOracle, address: CellAddress) -> Option<String> {
    let OracleCellContent::Formula { presentation, .. } = oracle.content(address)? else {
        return None;
    };
    Some(presentation.syntax().source())
}

struct ReferenceFixture {
    contextual: CellAddress,
    workbook: CellAddress,
    worksheet: CellAddress,
    broken: CellAddress,
    underflow: CellAddress,
}

fn install_scoped_names(harness: &mut Harness) -> Result<(), Box<dyn Error>> {
    harness.apply(WorkbookCommand::AddSheet {
        name: SheetName::from_normalized("Revenue 2026")?,
    })?;
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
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
            WorkbookCommand::DefineName {
                name: DefinedNameName::from_normalized("budget")?,
                scope: DefinedNameScope::Worksheet(SheetId::new(2)?),
                target: address(2, 0, 0)?,
            },
        ],
    })?;
    Ok(())
}

fn enter_reference_cases(harness: &mut Harness) -> Result<ReferenceFixture, Box<dyn Error>> {
    let fixture = ReferenceFixture {
        contextual: address(2, 0, 1)?,
        workbook: address(2, 0, 2)?,
        worksheet: address(2, 0, 3)?,
        broken: address(1, 0, 1)?,
        underflow: address(1, 0, 2)?,
    };
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            set_formula(
                fixture.contextual,
                name_formula(ParsedNameReference::Contextual(
                    FormulaLookupName::from_normalized("budget")?,
                ))?,
            ),
            set_formula(
                fixture.workbook,
                name_formula(ParsedNameReference::WorkbookQualified(
                    FormulaLookupName::from_normalized("budget")?,
                ))?,
            ),
            set_formula(
                fixture.worksheet,
                name_formula(ParsedNameReference::WorksheetQualified {
                    sheet: FormulaLookupName::from_normalized("Revenue 2026")?,
                    name: FormulaLookupName::from_normalized("budget")?,
                })?,
            ),
            set_formula(
                fixture.broken,
                name_formula(ParsedNameReference::WorksheetQualified {
                    sheet: FormulaLookupName::from_normalized("missing")?,
                    name: FormulaLookupName::from_normalized("budget")?,
                })?,
            ),
            set_formula(
                fixture.underflow,
                formula(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                        ParsedSheetReference::Current,
                        AxisReference::Relative(-1),
                        AxisReference::Absolute(0),
                    ))),
                ))?,
            ),
        ],
    })?;
    Ok(fixture)
}

fn rename_scoped_fixture(harness: &mut Harness) -> Result<(), Box<dyn Error>> {
    harness.apply(WorkbookCommand::Batch {
        commands: vec![
            WorkbookCommand::RenameDefinedName {
                name_id: msheet_next_semantics::DefinedNameId::new(1)?,
                name: DefinedNameName::from_normalized("forecast")?,
            },
            WorkbookCommand::RenameDefinedName {
                name_id: msheet_next_semantics::DefinedNameId::new(2)?,
                name: DefinedNameName::from_normalized("local")?,
            },
            WorkbookCommand::RenameSheet {
                sheet_id: SheetId::new(2)?,
                name: SheetName::from_normalized("Revenue Final")?,
            },
        ],
    })?;
    Ok(())
}

#[test]
fn broken_qualifiers_relative_underflow_and_scoped_names_match() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    install_scoped_names(&mut harness)?;
    let fixture = enter_reference_cases(&mut harness)?;

    assert_eq!(
        harness.oracle.calculated_value(fixture.contextual),
        Some(&number(20.0)?)
    );
    assert_eq!(
        harness.oracle.calculated_value(fixture.workbook),
        Some(&number(10.0)?)
    );
    assert_eq!(
        harness.oracle.calculated_value(fixture.worksheet),
        Some(&number(20.0)?)
    );
    assert_eq!(
        harness.oracle.calculated_value(fixture.broken),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        harness.oracle.calculated_value(fixture.underflow),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        oracle_source(&harness.oracle, fixture.contextual).as_deref(),
        Some("=budget")
    );
    assert_eq!(
        oracle_source(&harness.oracle, fixture.workbook).as_deref(),
        Some("=WORKBOOK!budget")
    );
    assert_eq!(
        oracle_source(&harness.oracle, fixture.worksheet).as_deref(),
        Some("='Revenue 2026'!budget")
    );
    assert_eq!(
        oracle_source(&harness.oracle, fixture.broken).as_deref(),
        Some("=#REF!budget")
    );
    rename_scoped_fixture(&mut harness)?;
    assert_eq!(
        harness.oracle.calculated_value(fixture.contextual),
        Some(&ScalarValue::Error(SpreadsheetError::Name))
    );
    assert_eq!(
        oracle_source(&harness.oracle, fixture.workbook).as_deref(),
        Some("=WORKBOOK!forecast")
    );
    assert_eq!(
        oracle_source(&harness.oracle, fixture.worksheet).as_deref(),
        Some("='Revenue Final'!local")
    );
    Ok(())
}

#[test]
fn invalid_functions_and_rand_arity_are_rejected_independently() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    let unknown = FormulaFunctionId::new(99)?;
    let unknown_error = harness.reject(set_formula(
        address(1, 0, 0)?,
        formula(FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: unknown,
                arguments: Vec::new(),
            },
        ))?,
    ))?;
    assert!(matches!(
        unknown_error,
        PrepareError::UnsupportedFormula(
            msheet_next_formula::ReferenceKernelFormulaError::Function { function_id, .. }
        ) if function_id == unknown
    ));

    let arity_error = harness.reject(set_formula(
        address(1, 0, 0)?,
        formula(FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::RAND,
                arguments: vec![FormulaArgument::Expression(Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Scalar(number(1.0)?),
                )))],
            },
        ))?,
    ))?;
    assert!(matches!(
        arity_error,
        PrepareError::UnsupportedFormula(
            msheet_next_formula::ReferenceKernelFormulaError::InvalidFunctionArity {
                actual: 1,
                ..
            }
        )
    ));
    Ok(())
}

#[test]
fn arithmetic_coercion_and_error_precedence_match() -> Result<(), Box<dyn Error>> {
    let mut harness = Harness::new()?;
    let cases = [
        (
            binary_formula(
                BinaryOperator::Add,
                ScalarValue::Blank,
                ScalarValue::Boolean(true),
            )?,
            number(1.0)?,
        ),
        (
            binary_formula(
                BinaryOperator::Add,
                ScalarValue::Text(String::from("x")),
                number(2.0)?,
            )?,
            ScalarValue::Error(SpreadsheetError::Value),
        ),
        (
            binary_formula(
                BinaryOperator::Add,
                ScalarValue::Error(SpreadsheetError::Reference),
                ScalarValue::Error(SpreadsheetError::Name),
            )?,
            ScalarValue::Error(SpreadsheetError::Reference),
        ),
        (
            binary_formula(BinaryOperator::Divide, number(1.0)?, number(0.0)?)?,
            ScalarValue::Error(SpreadsheetError::DivisionByZero),
        ),
        (
            binary_formula(BinaryOperator::Power, number(0.0)?, number(-1.0)?)?,
            ScalarValue::Error(SpreadsheetError::Number),
        ),
        (
            formula(FormulaNode::new(
                FormulaNodeId::new(1),
                FormulaNodeKind::Unary {
                    operator: UnaryOperator::Negate,
                    operand: Box::new(FormulaNode::new(
                        FormulaNodeId::new(0),
                        FormulaNodeKind::Scalar(ScalarValue::Boolean(true)),
                    )),
                },
            ))?,
            number(-1.0)?,
        ),
    ];
    let commands = cases
        .iter()
        .enumerate()
        .map(|(column, (formula, _))| {
            Ok(set_formula(
                address(1, 0, u32::try_from(column)?)?,
                formula.clone(),
            ))
        })
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?;
    harness.apply(WorkbookCommand::Batch { commands })?;
    for (column, (_, expected)) in cases.iter().enumerate() {
        assert_eq!(
            harness
                .oracle
                .calculated_value(address(1, 0, u32::try_from(column)?)?),
            Some(expected)
        );
    }
    Ok(())
}
