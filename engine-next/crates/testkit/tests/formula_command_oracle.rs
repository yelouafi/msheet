//! Seeded differential coverage for formula commands and exact dependencies.

use std::collections::BTreeSet;
use std::error::Error;
use std::io;

use msheet_next_formula::{
    AxisReference, BinaryOperator, FormulaArgument, FormulaFunctionId, FormulaIrVersion,
    FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedCellReference, ParsedFormula,
    ParsedReference, ParsedSheetReference,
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

const SEED: u64 = 0x5eed_f04d_cafe_2026;
const STEPS: usize = 256;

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
        DeterministicRandomSeed::new([u8::try_from(token % 256)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn initial_sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    Ok(WorkbookEngine::new(
        RuntimeId::new(77)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial_sheet()?),
        epoch(1)?,
    )?)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn address(random: u64) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(
            u32::try_from((random >> 8) % 8)?,
            u32::try_from((random >> 16) % 8)?,
        ),
    ))
}

fn fixed_address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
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

fn formula(
    operator: BinaryOperator,
    left: f64,
    right: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let left = SpreadsheetNumber::new(left).ok_or("left fixture must be finite")?;
    let right = SpreadsheetNumber::new(right).ok_or("right fixture must be finite")?;
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Binary {
                operator,
                left: Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Scalar(ScalarValue::Number(left)),
                )),
                right: Box::new(FormulaNode::new(
                    FormulaNodeId::new(1),
                    FormulaNodeKind::Scalar(ScalarValue::Number(right)),
                )),
            },
        ),
    )?)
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

fn pi_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::PI,
                arguments: Vec::new(),
            },
        ),
    )?)
}

fn empty_sum_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::SUM,
                arguments: Vec::new(),
            },
        ),
    )?)
}

fn scalar_arguments_function_formula(
    function_id: FormulaFunctionId,
    values: Vec<ScalarValue>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let arguments = values
        .into_iter()
        .enumerate()
        .map(|(index, value)| {
            FormulaArgument::Expression(Box::new(FormulaNode::new(
                FormulaNodeId::new(index),
                FormulaNodeKind::Scalar(value),
            )))
        })
        .collect::<Vec<_>>();
    let root_id = arguments.len();
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(root_id),
            FormulaNodeKind::Function {
                function_id,
                arguments,
            },
        ),
    )?)
}

fn unary_function_formula(
    function_id: FormulaFunctionId,
    argument: FormulaNode<ParsedReference>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id,
                arguments: vec![FormulaArgument::Expression(Box::new(argument))],
            },
        ),
    )?)
}

fn unary_scalar_function_formula(
    function_id: FormulaFunctionId,
    value: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    unary_function_formula(
        function_id,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Scalar(number(value)?),
        ),
    )
}

fn round_formula(value: f64, digits: f64) -> Result<ParsedFormula, Box<dyn Error>> {
    binary_function_formula(FormulaFunctionId::ROUND, value, digits)
}

fn binary_function_formula(
    function_id: FormulaFunctionId,
    left: f64,
    right: f64,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let left = SpreadsheetNumber::new(left).ok_or("left fixture must be finite")?;
    let right = SpreadsheetNumber::new(right).ok_or("right fixture must be finite")?;
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(2),
            FormulaNodeKind::Function {
                function_id,
                arguments: vec![
                    FormulaArgument::Expression(Box::new(FormulaNode::new(
                        FormulaNodeId::new(0),
                        FormulaNodeKind::Scalar(ScalarValue::Number(left)),
                    ))),
                    FormulaArgument::Expression(Box::new(FormulaNode::new(
                        FormulaNodeId::new(1),
                        FormulaNodeKind::Scalar(ScalarValue::Number(right)),
                    ))),
                ],
            },
        ),
    )?)
}

fn omitted_trunc_formula(value: f64) -> Result<ParsedFormula, Box<dyn Error>> {
    let value = SpreadsheetNumber::new(value).ok_or("value fixture must be finite")?;
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::TRUNC,
                arguments: vec![
                    FormulaArgument::Expression(Box::new(FormulaNode::new(
                        FormulaNodeId::new(0),
                        FormulaNodeKind::Scalar(ScalarValue::Number(value)),
                    ))),
                    FormulaArgument::Omitted,
                ],
            },
        ),
    )?)
}

fn omitted_log_formula(value: f64) -> Result<ParsedFormula, Box<dyn Error>> {
    let value = SpreadsheetNumber::new(value).ok_or("value fixture must be finite")?;
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::LOG,
                arguments: vec![
                    FormulaArgument::Expression(Box::new(FormulaNode::new(
                        FormulaNodeId::new(0),
                        FormulaNodeKind::Scalar(ScalarValue::Number(value)),
                    ))),
                    FormulaArgument::Omitted,
                ],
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

fn generated_reference_formula(
    row: AxisReference,
    column: AxisReference,
) -> Result<ParsedFormula, Box<dyn Error>> {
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

fn generated_command(
    state: &mut u64,
    step: usize,
) -> Result<(WorkbookCommand, Vec<CellAddress>), Box<dyn Error>> {
    let random = next_random(state);
    let target = address(random)?;
    let left = f64::from(u16::try_from((random >> 24) % 20)?);
    let right = f64::from(u16::try_from((random >> 32) % 6)?);
    let arithmetic = match (random >> 40) % 5 {
        0 => BinaryOperator::Add,
        1 => BinaryOperator::Subtract,
        2 => BinaryOperator::Multiply,
        3 => BinaryOperator::Divide,
        _ => BinaryOperator::Power,
    };
    let precedent = fixed_address(
        u32::try_from((random >> 12) % 8)?,
        u32::try_from((random >> 20) % 8)?,
    )?;
    let choice = random % 23;
    let command = match choice {
        0 => WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Boolean(step.is_multiple_of(2)),
        },
        1 | 2 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: formula(arithmetic, left, right)?,
        },
        3 => WorkbookCommand::ClearCell { address: target },
        4 => WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Text(format!("temporary-{step}")),
                },
                WorkbookCommand::SetCellFormula {
                    address: target,
                    formula: formula(arithmetic, left, right)?,
                },
            ],
        },
        5 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: rand_formula()?,
        },
        6 => WorkbookCommand::Recalculate,
        7 => WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::ClearCell { address: target },
                WorkbookCommand::SetCellFormula {
                    address: target,
                    formula: formula(BinaryOperator::Concatenate, left, right)?,
                },
            ],
        },
        8 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: generated_reference_formula(
                AxisReference::Absolute(precedent.coordinate().row()),
                AxisReference::Absolute(precedent.coordinate().column()),
            )?,
        },
        9 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: generated_reference_formula(
                AxisReference::Relative(-20),
                AxisReference::Absolute(precedent.coordinate().column()),
            )?,
        },
        _ => generated_scalar_function_command(choice, target, precedent, left)?,
    };
    let addresses = match choice {
        6 => Vec::new(),
        8 | 13 => vec![target, precedent],
        _ => vec![target],
    };
    Ok((command, addresses))
}

fn generated_scalar_function_command(
    choice: u64,
    target: CellAddress,
    precedent: CellAddress,
    left: f64,
) -> Result<WorkbookCommand, Box<dyn Error>> {
    let formula = match choice {
        10 => unary_function_formula(
            FormulaFunctionId::ABS,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(-left)?),
            ),
        )?,
        11 => round_formula(left + 0.55, 1.0)?,
        12 => unary_function_formula(
            FormulaFunctionId::SQRT,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(-left - 1.0)?),
            ),
        )?,
        13 => unary_function_formula(
            FormulaFunctionId::SIGN,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                    ParsedSheetReference::Current,
                    AxisReference::Absolute(precedent.coordinate().row()),
                    AxisReference::Absolute(precedent.coordinate().column()),
                ))),
            ),
        )?,
        14 => unary_function_formula(
            FormulaFunctionId::INT,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(-left - 0.5)?),
            ),
        )?,
        15 => unary_function_formula(
            FormulaFunctionId::TRUNC,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(left + 0.75)?),
            ),
        )?,
        16 => binary_function_formula(FormulaFunctionId::MOD, -left - 1.0, 3.0)?,
        17 => binary_function_formula(FormulaFunctionId::POWER, left + 1.0, 2.0)?,
        18 => pi_formula()?,
        19 => unary_function_formula(
            FormulaFunctionId::EXP,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(left)?),
            ),
        )?,
        20 => unary_function_formula(
            FormulaFunctionId::LN,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(left + 1.0)?),
            ),
        )?,
        21 => unary_function_formula(
            FormulaFunctionId::LOG10,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(left + 1.0)?),
            ),
        )?,
        _ => binary_function_formula(FormulaFunctionId::LOG, left + 1.0, 2.0)?,
    };
    Ok(WorkbookCommand::SetCellFormula {
        address: target,
        formula,
    })
}

#[test]
fn seeded_formula_sequences_match_the_eager_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let mut random_state = SEED;
    let mut touched = BTreeSet::new();

    for step in 0..STEPS {
        let (command, command_addresses) = generated_command(&mut random_state, step)?;
        touched.extend(command_addresses);
        let retained = engine.current_version();
        let calculation_epoch = epoch(u128::try_from(step)? + 2)?;
        let expected = oracle.apply(command.clone(), &calculation_epoch);
        let prepared = engine.prepare_command(command, calculation_epoch);

        match (prepared, expected) {
            (Ok(transaction), Ok(expected_result)) => {
                let publication = engine.publish(transaction)?;
                assert_eq!(publication.command_result(), &expected_result);
            }
            (Err(actual), Err(expected)) => {
                assert_eq!(actual, expected, "seed {SEED}, step {step}");
                assert_eq!(engine.current_version().id(), retained.id());
            }
            (actual, expected) => {
                return Err(io::Error::other(format!(
                    "formula oracle divergence at seed {SEED}, step {step}: engine={actual:?}, oracle={expected:?}"
                ))
                .into());
            }
        }

        let version = engine.current_version();
        assert_eq!(version.calculation().version_id(), version.id());
        for address in &touched {
            assert!(
                oracle.content_matches(*address, version.canonical().cell(*address)),
                "canonical divergence at seed {SEED}, step {step}, address {address:?}"
            );
            assert_eq!(
                version.calculation().cell_value(*address),
                oracle.calculated_value(*address),
                "calculation divergence at seed {SEED}, step {step}, address {address:?}"
            );
            assert_eq!(
                version.precedents(*address),
                oracle.precedents(*address),
                "precedent divergence at seed {SEED}, step {step}, address {address:?}"
            );
            assert_eq!(
                version.dependents(*address),
                oracle.dependents(*address),
                "dependent divergence at seed {SEED}, step {step}, address {address:?}"
            );
        }
    }
    Ok(())
}

#[test]
fn scalar_integer_remainder_and_power_fixtures_match_the_independent_oracle()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let addresses = (0..8)
        .map(|column| fixed_address(10, column))
        .collect::<Result<Vec<_>, _>>()?;
    let formulas = vec![
        unary_function_formula(
            FormulaFunctionId::INT,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(-8.9)?),
            ),
        )?,
        unary_function_formula(
            FormulaFunctionId::TRUNC,
            FormulaNode::new(
                FormulaNodeId::new(0),
                FormulaNodeKind::Scalar(number(-8.9)?),
            ),
        )?,
        omitted_trunc_formula(2.5678)?,
        binary_function_formula(FormulaFunctionId::MOD, 3.0, -2.0)?,
        binary_function_formula(FormulaFunctionId::MOD, 5.0, 0.0)?,
        binary_function_formula(FormulaFunctionId::POWER, -1.0, 0.5)?,
        binary_function_formula(FormulaFunctionId::POWER, 10.0, 400.0)?,
        binary_function_formula(FormulaFunctionId::POWER, 0.0, -1.0)?,
    ];
    let command = WorkbookCommand::Batch {
        commands: addresses
            .iter()
            .zip(formulas)
            .map(|(address, formula)| WorkbookCommand::SetCellFormula {
                address: *address,
                formula,
            })
            .collect(),
    };
    let calculation_epoch = epoch(2)?;
    let expected_result = oracle.apply(command.clone(), &calculation_epoch)?;
    let publication = engine.publish(engine.prepare_command(command, calculation_epoch)?)?;

    assert_eq!(publication.command_result(), &expected_result);
    for address in &addresses {
        assert_eq!(
            publication.version().calculation().cell_value(*address),
            oracle.calculated_value(*address)
        );
    }
    let expected_values = [
        number(-9.0)?,
        number(-8.0)?,
        number(2.0)?,
        number(-1.0)?,
        ScalarValue::Error(SpreadsheetError::DivisionByZero),
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Error(SpreadsheetError::DivisionByZero),
    ];
    for (address, expected) in addresses.iter().zip(expected_values) {
        assert_eq!(
            publication.version().calculation().cell_value(*address),
            Some(&expected)
        );
    }
    Ok(())
}

#[test]
fn exponential_and_logarithm_fixtures_match_the_independent_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let addresses = (0..10)
        .map(|column| fixed_address(11, column))
        .collect::<Result<Vec<_>, _>>()?;
    let formulas = vec![
        pi_formula()?,
        unary_scalar_function_formula(FormulaFunctionId::EXP, 2.0)?,
        unary_scalar_function_formula(FormulaFunctionId::LN, 1.0)?,
        unary_scalar_function_formula(FormulaFunctionId::LOG10, 100_000.0)?,
        binary_function_formula(FormulaFunctionId::LOG, 8.0, 2.0)?,
        unary_scalar_function_formula(FormulaFunctionId::LOG, 1000.0)?,
        omitted_log_formula(1000.0)?,
        unary_scalar_function_formula(FormulaFunctionId::LN, 0.0)?,
        binary_function_formula(FormulaFunctionId::LOG, 10.0, 1.0)?,
        unary_scalar_function_formula(FormulaFunctionId::EXP, 1000.0)?,
    ];
    let command = WorkbookCommand::Batch {
        commands: addresses
            .iter()
            .zip(formulas)
            .map(|(address, formula)| WorkbookCommand::SetCellFormula {
                address: *address,
                formula,
            })
            .collect(),
    };
    let calculation_epoch = epoch(2)?;
    let expected_result = oracle.apply(command.clone(), &calculation_epoch)?;
    let publication = engine.publish(engine.prepare_command(command, calculation_epoch)?)?;

    assert_eq!(publication.command_result(), &expected_result);
    for address in &addresses {
        assert_eq!(
            publication.version().calculation().cell_value(*address),
            oracle.calculated_value(*address)
        );
    }
    let expected_values = [
        number(std::f64::consts::PI)?,
        number(2.0_f64.exp())?,
        number(0.0)?,
        number(5.0)?,
        number(3.0)?,
        number(3.0)?,
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Error(SpreadsheetError::DivisionByZero),
        ScalarValue::Error(SpreadsheetError::Number),
    ];
    for (address, expected) in addresses.iter().zip(expected_values) {
        assert_eq!(
            publication.version().calculation().cell_value(*address),
            Some(&expected)
        );
    }
    Ok(())
}

#[test]
fn zero_argument_sum_matches_the_independent_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let address = fixed_address(12, 0)?;
    let command = WorkbookCommand::SetCellFormula {
        address,
        formula: empty_sum_formula()?,
    };
    let calculation_epoch = epoch(2)?;
    let expected_result = oracle.apply(command.clone(), &calculation_epoch)?;
    let publication = engine.publish(engine.prepare_command(command, calculation_epoch)?)?;

    assert_eq!(publication.command_result(), &expected_result);
    assert_eq!(oracle.calculated_value(address), Some(&number(0.0)?));
    assert_eq!(
        publication.version().calculation().cell_value(address),
        oracle.calculated_value(address)
    );
    Ok(())
}

#[test]
fn direct_aggregate_origins_match_the_independent_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let cases = [
        (
            FormulaFunctionId::COUNT,
            vec![
                ScalarValue::Boolean(true),
                ScalarValue::Text(String::from("3")),
                ScalarValue::Error(SpreadsheetError::DivisionByZero),
                number(4.0)?,
            ],
            number(2.0)?,
        ),
        (
            FormulaFunctionId::COUNTA,
            vec![
                ScalarValue::Blank,
                ScalarValue::Text(String::new()),
                ScalarValue::Error(SpreadsheetError::NotAvailable),
                ScalarValue::Boolean(false),
            ],
            number(3.0)?,
        ),
        (
            FormulaFunctionId::MIN,
            vec![ScalarValue::Boolean(true), number(2.0)?],
            number(1.0)?,
        ),
        (
            FormulaFunctionId::MAX,
            vec![ScalarValue::Boolean(false), number(-2.0)?],
            number(0.0)?,
        ),
        (
            FormulaFunctionId::AVERAGE,
            vec![
                ScalarValue::Boolean(true),
                ScalarValue::Text(String::from("12")),
                number(10.0)?,
            ],
            number(10.0)?,
        ),
        (
            FormulaFunctionId::MIN,
            vec![ScalarValue::Text(String::from("2"))],
            ScalarValue::Error(SpreadsheetError::Value),
        ),
    ];
    let commands = cases
        .iter()
        .enumerate()
        .map(|(column, (function_id, values, _))| {
            Ok(WorkbookCommand::SetCellFormula {
                address: fixed_address(13, u32::try_from(column)?)?,
                formula: scalar_arguments_function_formula(*function_id, values.clone())?,
            })
        })
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?;
    let calculation_epoch = epoch(2)?;
    let command = WorkbookCommand::Batch { commands };
    let expected_result = oracle.apply(command.clone(), &calculation_epoch)?;
    let publication = engine.publish(engine.prepare_command(command, calculation_epoch)?)?;

    assert_eq!(publication.command_result(), &expected_result);
    for (column, (_, _, expected)) in cases.iter().enumerate() {
        let address = fixed_address(13, u32::try_from(column)?)?;
        assert_eq!(oracle.calculated_value(address), Some(expected));
        assert_eq!(
            publication.version().calculation().cell_value(address),
            oracle.calculated_value(address)
        );
    }
    Ok(())
}

#[test]
fn equal_relative_formulas_match_the_independent_oracle_after_one_is_edited()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let left_source = fixed_address(0, 0)?;
    let right_source = fixed_address(0, 2)?;
    let left_formula = fixed_address(1, 0)?;
    let right_formula = fixed_address(1, 2)?;
    let addresses = [left_source, right_source, left_formula, right_formula];

    let initial = WorkbookCommand::Batch {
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
            },
            WorkbookCommand::SetCellFormula {
                address: right_formula,
                formula: relative_precedent_formula()?,
            },
        ],
    };
    let initial_epoch = epoch(2)?;
    let expected = oracle.apply(initial.clone(), &initial_epoch)?;
    let publication = engine.publish(engine.prepare_command(initial, initial_epoch)?)?;
    assert_eq!(publication.command_result(), &expected);

    for address in addresses {
        assert!(
            oracle.content_matches(address, publication.version().canonical().cell(address)),
            "canonical mismatch after shared-formula entry at {address:?}"
        );
        assert_eq!(
            publication.version().calculation().cell_value(address),
            oracle.calculated_value(address),
            "calculation mismatch after shared-formula entry at {address:?}"
        );
    }

    let replacement = WorkbookCommand::SetCellLiteral {
        address: left_formula,
        value: number(99.0)?,
    };
    let replacement_epoch = epoch(3)?;
    let expected = oracle.apply(replacement.clone(), &replacement_epoch)?;
    let publication = engine.publish(engine.prepare_command(replacement, replacement_epoch)?)?;
    assert_eq!(publication.command_result(), &expected);

    for address in addresses {
        assert!(
            oracle.content_matches(address, publication.version().canonical().cell(address)),
            "canonical mismatch after isolated edit at {address:?}"
        );
        assert_eq!(
            publication.version().calculation().cell_value(address),
            oracle.calculated_value(address),
            "calculation mismatch after isolated edit at {address:?}"
        );
    }
    assert_eq!(
        publication
            .version()
            .calculation()
            .cell_value(right_formula),
        Some(&number(20.0)?)
    );
    Ok(())
}
