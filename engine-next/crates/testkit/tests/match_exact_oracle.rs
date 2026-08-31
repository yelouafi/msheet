//! Independent literal exact-position oracle for bounded `MATCH` vectors.

use std::collections::BTreeMap;
use std::error::Error;
use std::{iter::Peekable, str::Chars};

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetError, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings,
    WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

struct MatchCase {
    source: (u32, u32, u32, u32),
    values: Vec<Option<ScalarValue>>,
    lookup: ScalarValue,
    expected_position: Option<u32>,
}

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

fn bounded_range(source: (u32, u32, u32, u32)) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(source.0, source.1),
        CellCoordinate::new(source.2 + 1, source.3 + 1),
    )?)
}

fn source_addresses(source: (u32, u32, u32, u32)) -> Result<Vec<CellAddress>, Box<dyn Error>> {
    if source.1 == source.3 {
        return (source.0..=source.2)
            .map(|row| address(row, source.1))
            .collect();
    }
    if source.0 == source.2 {
        return (source.1..=source.3)
            .map(|column| address(source.0, column))
            .collect();
    }
    Err("MATCH oracle source must be one-dimensional".into())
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
        RuntimeId::new(97)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn exact_match_formula(
    source: (u32, u32, u32, u32),
    lookup: ScalarValue,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let lookup = FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Scalar(lookup));
    let source = FormulaNode::new(
        FormulaNodeId::new(1),
        FormulaNodeKind::Reference(ParsedReference::Range(ParsedRangeReference::new(
            ParsedSheetReference::Current,
            AxisReference::Absolute(source.0),
            AxisReference::Absolute(source.1),
            AxisReference::Absolute(source.2),
            AxisReference::Absolute(source.3),
        ))),
    );
    let mode = FormulaNode::new(FormulaNodeId::new(2), FormulaNodeKind::Scalar(number(0.0)?));
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(3),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::MATCH,
                arguments: vec![
                    FormulaArgument::Expression(Box::new(lookup)),
                    FormulaArgument::Expression(Box::new(source)),
                    FormulaArgument::Expression(Box::new(mode)),
                ],
            },
        ),
    )?)
}

fn oracle_match(
    lookup: &ScalarValue,
    addresses: &[CellAddress],
    values: &BTreeMap<CellAddress, ScalarValue>,
) -> Result<ScalarValue, Box<dyn Error>> {
    for (index, address) in addresses.iter().enumerate() {
        let candidate = values.get(address).unwrap_or(&ScalarValue::Blank);
        if oracle_equal(lookup, candidate) {
            return number(f64::from(u32::try_from(index + 1)?));
        }
    }
    Ok(ScalarValue::Error(SpreadsheetError::NotAvailable))
}

fn oracle_equal(left: &ScalarValue, right: &ScalarValue) -> bool {
    match (left, right) {
        (ScalarValue::Number(left), ScalarValue::Number(right)) => left == right,
        (ScalarValue::Text(pattern), ScalarValue::Text(candidate)) => {
            oracle_text_matches(pattern, candidate)
        }
        (ScalarValue::Boolean(left), ScalarValue::Boolean(right)) => left == right,
        _ => false,
    }
}

#[derive(Clone, Copy)]
enum OracleToken {
    Literal(char),
    One,
    Many,
}

fn oracle_text_matches(pattern: &str, candidate: &str) -> bool {
    let tokens = oracle_tokens(pattern);
    let candidate = candidate
        .chars()
        .flat_map(char::to_lowercase)
        .collect::<Vec<_>>();
    let mut reachable = vec![false; candidate.len() + 1];
    reachable[0] = true;
    for token in tokens {
        let mut next = vec![false; candidate.len() + 1];
        match token {
            OracleToken::Many => {
                next[0] = reachable[0];
                for index in 1..=candidate.len() {
                    next[index] = reachable[index] || next[index - 1];
                }
            }
            OracleToken::One => {
                next[1..].copy_from_slice(&reachable[..candidate.len()]);
            }
            OracleToken::Literal(expected) => {
                for index in 0..candidate.len() {
                    next[index + 1] = reachable[index] && candidate[index] == expected;
                }
            }
        }
        reachable = next;
    }
    reachable[candidate.len()]
}

fn oracle_tokens(pattern: &str) -> Vec<OracleToken> {
    let mut tokens = Vec::new();
    let mut characters = pattern.chars().peekable();
    while let Some(character) = characters.next() {
        match character {
            '~' => push_oracle_tilde(&mut tokens, &mut characters),
            '*' => tokens.push(OracleToken::Many),
            '?' => tokens.push(OracleToken::One),
            literal => push_oracle_literal(&mut tokens, literal),
        }
    }
    tokens
}

fn push_oracle_tilde(tokens: &mut Vec<OracleToken>, characters: &mut Peekable<Chars<'_>>) {
    let Some(next) = characters.peek().copied() else {
        push_oracle_literal(tokens, '~');
        return;
    };
    if matches!(next, '*' | '?' | '~') {
        characters.next();
        push_oracle_literal(tokens, next);
    } else {
        push_oracle_literal(tokens, '~');
    }
}

fn push_oracle_literal(tokens: &mut Vec<OracleToken>, literal: char) {
    tokens.extend(literal.to_lowercase().map(OracleToken::Literal));
}

fn literal_cases() -> Result<Vec<MatchCase>, Box<dyn Error>> {
    Ok(vec![
        MatchCase {
            source: (0, 0, 2, 0),
            values: vec![
                Some(ScalarValue::Text(String::from("Bananas"))),
                Some(ScalarValue::Text(String::from("Apples"))),
                Some(ScalarValue::Text(String::from("BANANAS"))),
            ],
            lookup: ScalarValue::Text(String::from("bananas")),
            expected_position: Some(1),
        },
        MatchCase {
            source: (0, 1, 0, 3),
            values: vec![
                Some(number(10.0)?),
                Some(number(20.0)?),
                Some(number(20.0)?),
            ],
            lookup: number(20.0)?,
            expected_position: Some(2),
        },
        MatchCase {
            source: (0, 4, 2, 4),
            values: vec![
                None,
                Some(ScalarValue::Text(String::new())),
                Some(number(7.0)?),
            ],
            lookup: ScalarValue::Blank,
            expected_position: None,
        },
        MatchCase {
            source: (0, 5, 2, 5),
            values: vec![
                None,
                Some(ScalarValue::Text(String::new())),
                Some(number(7.0)?),
            ],
            lookup: ScalarValue::Text(String::new()),
            expected_position: Some(2),
        },
        MatchCase {
            source: (0, 6, 2, 6),
            values: vec![
                Some(ScalarValue::Boolean(true)),
                Some(ScalarValue::Boolean(false)),
                Some(ScalarValue::Boolean(true)),
            ],
            lookup: ScalarValue::Boolean(false),
            expected_position: Some(2),
        },
        MatchCase {
            source: (0, 7, 2, 7),
            values: vec![
                Some(ScalarValue::Text(String::from("alpha"))),
                Some(ScalarValue::Text(String::from("beta"))),
                Some(ScalarValue::Text(String::from("gamma"))),
            ],
            lookup: ScalarValue::Text(String::from("missing")),
            expected_position: None,
        },
    ])
}

fn wildcard_values() -> Vec<Option<ScalarValue>> {
    vec![
        Some(ScalarValue::Text(String::from("apple"))),
        Some(ScalarValue::Text(String::from("a*"))),
        Some(ScalarValue::Text(String::from("a?"))),
        Some(ScalarValue::Text(String::from("a~"))),
    ]
}

fn wildcard_cases() -> Vec<MatchCase> {
    [("A*", 1), ("a~*", 2), ("a?", 2), ("a~?", 3), ("a~~", 4)]
        .into_iter()
        .map(|(pattern, expected_position)| MatchCase {
            source: (0, 9, 3, 9),
            values: wildcard_values(),
            lookup: ScalarValue::Text(String::from(pattern)),
            expected_position: Some(expected_position),
        })
        .chain([MatchCase {
            source: (0, 10, 2, 10),
            values: vec![
                None,
                Some(ScalarValue::Text(String::new())),
                Some(ScalarValue::Text(String::from("x"))),
            ],
            lookup: ScalarValue::Text(String::from("*")),
            expected_position: Some(2),
        }])
        .collect()
}

fn cases() -> Result<Vec<MatchCase>, Box<dyn Error>> {
    let mut cases = literal_cases()?;
    cases.extend(wildcard_cases());
    Ok(cases)
}

#[test]
fn production_matches_independent_exact_position_oracle() -> Result<(), Box<dyn Error>> {
    let cases = cases()?;
    let mut engine = engine()?;
    let mut stored_values = BTreeMap::new();
    let mut commands = Vec::new();
    for (case_index, case) in cases.iter().enumerate() {
        let addresses = source_addresses(case.source)?;
        for (address, value) in addresses.into_iter().zip(&case.values) {
            if let Some(value) = value {
                stored_values.insert(address, value.clone());
                commands.push(WorkbookCommand::SetCellLiteral {
                    address,
                    value: value.clone(),
                });
            }
        }
        commands.push(WorkbookCommand::SetCellFormula {
            address: address(10, u32::try_from(case_index)?)?,
            formula: exact_match_formula(case.source, case.lookup.clone())?,
        });
    }
    let publication =
        engine.publish(engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?)?;
    let version = publication.version();
    for (case_index, case) in cases.iter().enumerate() {
        let target = address(10, u32::try_from(case_index)?)?;
        let source_addresses = source_addresses(case.source)?;
        let expected = oracle_match(&case.lookup, &source_addresses, &stored_values)?;
        let declared_expected = case.expected_position.map_or_else(
            || Ok(ScalarValue::Error(SpreadsheetError::NotAvailable)),
            |position| number(f64::from(position)),
        )?;
        assert_eq!(expected, declared_expected);
        assert_eq!(version.calculation().cell_value(target), Some(&expected));
        assert!(version.precedents(target).is_empty());
        assert_eq!(
            version.range_precedents(target),
            &[bounded_range(case.source)?]
        );
    }
    Ok(())
}
