//! Origin-aware, streaming scalar aggregates.

use msheet_next_semantics::{ScalarValue, SpreadsheetError, SpreadsheetNumber};

use super::{FormulaReferenceReader, FunctionInput, FunctionValue};

#[derive(Clone, Copy)]
pub(super) enum AggregateKind {
    Sum,
    Count,
    CountA,
    Min,
    Max,
    Average,
}

#[derive(Clone, Copy)]
enum ValueOrigin {
    Direct,
    Referenced,
}

struct AggregateAccumulator {
    kind: AggregateKind,
    sum: f64,
    count: f64,
    extremum: Option<f64>,
    error: Option<SpreadsheetError>,
}

impl AggregateAccumulator {
    const fn new(kind: AggregateKind) -> Self {
        Self {
            kind,
            sum: 0.0,
            count: 0.0,
            extremum: None,
            error: None,
        }
    }

    fn visit(&mut self, value: &ScalarValue, origin: ValueOrigin) {
        match self.kind {
            AggregateKind::Sum => self.visit_sum(value, origin),
            AggregateKind::Count => self.visit_count(value, origin),
            AggregateKind::CountA => self.visit_count_a(value),
            AggregateKind::Min => self.visit_extremum(value, origin, f64::min),
            AggregateKind::Max => self.visit_extremum(value, origin, f64::max),
            AggregateKind::Average => self.visit_average(value),
        }
    }

    fn visit_sum(&mut self, value: &ScalarValue, origin: ValueOrigin) {
        match value {
            ScalarValue::Number(number) => self.sum += number.get(),
            ScalarValue::Boolean(value) if matches!(origin, ValueOrigin::Direct) => {
                self.sum += f64::from(u8::from(*value));
            }
            ScalarValue::Error(error) => self.error = Some(*error),
            ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => {}
        }
    }

    fn visit_count(&mut self, value: &ScalarValue, origin: ValueOrigin) {
        if matches!(value, ScalarValue::Number(_))
            || matches!(origin, ValueOrigin::Direct) && matches!(value, ScalarValue::Boolean(_))
        {
            self.count += 1.0;
        }
    }

    fn visit_count_a(&mut self, value: &ScalarValue) {
        if !matches!(value, ScalarValue::Blank) {
            self.count += 1.0;
        }
    }

    fn visit_extremum(
        &mut self,
        value: &ScalarValue,
        origin: ValueOrigin,
        operation: impl FnOnce(f64, f64) -> f64,
    ) {
        let candidate = match value {
            ScalarValue::Number(number) => Some(number.get()),
            ScalarValue::Boolean(value) if matches!(origin, ValueOrigin::Direct) => {
                Some(f64::from(u8::from(*value)))
            }
            ScalarValue::Text(_) if matches!(origin, ValueOrigin::Direct) => {
                self.error = Some(SpreadsheetError::Value);
                None
            }
            ScalarValue::Error(error) => {
                self.error = Some(*error);
                None
            }
            ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => None,
        };
        if let Some(candidate) = candidate {
            self.extremum = Some(
                self.extremum
                    .map_or(candidate, |current| operation(current, candidate)),
            );
        }
    }

    fn visit_average(&mut self, value: &ScalarValue) {
        match value {
            ScalarValue::Number(number) => {
                self.sum += number.get();
                self.count += 1.0;
            }
            ScalarValue::Error(error) => self.error = Some(*error),
            ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => {}
        }
    }

    const fn can_continue(&self) -> bool {
        self.error.is_none()
    }

    fn finish(self) -> ScalarValue {
        if let Some(error) = self.error {
            return ScalarValue::Error(error);
        }
        let result = match self.kind {
            AggregateKind::Sum => self.sum,
            AggregateKind::Count | AggregateKind::CountA => self.count,
            AggregateKind::Min | AggregateKind::Max => self.extremum.unwrap_or(0.0),
            AggregateKind::Average if self.count == 0.0 => {
                return ScalarValue::Error(SpreadsheetError::DivisionByZero);
            }
            AggregateKind::Average => self.sum / self.count,
        };
        SpreadsheetNumber::new(result).map_or(
            ScalarValue::Error(SpreadsheetError::Number),
            ScalarValue::Number,
        )
    }
}

pub(super) fn evaluate_aggregate<Reader: FormulaReferenceReader>(
    kind: AggregateKind,
    argument_count: usize,
    mut input: impl FnMut(FunctionInput, &mut Reader) -> Option<FunctionValue>,
    reader: &mut Reader,
) -> ScalarValue {
    let mut accumulator = AggregateAccumulator::new(kind);
    for index in 0..argument_count {
        let Some(value) = input(FunctionInput::Argument(index), reader) else {
            continue;
        };
        match value {
            FunctionValue::Scalar(value) => accumulator.visit(&value, ValueOrigin::Direct),
            FunctionValue::Cell(address) => {
                let value = reader
                    .read_cell(address)
                    .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference));
                accumulator.visit(&value, ValueOrigin::Referenced);
            }
            FunctionValue::Range(range) => reader.visit_range(range, &mut |value| {
                accumulator.visit(value, ValueOrigin::Referenced);
                accumulator.can_continue()
            }),
        }
        if !accumulator.can_continue() {
            break;
        }
    }
    accumulator.finish()
}

#[cfg(test)]
mod tests {
    use std::error::Error;

    use msheet_next_semantics::{
        CellAddress, CellCoordinate, CellRange, ScalarValue, SheetId, SpreadsheetError,
        SpreadsheetNumber,
    };

    use super::{AggregateKind, evaluate_aggregate};
    use crate::function::{FormulaReferenceReader, FunctionInput, FunctionValue};

    enum FixtureArgument {
        Direct(ScalarValue),
        Cell(CellAddress),
        Range(CellRange),
        Omitted,
    }

    struct FixtureReader {
        cell: ScalarValue,
        range: Vec<ScalarValue>,
    }

    impl FormulaReferenceReader for FixtureReader {
        fn read_cell(&mut self, _address: CellAddress) -> Option<ScalarValue> {
            Some(self.cell.clone())
        }

        fn visit_range(
            &mut self,
            _range: CellRange,
            visitor: &mut dyn FnMut(&ScalarValue) -> bool,
        ) {
            visit_fixture_range(&self.range, visitor);
        }

        fn visit_range_positions(
            &mut self,
            _range: CellRange,
            visitor: &mut dyn FnMut(&ScalarValue) -> bool,
        ) {
            visit_fixture_range(&self.range, visitor);
        }
    }

    fn visit_fixture_range(values: &[ScalarValue], visitor: &mut dyn FnMut(&ScalarValue) -> bool) {
        for value in values {
            if !visitor(value) {
                break;
            }
        }
    }

    fn number(value: f64) -> ScalarValue {
        SpreadsheetNumber::new(value).map_or(
            ScalarValue::Error(SpreadsheetError::Number),
            ScalarValue::Number,
        )
    }

    fn address() -> Result<CellAddress, Box<dyn Error>> {
        Ok(CellAddress::new(
            SheetId::new(1)?,
            CellCoordinate::new(0, 0),
        ))
    }

    fn range() -> Result<CellRange, Box<dyn Error>> {
        Ok(CellRange::new(
            SheetId::new(1)?,
            CellCoordinate::new(0, 0),
            CellCoordinate::new(1, 1),
        )?)
    }

    fn evaluate(
        kind: AggregateKind,
        arguments: &[FixtureArgument],
        reader: &mut FixtureReader,
    ) -> ScalarValue {
        evaluate_aggregate(
            kind,
            arguments.len(),
            |input, _| match input {
                FunctionInput::Argument(index) => {
                    arguments.get(index).and_then(|argument| match argument {
                        FixtureArgument::Direct(value) => {
                            Some(FunctionValue::Scalar(value.clone()))
                        }
                        FixtureArgument::Cell(address) => Some(FunctionValue::Cell(*address)),
                        FixtureArgument::Range(range) => Some(FunctionValue::Range(*range)),
                        FixtureArgument::Omitted => None,
                    })
                }
                FunctionInput::EpochRandom => None,
            },
            reader,
        )
    }

    #[test]
    fn count_and_counta_apply_distinct_origin_and_error_rules() -> Result<(), Box<dyn Error>> {
        let range = range()?;
        let mut reader = FixtureReader {
            cell: ScalarValue::Boolean(true),
            range: vec![
                number(2.0),
                ScalarValue::Boolean(true),
                ScalarValue::Text(String::from("3")),
                ScalarValue::Blank,
                ScalarValue::Text(String::new()),
                ScalarValue::Error(SpreadsheetError::DivisionByZero),
            ],
        };
        assert_eq!(
            evaluate(
                AggregateKind::Count,
                &[
                    FixtureArgument::Direct(ScalarValue::Boolean(true)),
                    FixtureArgument::Direct(ScalarValue::Text(String::from("3"))),
                    FixtureArgument::Direct(ScalarValue::Error(SpreadsheetError::DivisionByZero,)),
                    FixtureArgument::Direct(number(4.0)),
                ],
                &mut reader,
            ),
            number(2.0)
        );
        assert_eq!(
            evaluate(
                AggregateKind::Count,
                &[FixtureArgument::Range(range)],
                &mut reader
            ),
            number(1.0)
        );
        assert_eq!(
            evaluate(
                AggregateKind::CountA,
                &[FixtureArgument::Range(range)],
                &mut reader
            ),
            number(5.0)
        );
        Ok(())
    }

    #[test]
    fn extrema_count_direct_booleans_but_ignore_referenced_booleans() -> Result<(), Box<dyn Error>>
    {
        let address = address()?;
        let range = range()?;
        let mut reader = FixtureReader {
            cell: ScalarValue::Boolean(true),
            range: vec![ScalarValue::Boolean(true), number(2.0)],
        };
        assert_eq!(
            evaluate(
                AggregateKind::Min,
                &[
                    FixtureArgument::Direct(ScalarValue::Boolean(true)),
                    FixtureArgument::Direct(number(2.0)),
                ],
                &mut reader,
            ),
            number(1.0)
        );
        assert_eq!(
            evaluate(
                AggregateKind::Min,
                &[FixtureArgument::Range(range)],
                &mut reader
            ),
            number(2.0)
        );
        assert_eq!(
            evaluate(
                AggregateKind::Max,
                &[FixtureArgument::Cell(address)],
                &mut reader
            ),
            number(0.0)
        );
        Ok(())
    }

    #[test]
    fn average_uses_only_numbers_and_empty_averages_divide_by_zero() {
        let mut reader = FixtureReader {
            cell: ScalarValue::Blank,
            range: Vec::new(),
        };
        assert_eq!(
            evaluate(
                AggregateKind::Average,
                &[
                    FixtureArgument::Direct(ScalarValue::Boolean(true)),
                    FixtureArgument::Direct(ScalarValue::Text(String::from("12"))),
                    FixtureArgument::Direct(number(10.0)),
                    FixtureArgument::Omitted,
                ],
                &mut reader,
            ),
            number(10.0)
        );
        assert_eq!(
            evaluate(AggregateKind::Average, &[], &mut reader),
            ScalarValue::Error(SpreadsheetError::DivisionByZero)
        );
    }

    #[test]
    fn extrema_reject_direct_text_and_propagating_aggregates_stop_on_errors() {
        let mut reader = FixtureReader {
            cell: ScalarValue::Blank,
            range: Vec::new(),
        };
        assert_eq!(
            evaluate(
                AggregateKind::Min,
                &[FixtureArgument::Direct(ScalarValue::Text(String::from(
                    "2"
                )))],
                &mut reader,
            ),
            ScalarValue::Error(SpreadsheetError::Value)
        );
        for kind in [
            AggregateKind::Sum,
            AggregateKind::Min,
            AggregateKind::Max,
            AggregateKind::Average,
        ] {
            assert_eq!(
                evaluate(
                    kind,
                    &[FixtureArgument::Direct(ScalarValue::Error(
                        SpreadsheetError::NotAvailable,
                    ))],
                    &mut reader,
                ),
                ScalarValue::Error(SpreadsheetError::NotAvailable)
            );
        }
    }
}
