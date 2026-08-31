//! Independent eager full-rebuild calculation used by the command oracle.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{
    BinaryOperator, FormulaArgument, FormulaFunctionId, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, UnaryOperator,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, DeterministicRandomSeed, ScalarValue, SpreadsheetError,
    SpreadsheetNumber,
};
use msheet_next_workbook::{DefinedName, Table, Worksheet};

use crate::oracle_cell::OracleCellContent;
use crate::oracle_reference::{
    OracleResolvedReferences, OracleResolvedTarget, resolve_all, semantic_dependencies,
};

pub(crate) struct OracleRebuild {
    pub(crate) values: BTreeMap<CellAddress, ScalarValue>,
    pub(crate) precedents: BTreeMap<CellAddress, Vec<CellAddress>>,
    pub(crate) dependents: BTreeMap<CellAddress, Vec<CellAddress>>,
}

pub(crate) fn recalculate(
    sheets: &[Worksheet],
    defined_names: &[DefinedName],
    tables: &[Table],
    cells: &BTreeMap<CellAddress, OracleCellContent>,
    epoch: &CalculationEpoch,
) -> OracleRebuild {
    let resolved = resolve_all(sheets, defined_names, tables, cells);
    let precedents = semantic_dependencies(&resolved);
    let dependents = reverse_dependencies(&precedents);
    let scheduling_dependencies = formula_scheduling_dependencies(&precedents);
    let cyclic = cyclic_formula_addresses(&scheduling_dependencies);
    let acyclic_dependencies = scheduling_dependencies
        .iter()
        .filter(|(address, _)| !cyclic.contains(address))
        .map(|(address, dependencies)| {
            let dependencies = dependencies
                .iter()
                .filter(|dependency| !cyclic.contains(dependency))
                .copied()
                .collect();
            (*address, dependencies)
        })
        .collect::<BTreeMap<_, Vec<_>>>();
    let mut scheduling_dependents = reverse_dependencies(&acyclic_dependencies);
    let mut pending = acyclic_dependencies
        .iter()
        .map(|(address, dependencies)| (*address, dependencies.len()))
        .collect::<BTreeMap<_, _>>();
    let mut ready = pending
        .iter()
        .filter_map(|(address, count)| (*count == 0).then_some(*address))
        .collect::<BTreeSet<_>>();
    let mut values = literal_values(cells);
    for address in cyclic {
        values.insert(
            address,
            ScalarValue::Error(SpreadsheetError::CircularReference),
        );
    }
    let workbook = OracleWorkbookView { sheets, cells };
    while let Some(address) = ready.pop_first() {
        evaluate(
            address,
            &resolved,
            epoch.random_seed(),
            workbook,
            &mut values,
        );
        release_dependents(
            address,
            &mut scheduling_dependents,
            &mut pending,
            &mut ready,
        );
        pending.remove(&address);
    }
    for address in pending.into_keys() {
        values.insert(address, ScalarValue::Error(SpreadsheetError::Calculation));
    }
    OracleRebuild {
        values,
        precedents,
        dependents,
    }
}

#[derive(Clone, Copy)]
struct OracleWorkbookView<'workbook> {
    sheets: &'workbook [Worksheet],
    cells: &'workbook BTreeMap<CellAddress, OracleCellContent>,
}

fn reverse_dependencies(
    dependencies: &BTreeMap<CellAddress, Vec<CellAddress>>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    let mut reverse = BTreeMap::<CellAddress, Vec<CellAddress>>::new();
    for (dependent, precedents) in dependencies {
        for precedent in precedents {
            reverse.entry(*precedent).or_default().push(*dependent);
        }
    }
    reverse
}

fn formula_scheduling_dependencies(
    precedents: &BTreeMap<CellAddress, Vec<CellAddress>>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    precedents
        .iter()
        .map(|(address, targets)| {
            let formula_targets = targets
                .iter()
                .filter(|target| precedents.contains_key(target))
                .copied()
                .collect();
            (*address, formula_targets)
        })
        .collect()
}

fn cyclic_formula_addresses(
    dependencies: &BTreeMap<CellAddress, Vec<CellAddress>>,
) -> BTreeSet<CellAddress> {
    let mut visited = BTreeSet::new();
    let mut finish_order = Vec::with_capacity(dependencies.len());
    for start in dependencies.keys().copied() {
        if visited.insert(start) {
            finish_depth_first(start, dependencies, &mut visited, &mut finish_order);
        }
    }

    let reverse = reverse_dependencies(dependencies);
    visited.clear();
    let mut cyclic = BTreeSet::new();
    while let Some(start) = finish_order.pop() {
        if !visited.insert(start) {
            continue;
        }
        let component = collect_component(start, &reverse, &mut visited);
        let has_self_loop = component.len() == 1
            && dependencies
                .get(&start)
                .is_some_and(|targets| targets.contains(&start));
        if component.len() > 1 || has_self_loop {
            cyclic.extend(component);
        }
    }
    cyclic
}

fn finish_depth_first(
    start: CellAddress,
    dependencies: &BTreeMap<CellAddress, Vec<CellAddress>>,
    visited: &mut BTreeSet<CellAddress>,
    finish_order: &mut Vec<CellAddress>,
) {
    let mut stack = vec![(start, 0_usize)];
    while let Some((address, next_target)) = stack.pop() {
        let targets = dependencies.get(&address).map_or(&[][..], Vec::as_slice);
        if next_target == targets.len() {
            finish_order.push(address);
            continue;
        }
        stack.push((address, next_target + 1));
        let target = targets[next_target];
        if visited.insert(target) {
            stack.push((target, 0));
        }
    }
}

fn collect_component(
    start: CellAddress,
    reverse: &BTreeMap<CellAddress, Vec<CellAddress>>,
    visited: &mut BTreeSet<CellAddress>,
) -> Vec<CellAddress> {
    let mut component = Vec::new();
    let mut stack = vec![start];
    while let Some(address) = stack.pop() {
        component.push(address);
        let Some(targets) = reverse.get(&address) else {
            continue;
        };
        for target in targets.iter().rev() {
            if visited.insert(*target) {
                stack.push(*target);
            }
        }
    }
    component
}

fn release_dependents(
    address: CellAddress,
    dependents: &mut BTreeMap<CellAddress, Vec<CellAddress>>,
    pending: &mut BTreeMap<CellAddress, usize>,
    ready: &mut BTreeSet<CellAddress>,
) {
    for dependent in dependents.remove(&address).unwrap_or_default() {
        let Some(count) = pending.get_mut(&dependent) else {
            continue;
        };
        let Some(next) = count.checked_sub(1) else {
            continue;
        };
        *count = next;
        if next == 0 {
            ready.insert(dependent);
        }
    }
}

fn literal_values(
    cells: &BTreeMap<CellAddress, OracleCellContent>,
) -> BTreeMap<CellAddress, ScalarValue> {
    cells
        .iter()
        .filter_map(|(address, content)| {
            content.as_literal().map(|value| (*address, value.clone()))
        })
        .collect()
}

fn evaluate(
    address: CellAddress,
    resolved: &BTreeMap<CellAddress, OracleResolvedReferences>,
    random_seed: DeterministicRandomSeed,
    workbook: OracleWorkbookView<'_>,
    values: &mut BTreeMap<CellAddress, ScalarValue>,
) {
    let Some(formula) = workbook
        .cells
        .get(&address)
        .and_then(OracleCellContent::as_formula)
    else {
        return;
    };
    let Some(references) = resolved.get(&address) else {
        return;
    };
    let context = EvaluationContext {
        address,
        random_seed,
        references,
        workbook,
        values,
    };
    values.insert(address, evaluate_node(formula.root(), &context));
}

struct EvaluationContext<'calculation> {
    address: CellAddress,
    random_seed: DeterministicRandomSeed,
    references: &'calculation OracleResolvedReferences,
    workbook: OracleWorkbookView<'calculation>,
    values: &'calculation BTreeMap<CellAddress, ScalarValue>,
}

fn evaluate_node(
    node: &FormulaNode<FormulaReference>,
    context: &EvaluationContext<'_>,
) -> ScalarValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => value.clone(),
        FormulaNodeKind::Unary { operator, operand } => {
            evaluate_unary(*operator, &evaluate_node(operand, context))
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => evaluate_binary(
            *operator,
            &evaluate_node(left, context),
            &evaluate_node(right, context),
        ),
        FormulaNodeKind::Reference(_) => evaluate_reference(node.id(), context),
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } if *function_id == FormulaFunctionId::RAND && arguments.is_empty() => {
            random_value(node.id(), context)
                .unwrap_or(ScalarValue::Error(SpreadsheetError::Calculation))
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } if is_aggregate_function(*function_id) => {
            evaluate_aggregate(*function_id, arguments, context)
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            let values = arguments
                .iter()
                .map(|argument| match argument {
                    FormulaArgument::Omitted => None,
                    FormulaArgument::Expression(expression) => {
                        Some(evaluate_node(expression, context))
                    }
                })
                .collect::<Vec<_>>();
            evaluate_scalar_function(*function_id, &values)
        }
    }
}

fn evaluate_reference(node_id: FormulaNodeId, context: &EvaluationContext<'_>) -> ScalarValue {
    match context.references.target(node_id) {
        Some(OracleResolvedTarget::Cell(address)) => read_cell(
            address,
            context.workbook.sheets,
            context.workbook.cells,
            context.values,
        )
        .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference)),
        Some(OracleResolvedTarget::Range(_)) => ScalarValue::Error(SpreadsheetError::Value),
        Some(OracleResolvedTarget::Invalid) => ScalarValue::Error(SpreadsheetError::Reference),
        Some(OracleResolvedTarget::MissingName) => ScalarValue::Error(SpreadsheetError::Name),
        None => ScalarValue::Error(SpreadsheetError::Calculation),
    }
}

#[derive(Clone, Copy)]
enum OracleAggregateOrigin {
    Direct,
    Referenced,
}

struct OracleAggregateValue {
    origin: OracleAggregateOrigin,
    value: ScalarValue,
}

fn evaluate_aggregate(
    function_id: FormulaFunctionId,
    arguments: &[FormulaArgument<FormulaReference>],
    context: &EvaluationContext<'_>,
) -> ScalarValue {
    let mut values = Vec::new();
    for argument in arguments {
        let FormulaArgument::Expression(expression) = argument else {
            continue;
        };
        if let FormulaNodeKind::Reference(_) = expression.kind() {
            collect_aggregate_reference(expression.id(), context, &mut values);
            continue;
        }
        values.push(OracleAggregateValue {
            origin: OracleAggregateOrigin::Direct,
            value: evaluate_node(expression, context),
        });
    }
    evaluate_collected_aggregate(function_id, &values)
}

fn collect_aggregate_reference(
    node_id: FormulaNodeId,
    context: &EvaluationContext<'_>,
    values: &mut Vec<OracleAggregateValue>,
) {
    match context.references.target(node_id) {
        Some(OracleResolvedTarget::Cell(address)) => {
            values.push(OracleAggregateValue {
                origin: OracleAggregateOrigin::Referenced,
                value: read_or_reference_error(address, context),
            });
        }
        Some(OracleResolvedTarget::Range(range)) => {
            collect_aggregate_range(range, context, values);
        }
        Some(OracleResolvedTarget::Invalid) => values.push(OracleAggregateValue {
            origin: OracleAggregateOrigin::Referenced,
            value: ScalarValue::Error(SpreadsheetError::Reference),
        }),
        Some(OracleResolvedTarget::MissingName) => values.push(OracleAggregateValue {
            origin: OracleAggregateOrigin::Referenced,
            value: ScalarValue::Error(SpreadsheetError::Name),
        }),
        None => values.push(OracleAggregateValue {
            origin: OracleAggregateOrigin::Referenced,
            value: ScalarValue::Error(SpreadsheetError::Calculation),
        }),
    }
}

fn collect_aggregate_range(
    range: msheet_next_semantics::CellRange,
    context: &EvaluationContext<'_>,
    values: &mut Vec<OracleAggregateValue>,
) {
    for address in context.workbook.cells.keys().copied() {
        if !range.contains(address) {
            continue;
        }
        values.push(OracleAggregateValue {
            origin: OracleAggregateOrigin::Referenced,
            value: read_or_reference_error(address, context),
        });
    }
}

fn read_or_reference_error(address: CellAddress, context: &EvaluationContext<'_>) -> ScalarValue {
    read_cell(
        address,
        context.workbook.sheets,
        context.workbook.cells,
        context.values,
    )
    .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference))
}

fn evaluate_collected_aggregate(
    function_id: FormulaFunctionId,
    values: &[OracleAggregateValue],
) -> ScalarValue {
    let mut sum = 0.0;
    let mut count = 0.0;
    let mut extremum: Option<f64> = None;
    for item in values {
        let direct = matches!(item.origin, OracleAggregateOrigin::Direct);
        match function_id {
            FormulaFunctionId::SUM => match &item.value {
                ScalarValue::Number(number) => sum += number.get(),
                ScalarValue::Boolean(value) if direct => {
                    sum += f64::from(u8::from(*value));
                }
                ScalarValue::Error(error) => return ScalarValue::Error(*error),
                ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => {}
            },
            FormulaFunctionId::COUNT => {
                if matches!(item.value, ScalarValue::Number(_))
                    || direct && matches!(item.value, ScalarValue::Boolean(_))
                {
                    count += 1.0;
                }
            }
            FormulaFunctionId::COUNTA => {
                if !matches!(item.value, ScalarValue::Blank) {
                    count += 1.0;
                }
            }
            FormulaFunctionId::MIN | FormulaFunctionId::MAX => {
                let candidate = match &item.value {
                    ScalarValue::Number(number) => Some(number.get()),
                    ScalarValue::Boolean(value) if direct => Some(f64::from(u8::from(*value))),
                    ScalarValue::Text(_) if direct => {
                        return ScalarValue::Error(SpreadsheetError::Value);
                    }
                    ScalarValue::Error(error) => return ScalarValue::Error(*error),
                    ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => None,
                };
                if let Some(candidate) = candidate {
                    update_oracle_extremum(function_id, &mut extremum, candidate);
                }
            }
            FormulaFunctionId::AVERAGE => match &item.value {
                ScalarValue::Number(number) => {
                    sum += number.get();
                    count += 1.0;
                }
                ScalarValue::Error(error) => return ScalarValue::Error(*error),
                ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => {}
            },
            _ => return ScalarValue::Error(SpreadsheetError::Calculation),
        }
    }
    if function_id == FormulaFunctionId::AVERAGE && count == 0.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    let result = match function_id {
        FormulaFunctionId::SUM => sum,
        FormulaFunctionId::COUNT | FormulaFunctionId::COUNTA => count,
        FormulaFunctionId::MIN | FormulaFunctionId::MAX => extremum.unwrap_or(0.0),
        FormulaFunctionId::AVERAGE => sum / count,
        _ => return ScalarValue::Error(SpreadsheetError::Calculation),
    };
    numeric_result(result)
}

fn update_oracle_extremum(
    function_id: FormulaFunctionId,
    extremum: &mut Option<f64>,
    candidate: f64,
) {
    *extremum = Some(extremum.map_or(candidate, |current| {
        if function_id == FormulaFunctionId::MIN {
            current.min(candidate)
        } else {
            current.max(candidate)
        }
    }));
}

const fn is_aggregate_function(function_id: FormulaFunctionId) -> bool {
    matches!(
        function_id,
        FormulaFunctionId::SUM
            | FormulaFunctionId::COUNT
            | FormulaFunctionId::COUNTA
            | FormulaFunctionId::MIN
            | FormulaFunctionId::MAX
            | FormulaFunctionId::AVERAGE
    )
}

fn evaluate_unary(operator: UnaryOperator, value: &ScalarValue) -> ScalarValue {
    let number = match numeric_operand(value) {
        Ok(number) => number,
        Err(error) => return ScalarValue::Error(error),
    };
    let result = match operator {
        UnaryOperator::Positive => number,
        UnaryOperator::Negate => -number,
        UnaryOperator::Percent => number / 100.0,
    };
    numeric_result(result)
}

fn evaluate_binary(
    operator: BinaryOperator,
    left: &ScalarValue,
    right: &ScalarValue,
) -> ScalarValue {
    let left = match numeric_operand(left) {
        Ok(number) => number,
        Err(error) => return ScalarValue::Error(error),
    };
    let right = match numeric_operand(right) {
        Ok(number) => number,
        Err(error) => return ScalarValue::Error(error),
    };
    if operator == BinaryOperator::Divide && right == 0.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    let result = match operator {
        BinaryOperator::Add => left + right,
        BinaryOperator::Subtract => left - right,
        BinaryOperator::Multiply => left * right,
        BinaryOperator::Divide => left / right,
        BinaryOperator::Power => left.powf(right),
        BinaryOperator::Concatenate
        | BinaryOperator::Equal
        | BinaryOperator::NotEqual
        | BinaryOperator::LessThan
        | BinaryOperator::LessThanOrEqual
        | BinaryOperator::GreaterThan
        | BinaryOperator::GreaterThanOrEqual => {
            return ScalarValue::Error(SpreadsheetError::Calculation);
        }
    };
    numeric_result(result)
}

fn numeric_operand(value: &ScalarValue) -> Result<f64, SpreadsheetError> {
    match value {
        ScalarValue::Blank => Ok(0.0),
        ScalarValue::Number(number) => Ok(number.get()),
        ScalarValue::Boolean(value) => Ok(if *value { 1.0 } else { 0.0 }),
        ScalarValue::Text(_) => Err(SpreadsheetError::Value),
        ScalarValue::Error(error) => Err(*error),
    }
}

fn numeric_result(value: f64) -> ScalarValue {
    SpreadsheetNumber::new(value).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}

fn evaluate_scalar_function(
    function_id: FormulaFunctionId,
    arguments: &[Option<ScalarValue>],
) -> ScalarValue {
    if function_id == FormulaFunctionId::ABS {
        return oracle_unary_number(arguments, f64::abs);
    }
    if function_id == FormulaFunctionId::SIGN {
        return oracle_unary_number(arguments, |value| {
            if value < 0.0 {
                -1.0
            } else if value > 0.0 {
                1.0
            } else {
                0.0
            }
        });
    }
    if function_id == FormulaFunctionId::SQRT {
        return oracle_sqrt(arguments);
    }
    if function_id == FormulaFunctionId::ROUND {
        return oracle_round(arguments);
    }
    if function_id == FormulaFunctionId::INT {
        return oracle_unary_number(arguments, f64::floor);
    }
    if function_id == FormulaFunctionId::TRUNC {
        return oracle_trunc(arguments);
    }
    if function_id == FormulaFunctionId::MOD {
        return oracle_mod(arguments);
    }
    if function_id == FormulaFunctionId::POWER {
        return oracle_power(arguments);
    }
    if function_id == FormulaFunctionId::PI {
        return if arguments.is_empty() {
            numeric_result(std::f64::consts::PI)
        } else {
            ScalarValue::Error(SpreadsheetError::Calculation)
        };
    }
    if function_id == FormulaFunctionId::EXP {
        return oracle_unary_number(arguments, f64::exp);
    }
    if function_id == FormulaFunctionId::LN {
        return oracle_positive_logarithm(arguments, f64::ln);
    }
    if function_id == FormulaFunctionId::LOG10 {
        return oracle_positive_logarithm(arguments, f64::log10);
    }
    if function_id == FormulaFunctionId::LOG {
        return oracle_log(arguments);
    }
    ScalarValue::Error(SpreadsheetError::Calculation)
}

fn oracle_unary_number(
    arguments: &[Option<ScalarValue>],
    operation: impl FnOnce(f64) -> f64,
) -> ScalarValue {
    let [Some(argument)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    match numeric_operand(argument) {
        Ok(value) => numeric_result(operation(value)),
        Err(error) => ScalarValue::Error(error),
    }
}

fn oracle_sqrt(arguments: &[Option<ScalarValue>]) -> ScalarValue {
    let [Some(argument)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let value = match numeric_operand(argument) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    if value < 0.0 {
        ScalarValue::Error(SpreadsheetError::Number)
    } else {
        numeric_result(value.sqrt())
    }
}

fn oracle_round(arguments: &[Option<ScalarValue>]) -> ScalarValue {
    let [Some(number), Some(digits)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let number = match numeric_operand(number) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    let digits = match oracle_truncated_integer(digits) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    let Some(shifted) = oracle_shift_base_10(number.abs(), digits) else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    let Some(reverse_digits) = digits.checked_neg() else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    let rounded = shifted.round().copysign(number);
    oracle_shift_base_10(rounded, reverse_digits)
        .map_or(ScalarValue::Error(SpreadsheetError::Number), numeric_result)
}

fn oracle_trunc(arguments: &[Option<ScalarValue>]) -> ScalarValue {
    let (number, digits) = match arguments {
        [Some(number)] | [Some(number), None] => (number, 0),
        [Some(number), Some(digits)] => {
            let digits = match oracle_truncated_integer(digits) {
                Ok(value) => value,
                Err(error) => return ScalarValue::Error(error),
            };
            (number, digits)
        }
        _ => return ScalarValue::Error(SpreadsheetError::Calculation),
    };
    let number = match numeric_operand(number) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    let Some(shifted) = oracle_shift_base_10(number, digits) else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    let Some(reverse_digits) = digits.checked_neg() else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    oracle_shift_base_10(shifted.trunc(), reverse_digits)
        .map_or(ScalarValue::Error(SpreadsheetError::Number), numeric_result)
}

fn oracle_mod(arguments: &[Option<ScalarValue>]) -> ScalarValue {
    let [Some(number), Some(divisor)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let number = match numeric_operand(number) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    let divisor = match numeric_operand(divisor) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    if divisor == 0.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    numeric_result(number - divisor * (number / divisor).floor())
}

fn oracle_power(arguments: &[Option<ScalarValue>]) -> ScalarValue {
    let [Some(base), Some(exponent)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let base = match numeric_operand(base) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    let exponent = match numeric_operand(exponent) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    if base == 0.0 && exponent < 0.0 {
        ScalarValue::Error(SpreadsheetError::DivisionByZero)
    } else {
        numeric_result(base.powf(exponent))
    }
}

fn oracle_positive_logarithm(
    arguments: &[Option<ScalarValue>],
    operation: impl FnOnce(f64) -> f64,
) -> ScalarValue {
    let [Some(argument)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let value = match numeric_operand(argument) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    if value <= 0.0 {
        ScalarValue::Error(SpreadsheetError::Number)
    } else {
        numeric_result(operation(value))
    }
}

#[allow(
    clippy::float_cmp,
    reason = "the independent LOG contract treats exact bases 1 and 10 as semantic cases"
)]
fn oracle_log(arguments: &[Option<ScalarValue>]) -> ScalarValue {
    let ([Some(number)] | [Some(number), _]) = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let number = match numeric_operand(number) {
        Ok(value) => value,
        Err(error) => return ScalarValue::Error(error),
    };
    let base = match arguments {
        [Some(_)] => 10.0,
        [Some(_), None] => 0.0,
        [Some(_), Some(base)] => match numeric_operand(base) {
            Ok(value) => value,
            Err(error) => return ScalarValue::Error(error),
        },
        _ => return ScalarValue::Error(SpreadsheetError::Calculation),
    };
    if number <= 0.0 || base <= 0.0 {
        return ScalarValue::Error(SpreadsheetError::Number);
    }
    if base == 1.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    let result = if base == 10.0 {
        number.log10()
    } else {
        number.log(base)
    };
    numeric_result(result)
}

fn oracle_truncated_integer(value: &ScalarValue) -> Result<i32, SpreadsheetError> {
    let value = numeric_operand(value)?.trunc();
    if value < f64::from(i32::MIN) || value > f64::from(i32::MAX) {
        return Err(SpreadsheetError::Number);
    }
    #[allow(
        clippy::cast_possible_truncation,
        reason = "the finite truncated value is range-checked against i32 immediately above"
    )]
    Ok(value as i32)
}

fn oracle_shift_base_10(value: f64, exponent: i32) -> Option<f64> {
    if value == 0.0 {
        return Some(value);
    }
    let spelling = value.to_string();
    let (mantissa, source_exponent) = match spelling.split_once(['e', 'E']) {
        Some((mantissa, exponent)) => (mantissa, exponent.parse::<i32>().ok()?),
        None => (spelling.as_str(), 0_i32),
    };
    let target_exponent = source_exponent.checked_add(exponent)?;
    let shifted = format!("{mantissa}e{target_exponent}")
        .parse::<f64>()
        .ok()?;
    shifted.is_finite().then_some(shifted)
}

fn random_value(node_id: FormulaNodeId, context: &EvaluationContext<'_>) -> Option<ScalarValue> {
    let value = random_unit_interval(context.random_seed, context.address, node_id, 0)?;
    SpreadsheetNumber::new(value).map(ScalarValue::Number)
}

fn random_unit_interval(
    seed: DeterministicRandomSeed,
    address: CellAddress,
    node_id: FormulaNodeId,
    draw_index: u64,
) -> Option<f64> {
    let mut state = 0x6a09_e667_f3bc_c909_u64;
    let mut word = 0_u64;
    let mut shift = 0_u32;
    for byte in seed.bytes() {
        word |= u64::from(byte) << shift;
        shift += 8;
        if shift == u64::BITS {
            state = oracle_mix(state ^ word);
            word = 0;
            shift = 0;
        }
    }
    state = oracle_mix(state ^ 0x5241_4e44_2d76_3100);
    let sheet_token = address.sheet_id().token();
    let sheet_low = u64::try_from(sheet_token & u128::from(u64::MAX)).ok()?;
    let sheet_high = u64::try_from(sheet_token >> u64::BITS).ok()?;
    state = oracle_mix(state ^ sheet_low);
    state = oracle_mix(state ^ sheet_high);
    let coordinate = address.coordinate();
    let packed_coordinate =
        (u64::from(coordinate.row()) << u32::BITS) | u64::from(coordinate.column());
    state = oracle_mix(state ^ packed_coordinate);
    state = oracle_mix(state ^ u64::try_from(node_id.index()).ok()?);
    state = oracle_mix(state ^ draw_index);
    let significand = state >> 11;
    #[allow(
        clippy::cast_precision_loss,
        reason = "the shifted integer has at most 53 bits and is exactly representable as f64"
    )]
    Some(significand as f64 / 9_007_199_254_740_992.0)
}

const fn oracle_mix(mut value: u64) -> u64 {
    value = (value ^ (value >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    value = (value ^ (value >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    value ^ (value >> 31)
}

fn read_cell(
    address: CellAddress,
    sheets: &[Worksheet],
    cells: &BTreeMap<CellAddress, OracleCellContent>,
    values: &BTreeMap<CellAddress, ScalarValue>,
) -> Option<ScalarValue> {
    sheets
        .iter()
        .any(|sheet| sheet.id() == address.sheet_id())
        .then_some(())?;
    if let Some(value) = values.get(&address) {
        return Some(value.clone());
    }
    match cells.get(&address) {
        None => Some(ScalarValue::Blank),
        Some(OracleCellContent::Literal(value)) => Some(value.clone()),
        Some(OracleCellContent::Formula { .. }) => {
            Some(ScalarValue::Error(SpreadsheetError::Calculation))
        }
    }
}
