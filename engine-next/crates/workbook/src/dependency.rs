//! Exact direct-cell dependency indexes and deterministic SCC scheduling.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::ResolvedCellReferences;
use msheet_next_semantics::{CellAddress, CellRange};

#[derive(Debug)]
pub(crate) struct DependencyIndex {
    precedents: BTreeMap<CellAddress, Vec<CellAddress>>,
    range_precedents: BTreeMap<CellAddress, Vec<CellRange>>,
    dependents: BTreeMap<CellAddress, Vec<CellAddress>>,
}

impl DependencyIndex {
    pub(crate) fn rebuild(resolved: &BTreeMap<CellAddress, ResolvedCellReferences>) -> Self {
        let precedents = resolved
            .iter()
            .map(|(address, references)| {
                let mut cells = references.resolved_cells().collect::<Vec<_>>();
                cells.sort_unstable();
                cells.dedup();
                (*address, cells)
            })
            .collect::<BTreeMap<_, _>>();
        let range_precedents = resolved
            .iter()
            .map(|(address, references)| (*address, unique_ranges(references)))
            .collect::<BTreeMap<_, _>>();
        let mut dependents = BTreeMap::<CellAddress, Vec<CellAddress>>::new();
        for (dependent, dependencies) in &precedents {
            for precedent in dependencies {
                dependents.entry(*precedent).or_default().push(*dependent);
            }
        }
        Self {
            precedents,
            range_precedents,
            dependents,
        }
    }

    pub(crate) fn precedents(&self, address: CellAddress) -> &[CellAddress] {
        self.precedents.get(&address).map_or(&[], Vec::as_slice)
    }

    pub(crate) fn dependents(&self, address: CellAddress) -> &[CellAddress] {
        self.dependents.get(&address).map_or(&[], Vec::as_slice)
    }

    pub(crate) fn range_precedents(&self, address: CellAddress) -> &[CellRange] {
        self.range_precedents
            .get(&address)
            .map_or(&[], Vec::as_slice)
    }

    pub(crate) fn range_dependents(&self, address: CellAddress) -> Vec<CellAddress> {
        self.range_precedents
            .iter()
            .filter_map(|(dependent, ranges)| {
                ranges
                    .iter()
                    .any(|range| range.contains(address))
                    .then_some(*dependent)
            })
            .collect()
    }

    pub(crate) fn formula_count(&self) -> usize {
        self.precedents.len()
    }

    pub(crate) fn evaluation_groups(
        &self,
        formulas: &BTreeSet<CellAddress>,
    ) -> Vec<EvaluationGroup> {
        let graph = formula_graph(&self.precedents, &self.range_precedents, formulas);
        let components = strongly_connected_components(&graph);
        topological_groups(&graph, &components)
    }
}

fn unique_ranges(references: &ResolvedCellReferences) -> Vec<CellRange> {
    let mut ranges = Vec::new();
    for range in references.resolved_ranges() {
        if !ranges.contains(&range) {
            ranges.push(range);
        }
    }
    ranges
}

pub(crate) struct EvaluationGroup {
    pub(crate) cells: Vec<CellAddress>,
    pub(crate) cyclic: bool,
}

fn formula_graph(
    precedents: &BTreeMap<CellAddress, Vec<CellAddress>>,
    range_precedents: &BTreeMap<CellAddress, Vec<CellRange>>,
    formulas: &BTreeSet<CellAddress>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    precedents
        .iter()
        .map(|(formula_address, dependencies)| {
            let mut formula_dependencies = dependencies
                .iter()
                .filter(|address| formulas.contains(address))
                .copied()
                .collect::<Vec<_>>();
            if let Some(ranges) = range_precedents.get(formula_address) {
                formula_dependencies.extend(
                    formulas
                        .iter()
                        .filter(|address| ranges.iter().any(|range| range.contains(**address)))
                        .copied(),
                );
            }
            formula_dependencies.sort_unstable();
            formula_dependencies.dedup();
            (*formula_address, formula_dependencies)
        })
        .collect()
}

fn strongly_connected_components(
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
) -> Vec<Vec<CellAddress>> {
    let finish_order = finishing_order(graph);
    let reverse = reverse_graph(graph);
    let mut assigned = BTreeSet::new();
    let mut components = Vec::new();
    for root in finish_order.into_iter().rev() {
        if !assigned.insert(root) {
            continue;
        }
        let mut component = Vec::new();
        let mut pending = vec![root];
        while let Some(node) = pending.pop() {
            component.push(node);
            push_unassigned_neighbors(node, &reverse, &mut assigned, &mut pending);
        }
        component.sort_unstable();
        components.push(component);
    }
    components
}

fn finishing_order(graph: &BTreeMap<CellAddress, Vec<CellAddress>>) -> Vec<CellAddress> {
    let mut visited = BTreeSet::new();
    let mut order = Vec::with_capacity(graph.len());
    for root in graph.keys().copied() {
        if !visited.insert(root) {
            continue;
        }
        let mut pending = vec![(root, 0)];
        while let Some((node, next_neighbor)) = pending.last_mut() {
            let neighbor = graph
                .get(node)
                .and_then(|neighbors| neighbors.get(*next_neighbor))
                .copied();
            *next_neighbor += usize::from(neighbor.is_some());
            let should_visit = neighbor.is_some_and(|neighbor| visited.insert(neighbor));
            match (neighbor, should_visit) {
                (Some(neighbor), true) => pending.push((neighbor, 0)),
                (Some(_), false) => {}
                (None, _) => order.extend(pending.pop().map(|entry| entry.0)),
            }
        }
    }
    order
}

fn reverse_graph(
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
) -> BTreeMap<CellAddress, Vec<CellAddress>> {
    let mut reverse = graph
        .keys()
        .map(|address| (*address, Vec::new()))
        .collect::<BTreeMap<_, _>>();
    for (dependent, precedents) in graph {
        for precedent in precedents {
            reverse.entry(*precedent).or_default().push(*dependent);
        }
    }
    reverse
}

fn push_unassigned_neighbors(
    node: CellAddress,
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
    assigned: &mut BTreeSet<CellAddress>,
    pending: &mut Vec<CellAddress>,
) {
    let Some(neighbors) = graph.get(&node) else {
        return;
    };
    for neighbor in neighbors.iter().rev() {
        if assigned.insert(*neighbor) {
            pending.push(*neighbor);
        }
    }
}

fn topological_groups(
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
    components: &[Vec<CellAddress>],
) -> Vec<EvaluationGroup> {
    let component_by_cell = components
        .iter()
        .enumerate()
        .flat_map(|(index, cells)| cells.iter().map(move |cell| (*cell, index)))
        .collect::<BTreeMap<_, _>>();
    let dependencies = component_dependencies(graph, components, &component_by_cell);
    let mut dependents = vec![Vec::new(); components.len()];
    for (dependent, precedents) in dependencies.iter().enumerate() {
        for precedent in precedents {
            if let Some(entries) = dependents.get_mut(*precedent) {
                entries.push(dependent);
            }
        }
    }
    schedule_groups(graph, components, &dependencies, &dependents)
}

fn component_dependencies(
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
    components: &[Vec<CellAddress>],
    component_by_cell: &BTreeMap<CellAddress, usize>,
) -> Vec<BTreeSet<usize>> {
    components
        .iter()
        .enumerate()
        .map(|(component, cells)| {
            cells
                .iter()
                .flat_map(|cell| graph.get(cell).into_iter().flatten())
                .filter_map(|precedent| component_by_cell.get(precedent).copied())
                .filter(|precedent| *precedent != component)
                .collect()
        })
        .collect()
}

fn schedule_groups(
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
    components: &[Vec<CellAddress>],
    dependencies: &[BTreeSet<usize>],
    dependents: &[Vec<usize>],
) -> Vec<EvaluationGroup> {
    let mut remaining = dependencies.iter().map(BTreeSet::len).collect::<Vec<_>>();
    let mut ready = BTreeSet::new();
    for (index, count) in remaining.iter().enumerate() {
        enqueue_ready(*count, index, components, &mut ready);
    }
    let mut groups = Vec::with_capacity(components.len());
    while let Some(entry) = ready.pop_first() {
        let index = entry.1;
        if let Some(cells) = components.get(index) {
            groups.push(EvaluationGroup {
                cells: cells.clone(),
                cyclic: is_cyclic_component(graph, cells),
            });
        }
        release_dependents(index, dependents, components, &mut remaining, &mut ready);
    }
    groups
}

fn enqueue_ready(
    remaining: usize,
    index: usize,
    components: &[Vec<CellAddress>],
    ready: &mut BTreeSet<(CellAddress, usize)>,
) {
    if remaining != 0 {
        return;
    }
    if let Some(first) = components.get(index).and_then(|cells| cells.first()) {
        ready.insert((*first, index));
    }
}

fn release_dependents(
    index: usize,
    dependents: &[Vec<usize>],
    components: &[Vec<CellAddress>],
    remaining: &mut [usize],
    ready: &mut BTreeSet<(CellAddress, usize)>,
) {
    let Some(next_groups) = dependents.get(index) else {
        return;
    };
    for dependent in next_groups {
        let Some(count) = remaining.get_mut(*dependent) else {
            continue;
        };
        *count = count.saturating_sub(1);
        enqueue_ready(*count, *dependent, components, ready);
    }
}

fn is_cyclic_component(
    graph: &BTreeMap<CellAddress, Vec<CellAddress>>,
    cells: &[CellAddress],
) -> bool {
    cells.len() > 1
        || cells.first().is_some_and(|cell| {
            graph
                .get(cell)
                .is_some_and(|dependencies| dependencies.contains(cell))
        })
}
