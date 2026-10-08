//! Guard against coupling the oracle back to production formula or structural services.

use std::error::Error;
use std::fs;
use std::path::{Path, PathBuf};

const FORBIDDEN_SUBSTRINGS: &[&str] = &[
    "DeterministicFormulaPrinter",
    "ReferenceKernelFormulaValidator",
    "FormulaResolver",
    "ReferenceKernelFormulaResolver",
    "ReferenceKernelFormulaEvaluator",
    "ResolvedCellReferences",
    "ResolvedCellTarget",
    "DeterministicRandomGenerator",
    "FormulaDisplayNames",
    "FormulaEnvironment",
    "FormulaNameEnvironment",
    "FormulaFunctionEnvironment",
    "ReferenceKernelEnvironment",
    ".transform_address(",
    ".transform_target_address(",
    ".transform_source_address(",
    ".transform_coordinate(",
    ".is_identity(",
    ".contains_column(",
    ".contains_row(",
    ".affects_coordinate(",
    ".removes_row(",
    ".removes_column(",
    "function_name(",
    "function_metadata(",
];

const FORBIDDEN_STRUCTURAL_ALGEBRA_TYPES: &[&str] = &[
    "RowInsertion",
    "RowDeletion",
    "ColumnInsertion",
    "ColumnDeletion",
    "CellsDownInsertion",
    "CellsRightInsertion",
    "CellsUpDeletion",
    "CellsLeftDeletion",
    "RangeMove",
    "RangeCopy",
];

const PHASE_TWO_FORMULA_TRANSFORMS: &[&str] = &[
    "formula.insert_rows(",
    "formula.delete_rows(",
    "formula.insert_columns(",
    "formula.delete_columns(",
    "formula.insert_cells_down(",
    "formula.insert_cells_right(",
    "formula.delete_cells_up(",
    "formula.delete_cells_left(",
    "formula.move_range(",
    "formula.copy_range(",
];

#[test]
fn oracle_sources_avoid_production_structural_services() -> Result<(), Box<dyn Error>> {
    let source_root = Path::new(env!("CARGO_MANIFEST_DIR")).join("src");
    for path in rust_sources(&source_root)? {
        let source = fs::read_to_string(&path)?;
        if let Some(forbidden) = forbidden_production_api(&source) {
            panic!(
                "{} contains forbidden production formula or structural API {forbidden}",
                path.display()
            );
        }
    }
    Ok(())
}

#[test]
fn audit_detects_every_phase_two_formula_transform() {
    for forbidden in PHASE_TWO_FORMULA_TRANSFORMS {
        let source = format!("let transformed = {forbidden}/* arguments */);");
        assert_eq!(forbidden_production_api(&source), Some(*forbidden));
    }
}

#[test]
fn audit_detects_production_structural_algebra_reuse() {
    for forbidden in FORBIDDEN_STRUCTURAL_ALGEBRA_TYPES {
        let source = format!("use msheet_next_semantics::{forbidden};");
        assert_eq!(forbidden_production_api(&source), Some(*forbidden));
    }
    for forbidden in FORBIDDEN_SUBSTRINGS
        .iter()
        .filter(|forbidden| forbidden.starts_with('.'))
    {
        let source = format!("let transformed = edit{forbidden}address);");
        assert_eq!(forbidden_production_api(&source), Some(*forbidden));
    }
}

fn forbidden_production_api(source: &str) -> Option<&'static str> {
    PHASE_TWO_FORMULA_TRANSFORMS
        .iter()
        .chain(FORBIDDEN_SUBSTRINGS)
        .copied()
        .find(|forbidden| source.contains(forbidden))
        .or_else(|| {
            source
                .split(|character: char| !character.is_ascii_alphanumeric() && character != '_')
                .find_map(|identifier| {
                    FORBIDDEN_STRUCTURAL_ALGEBRA_TYPES
                        .iter()
                        .copied()
                        .find(|forbidden| identifier == *forbidden)
                })
        })
}

fn rust_sources(root: &Path) -> Result<Vec<PathBuf>, Box<dyn Error>> {
    let mut sources = Vec::new();
    for entry in fs::read_dir(root)? {
        let path = entry?.path();
        if path.is_dir() {
            sources.extend(rust_sources(&path)?);
        } else if path.extension().is_some_and(|extension| extension == "rs") {
            sources.push(path);
        }
    }
    Ok(sources)
}
