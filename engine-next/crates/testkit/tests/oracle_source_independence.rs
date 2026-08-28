//! Structural guard against coupling the oracle back to production formula services.

use std::error::Error;
use std::fs;
use std::path::{Path, PathBuf};

const FORBIDDEN: &[&str] = &[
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
    "formula.insert_rows(",
    "formula.insert_columns(",
    "formula.delete_columns(",
    "formula.delete_rows(",
    "function_name(",
];

#[test]
fn oracle_sources_do_not_call_production_formula_services() -> Result<(), Box<dyn Error>> {
    let source_root = Path::new(env!("CARGO_MANIFEST_DIR")).join("src");
    for path in rust_sources(&source_root)? {
        let source = fs::read_to_string(&path)?;
        for forbidden in FORBIDDEN {
            assert!(
                !source.contains(forbidden),
                "{} contains forbidden production formula API {forbidden}",
                path.display()
            );
        }
    }
    Ok(())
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
