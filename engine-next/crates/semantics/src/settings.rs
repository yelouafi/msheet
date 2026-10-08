//! Versioned workbook settings that affect spreadsheet meaning.

use std::fmt;

/// Version of the semantic compatibility contract.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum SemanticContractVersion {
    /// Initial `msheet-formula-v1` contract.
    MsheetFormulaV1,
}

/// Spreadsheet date serial system.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum DateSystem {
    /// The 1900-based serial system, including its compatibility behavior.
    Excel1900,
    /// The 1904-based serial system.
    Excel1904,
}

/// Date-component order used where parsing semantics require one.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum DateOrder {
    /// Month, then day, then year.
    MonthDayYear,
    /// Day, then month, then year.
    DayMonthYear,
    /// Year, then month, then day.
    YearMonthDay,
}

/// Calculation mode supported by the initial semantic contract.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum CalculationMode {
    /// Formulas calculate when a semantic command publishes a new version.
    Automatic,
}

/// Failure to construct a locale identifier.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct LocaleIdError;

impl fmt::Display for LocaleIdError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a locale identifier must not be empty")
    }
}

impl std::error::Error for LocaleIdError {}

/// Explicit workbook locale identifier.
///
/// Canonicalization and the supported-locale matrix remain adapter and
/// semantic-contract work. This type prevents an absent or ambient locale.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct LocaleId(String);

impl LocaleId {
    /// Constructs a non-empty locale identifier without consulting the host.
    ///
    /// # Errors
    ///
    /// Returns [`LocaleIdError`] when the identifier is empty or whitespace.
    pub fn new(identifier: impl Into<String>) -> Result<Self, LocaleIdError> {
        let identifier = identifier.into();
        if identifier.trim().is_empty() {
            return Err(LocaleIdError);
        }
        Ok(Self(identifier))
    }

    /// Returns the recorded locale identifier.
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.0
    }
}

/// Concrete semantic settings of one canonical workbook.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct WorkbookSemanticSettings {
    contract: SemanticContractVersion,
    date_system: DateSystem,
    locale: LocaleId,
    date_order: DateOrder,
    calculation_mode: CalculationMode,
}

impl WorkbookSemanticSettings {
    /// Constructs settings for the initial automatic-calculation contract.
    #[must_use]
    pub const fn new(
        contract: SemanticContractVersion,
        date_system: DateSystem,
        locale: LocaleId,
        date_order: DateOrder,
    ) -> Self {
        Self {
            contract,
            date_system,
            locale,
            date_order,
            calculation_mode: CalculationMode::Automatic,
        }
    }

    /// Returns the semantic compatibility contract.
    #[must_use]
    pub const fn contract(&self) -> SemanticContractVersion {
        self.contract
    }

    /// Returns the date serial system.
    #[must_use]
    pub const fn date_system(&self) -> DateSystem {
        self.date_system
    }

    /// Returns the explicit workbook locale.
    #[must_use]
    pub const fn locale(&self) -> &LocaleId {
        &self.locale
    }

    /// Returns the semantic date order.
    #[must_use]
    pub const fn date_order(&self) -> DateOrder {
        self.date_order
    }

    /// Returns the calculation mode.
    #[must_use]
    pub const fn calculation_mode(&self) -> CalculationMode {
        self.calculation_mode
    }
}

#[cfg(test)]
mod tests {
    use super::LocaleId;

    #[test]
    fn locale_cannot_fall_back_to_ambient_state() {
        assert!(LocaleId::new("").is_err());
        assert!(LocaleId::new("   ").is_err());
        assert_eq!(
            LocaleId::new("en-US").map(|locale| locale.as_str().to_owned()),
            Ok(String::from("en-US"))
        );
    }
}
