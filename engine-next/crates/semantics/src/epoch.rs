//! Explicit deterministic inputs shared by one calculation.

use std::fmt;

use crate::{EpochId, SemanticContractVersion};

/// Failure to construct a time-zone identifier.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct TimeZoneIdError;

impl fmt::Display for TimeZoneIdError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a time-zone identifier must not be empty")
    }
}

impl std::error::Error for TimeZoneIdError {}

/// Explicit time-zone identifier recorded for a calculation epoch.
///
/// This initial type prevents host fallback. Its interpretation and supported
/// identifier database remain an open semantic-contract decision.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct TimeZoneId(String);

impl TimeZoneId {
    /// Constructs a non-empty identifier without consulting the host.
    ///
    /// # Errors
    ///
    /// Returns [`TimeZoneIdError`] when the identifier is empty or whitespace.
    pub fn new(identifier: impl Into<String>) -> Result<Self, TimeZoneIdError> {
        let identifier = identifier.into();
        if identifier.trim().is_empty() {
            return Err(TimeZoneIdError);
        }
        Ok(Self(identifier))
    }

    /// Returns the recorded identifier.
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.0
    }
}

/// Seed for deterministic random generation in one calculation epoch.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct DeterministicRandomSeed([u8; 32]);

impl DeterministicRandomSeed {
    /// Constructs a seed from host- or test-supplied bytes.
    #[must_use]
    pub const fn new(bytes: [u8; 32]) -> Self {
        Self(bytes)
    }

    /// Returns the seed bytes.
    #[must_use]
    pub const fn bytes(self) -> [u8; 32] {
        self.0
    }
}

/// Complete deterministic inputs shared by one calculation command.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CalculationEpoch {
    id: EpochId,
    timestamp_milliseconds: i64,
    time_zone: TimeZoneId,
    random_seed: DeterministicRandomSeed,
    semantic_contract: SemanticContractVersion,
}

impl CalculationEpoch {
    /// Constructs an epoch entirely from explicit inputs.
    #[must_use]
    pub const fn new(
        id: EpochId,
        timestamp_milliseconds: i64,
        time_zone: TimeZoneId,
        random_seed: DeterministicRandomSeed,
        semantic_contract: SemanticContractVersion,
    ) -> Self {
        Self {
            id,
            timestamp_milliseconds,
            time_zone,
            random_seed,
            semantic_contract,
        }
    }

    /// Returns the stable epoch identity.
    #[must_use]
    pub const fn id(&self) -> EpochId {
        self.id
    }

    /// Returns milliseconds since the Unix epoch.
    #[must_use]
    pub const fn timestamp_milliseconds(&self) -> i64 {
        self.timestamp_milliseconds
    }

    /// Returns the explicit time-zone identifier.
    #[must_use]
    pub const fn time_zone(&self) -> &TimeZoneId {
        &self.time_zone
    }

    /// Returns the deterministic random seed.
    #[must_use]
    pub const fn random_seed(&self) -> DeterministicRandomSeed {
        self.random_seed
    }

    /// Returns the semantic contract used by the calculation.
    #[must_use]
    pub const fn semantic_contract(&self) -> SemanticContractVersion {
        self.semantic_contract
    }
}

#[cfg(test)]
mod tests {
    use crate::{
        CalculationEpoch, DeterministicRandomSeed, EpochId, SemanticContractVersion, TimeZoneId,
    };

    #[test]
    fn an_epoch_is_reproducible_explicit_data() {
        let epoch = CalculationEpoch::new(
            EpochId::new(7).expect("fixture identity is non-zero"),
            1_777_000_000_000,
            TimeZoneId::new("Africa/Casablanca").expect("fixture time zone is non-empty"),
            DeterministicRandomSeed::new([9; 32]),
            SemanticContractVersion::MsheetFormulaV1,
        );

        assert_eq!(epoch.timestamp_milliseconds(), 1_777_000_000_000);
        assert_eq!(epoch.time_zone().as_str(), "Africa/Casablanca");
        assert_eq!(epoch.random_seed().bytes(), [9; 32]);
    }
}
