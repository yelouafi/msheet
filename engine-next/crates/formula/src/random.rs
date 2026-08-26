//! Deterministic occurrence-keyed random inputs for volatile formula functions.

use msheet_next_semantics::{CellAddress, DeterministicRandomSeed};

use crate::{FormulaFunctionId, FormulaNodeId};

const INITIAL_STATE: u64 = 0x6a09_e667_f3bc_c909;
const RAND_DOMAIN: u64 = 0x5241_4e44_2d76_3100;
const UNIT_DENOMINATOR: f64 = 9_007_199_254_740_992.0;

/// Formula-layer deterministic random generator for one calculation epoch.
///
/// Each result is derived independently from stable occurrence identity. The
/// generator is reproducible across native and Wasm targets and has no mutable
/// draw order for dependency scheduling to expose.
#[derive(Clone, Copy, Debug)]
pub struct DeterministicRandomGenerator {
    seed_state: u64,
}

impl DeterministicRandomGenerator {
    /// Constructs the generator from all 256 recorded seed bits.
    #[must_use]
    pub fn new(seed: DeterministicRandomSeed) -> Self {
        let mut state = INITIAL_STATE;
        let mut word = 0_u64;
        let mut shift = 0_u32;
        for byte in seed.bytes() {
            word |= u64::from(byte) << shift;
            shift += 8;
            if shift == u64::BITS {
                state = mix(state ^ word);
                word = 0;
                shift = 0;
            }
        }
        Self { seed_state: state }
    }

    /// Returns the finite `[0, 1)` value for one random occurrence and draw.
    ///
    /// `draw_index` is zero for scalar `RAND` and reserves deterministic lanes
    /// for future multi-draw or array-producing random functions. `None` is
    /// returned only when the formula node index cannot be represented as the
    /// contract's fixed-width `u64` key component.
    #[must_use]
    #[allow(
        clippy::cast_precision_loss,
        reason = "the shifted integer has at most 53 bits and is exactly representable as f64"
    )]
    pub fn unit_interval(
        self,
        address: CellAddress,
        node_id: FormulaNodeId,
        draw_index: u64,
    ) -> Option<f64> {
        let node_index = u64::try_from(node_id.index()).ok()?;
        let sheet_token = address.sheet_id().token();
        let sheet_low = u64::try_from(sheet_token & u128::from(u64::MAX)).ok()?;
        let sheet_high = u64::try_from(sheet_token >> u64::BITS).ok()?;
        let coordinate = address.coordinate();
        let packed_coordinate =
            (u64::from(coordinate.row()) << u32::BITS) | u64::from(coordinate.column());
        let mut state = fold(self.seed_state, RAND_DOMAIN);
        state = fold(state, sheet_low);
        state = fold(state, sheet_high);
        state = fold(state, packed_coordinate);
        state = fold(state, node_index);
        state = fold(state, draw_index);
        let significand = state >> 11;
        Some(significand as f64 / UNIT_DENOMINATOR)
    }
}

/// Returns the stable canonical display name of an implemented function.
#[must_use]
pub const fn function_name(function_id: FormulaFunctionId) -> Option<&'static str> {
    if function_id.token() == FormulaFunctionId::RAND.token() {
        Some("RAND")
    } else {
        None
    }
}

const fn mix(mut value: u64) -> u64 {
    value = (value ^ (value >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    value = (value ^ (value >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    value ^ (value >> 31)
}

const fn fold(state: u64, component: u64) -> u64 {
    mix(state ^ component)
}

#[cfg(test)]
mod tests {
    use msheet_next_semantics::{CellAddress, CellCoordinate, DeterministicRandomSeed, SheetId};

    use crate::FormulaNodeId;

    use super::DeterministicRandomGenerator;

    fn address(sheet: u128, row: u32, column: u32) -> CellAddress {
        CellAddress::new(
            SheetId::new(sheet).expect("fixture sheet identity is non-zero"),
            CellCoordinate::new(row, column),
        )
    }

    #[test]
    fn every_key_component_contributes_to_a_reproducible_value() {
        let seed = DeterministicRandomSeed::new(core::array::from_fn(|index| {
            u8::try_from(index).unwrap_or_default()
        }));
        let generator = DeterministicRandomGenerator::new(seed);
        let target = address(1, 2, 3);
        let first = generator
            .unit_interval(target, FormulaNodeId::new(4), 0)
            .expect("fixture node index fits the key contract");
        let replay = DeterministicRandomGenerator::new(seed)
            .unit_interval(target, FormulaNodeId::new(4), 0)
            .expect("fixture node index fits the key contract");

        assert_eq!(first.to_bits(), replay.to_bits());
        assert_eq!(first.to_bits(), 0x3fe6_93eb_c2ba_6e76);
        assert!((0.0..1.0).contains(&first));
        assert_ne!(
            first.to_bits(),
            generator
                .unit_interval(address(2, 2, 3), FormulaNodeId::new(4), 0)
                .expect("fixture key fits")
                .to_bits()
        );
        assert_ne!(
            first.to_bits(),
            generator
                .unit_interval(address(1, 3, 3), FormulaNodeId::new(4), 0)
                .expect("fixture key fits")
                .to_bits()
        );
        assert_ne!(
            first.to_bits(),
            generator
                .unit_interval(address(1, 2, 4), FormulaNodeId::new(4), 0)
                .expect("fixture key fits")
                .to_bits()
        );
        assert_ne!(
            first.to_bits(),
            generator
                .unit_interval(target, FormulaNodeId::new(5), 0)
                .expect("fixture key fits")
                .to_bits()
        );
        assert_ne!(
            first.to_bits(),
            generator
                .unit_interval(target, FormulaNodeId::new(4), 1)
                .expect("fixture key fits")
                .to_bits()
        );

        let mut changed = seed.bytes();
        changed[31] ^= 1;
        let changed_first =
            DeterministicRandomGenerator::new(DeterministicRandomSeed::new(changed))
                .unit_interval(target, FormulaNodeId::new(4), 0)
                .expect("fixture key fits");
        assert_ne!(first.to_bits(), changed_first.to_bits());
    }
}
