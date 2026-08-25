//! Opaque, category-safe semantic identities.

use std::fmt;
use std::num::NonZeroU128;

/// Failure to construct an opaque identity.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct IdentityError;

impl fmt::Display for IdentityError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("an identity token must be non-zero")
    }
}

impl std::error::Error for IdentityError {}

macro_rules! define_identity {
    ($name:ident, $description:literal) => {
        #[doc = $description]
        #[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
        pub struct $name(NonZeroU128);

        impl $name {
            /// Constructs the typed identity from an already validated token.
            #[must_use]
            pub const fn from_non_zero(token: NonZeroU128) -> Self {
                Self(token)
            }

            /// Constructs the typed identity from an opaque non-zero token.
            ///
            /// Token generation and durable encoding belong to the identity's
            /// owning boundary and are deliberately not defined here.
            ///
            /// # Errors
            ///
            /// Returns [`IdentityError`] when `token` is zero.
            pub fn new(token: u128) -> Result<Self, IdentityError> {
                NonZeroU128::new(token).map(Self).ok_or(IdentityError)
            }

            /// Returns the opaque token for equality-preserving transport.
            #[must_use]
            pub const fn token(self) -> u128 {
                self.0.get()
            }
        }
    };
}

define_identity!(SheetId, "Stable identity of a worksheet.");
define_identity!(TableId, "Stable identity of a table.");
define_identity!(TableColumnId, "Stable identity of a table column.");
define_identity!(
    DefinedNameId,
    "Stable identity of a defined-name definition."
);
define_identity!(WorkbookObjectId, "Stable identity of a workbook object.");
define_identity!(
    WorkbookVersionId,
    "Identity of one immutable workbook version."
);
define_identity!(RuntimeId, "Identity of one workbook runtime instance.");
define_identity!(EpochId, "Identity of one calculation epoch.");
define_identity!(
    UnresolvedSheetSymbolId,
    "Identity of an unresolved sheet symbol in prepared runtime."
);
define_identity!(
    NameBindingSymbolId,
    "Identity of a placement-specific prepared name binding."
);

#[cfg(test)]
mod tests {
    use super::{IdentityError, RuntimeId, SheetId};

    #[test]
    fn zero_is_not_an_identity() {
        assert_eq!(SheetId::new(0), Err(IdentityError));
    }

    #[test]
    fn token_round_trips_without_defining_generation_policy() {
        let runtime = RuntimeId::new(42).expect("fixture identity is non-zero");

        assert_eq!(runtime.token(), 42);
    }
}
