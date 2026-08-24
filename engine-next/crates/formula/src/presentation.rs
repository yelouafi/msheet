//! Lossless lexical presentation kept separate from canonical meaning.

use std::fmt;

use crate::{CanonicalFormula, FormulaNodeId};

/// Lexical role of one retained formula token.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SyntaxTokenRole {
    /// Whitespace or other non-semantic trivia.
    Trivia,
    /// Parenthesis, separator, or other structural punctuation.
    Punctuation,
    /// Literal spelling linked to a semantic node.
    Literal,
    /// Operator spelling linked to a semantic node.
    Operator,
    /// Function-name spelling linked to a semantic node.
    FunctionName,
    /// Cell, sheet, or defined-name spelling linked to a semantic node.
    Reference,
}

impl SyntaxTokenRole {
    const fn requires_node(self) -> bool {
        matches!(
            self,
            Self::Literal | Self::Operator | Self::FunctionName | Self::Reference
        )
    }
}

/// One immutable lexical token and its optional canonical-node correspondence.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct SyntaxToken {
    role: SyntaxTokenRole,
    text: String,
    node_id: Option<FormulaNodeId>,
}

impl SyntaxToken {
    /// Constructs a retained lexical token.
    ///
    /// # Errors
    ///
    /// Returns [`LosslessSyntaxError`] for empty text or when a semantic token
    /// has no corresponding formula node.
    pub fn new(
        role: SyntaxTokenRole,
        text: impl Into<String>,
        node_id: Option<FormulaNodeId>,
    ) -> Result<Self, LosslessSyntaxError> {
        let text = text.into();
        if text.is_empty() {
            return Err(LosslessSyntaxError::EmptyToken);
        }
        if role.requires_node() && node_id.is_none() {
            return Err(LosslessSyntaxError::MissingSemanticNode);
        }
        Ok(Self {
            role,
            text,
            node_id,
        })
    }

    pub(crate) fn generated(
        role: SyntaxTokenRole,
        text: String,
        node_id: Option<FormulaNodeId>,
    ) -> Self {
        Self {
            role,
            text,
            node_id,
        }
    }

    /// Returns the lexical role.
    #[must_use]
    pub const fn role(&self) -> SyntaxTokenRole {
        self.role
    }

    /// Returns the exact retained spelling or trivia.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// Returns the corresponding formula node, when applicable.
    #[must_use]
    pub const fn node_id(&self) -> Option<FormulaNodeId> {
        self.node_id
    }
}

/// Invalid local invariant in lossless syntax.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum LosslessSyntaxError {
    /// Tokens cannot retain empty slices.
    EmptyToken,
    /// Semantic tokens must correspond to a formula node.
    MissingSemanticNode,
    /// A lossless syntax stream must contain at least one token.
    EmptySyntax,
}

impl fmt::Display for LosslessSyntaxError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid lossless formula syntax: {self:?}")
    }
}

impl std::error::Error for LosslessSyntaxError {}

/// Invalid correspondence between retained syntax and one canonical formula.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum PresentationCorrespondenceError {
    /// A token points outside the canonical formula AST.
    NodeOutOfBounds(FormulaNodeId),
    /// A canonical node has no linked semantic token.
    UnrepresentedNode(FormulaNodeId),
}

impl fmt::Display for PresentationCorrespondenceError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(
            formatter,
            "invalid formula presentation correspondence: {self:?}"
        )
    }
}

impl std::error::Error for PresentationCorrespondenceError {}

/// Lossless ordered tokens whose concatenation is the retained formula source.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct LosslessFormulaSyntax {
    tokens: Vec<SyntaxToken>,
}

impl LosslessFormulaSyntax {
    /// Constructs locally valid lossless syntax.
    ///
    /// Formula-specific correspondence is checked separately during
    /// reconciliation.
    ///
    /// # Errors
    ///
    /// Returns [`LosslessSyntaxError`] when `tokens` is empty.
    pub fn new(tokens: Vec<SyntaxToken>) -> Result<Self, LosslessSyntaxError> {
        if tokens.is_empty() {
            return Err(LosslessSyntaxError::EmptySyntax);
        }
        Ok(Self { tokens })
    }

    pub(crate) fn generated(tokens: Vec<SyntaxToken>) -> Self {
        Self { tokens }
    }

    /// Returns the exact ordered tokens.
    #[must_use]
    pub fn tokens(&self) -> &[SyntaxToken] {
        &self.tokens
    }

    /// Reconstructs the exact retained source spelling and trivia.
    #[must_use]
    pub fn source(&self) -> String {
        self.tokens.iter().map(SyntaxToken::text).collect()
    }

    pub(crate) fn validate_for(
        &self,
        formula: &CanonicalFormula,
    ) -> Result<(), PresentationCorrespondenceError> {
        let mut represented = vec![false; formula.node_count()];
        for token in &self.tokens {
            let Some(node_id) = token.node_id else {
                continue;
            };
            let Some(entry) = represented.get_mut(node_id.index()) else {
                return Err(PresentationCorrespondenceError::NodeOutOfBounds(node_id));
            };
            if token.role.requires_node() {
                *entry = true;
            }
        }
        represented
            .iter()
            .position(|is_represented| !is_represented)
            .map_or(Ok(()), |index| {
                Err(PresentationCorrespondenceError::UnrepresentedNode(
                    FormulaNodeId::new(index),
                ))
            })
    }
}

/// Provenance of the current non-authoritative formula presentation.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum PresentationOrigin {
    /// Valid lossless syntax was retained without lexical changes.
    Preserved,
    /// A deterministic full printer regenerated all tokens.
    Generated,
}

/// Cell-owned presentation companion for one canonical formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FormulaPresentation {
    syntax: LosslessFormulaSyntax,
    origin: PresentationOrigin,
}

impl FormulaPresentation {
    pub(crate) const fn preserved(syntax: LosslessFormulaSyntax) -> Self {
        Self {
            syntax,
            origin: PresentationOrigin::Preserved,
        }
    }

    pub(crate) const fn generated(syntax: LosslessFormulaSyntax) -> Self {
        Self {
            syntax,
            origin: PresentationOrigin::Generated,
        }
    }

    /// Returns the lossless or regenerated token stream.
    #[must_use]
    pub const fn syntax(&self) -> &LosslessFormulaSyntax {
        &self.syntax
    }

    /// Returns whether syntax was preserved or fully regenerated.
    #[must_use]
    pub const fn origin(&self) -> PresentationOrigin {
        self.origin
    }
}
