//! Case-insensitive, locale-neutral spreadsheet wildcard patterns.

use std::{iter::Peekable, str::Chars};

#[derive(Clone, Copy, Eq, PartialEq)]
enum WildcardToken {
    Literal(char),
    One,
    Many,
}

pub(super) struct WildcardPattern {
    tokens: Vec<WildcardToken>,
    candidate: Vec<char>,
}

impl WildcardPattern {
    pub(super) fn compile(pattern: &str) -> Self {
        let mut tokens = Vec::new();
        let mut characters = pattern.chars().peekable();
        while let Some(character) = characters.next() {
            match character {
                '~' => push_tilde(&mut tokens, &mut characters),
                '*' => push_many(&mut tokens),
                '?' => tokens.push(WildcardToken::One),
                literal => push_literal(&mut tokens, literal),
            }
        }
        Self {
            tokens,
            candidate: Vec::new(),
        }
    }

    pub(super) fn matches(&mut self, candidate: &str) -> bool {
        self.candidate.clear();
        self.candidate
            .extend(candidate.chars().flat_map(char::to_lowercase));
        greedy_match(&self.tokens, &self.candidate)
    }
}

fn push_tilde(tokens: &mut Vec<WildcardToken>, characters: &mut Peekable<Chars<'_>>) {
    let Some(next) = characters.peek().copied() else {
        push_literal(tokens, '~');
        return;
    };
    if matches!(next, '*' | '?' | '~') {
        characters.next();
        push_literal(tokens, next);
    } else {
        push_literal(tokens, '~');
    }
}

fn push_many(tokens: &mut Vec<WildcardToken>) {
    if tokens.last() != Some(&WildcardToken::Many) {
        tokens.push(WildcardToken::Many);
    }
}

fn push_literal(tokens: &mut Vec<WildcardToken>, literal: char) {
    tokens.extend(literal.to_lowercase().map(WildcardToken::Literal));
}

fn greedy_match(tokens: &[WildcardToken], candidate: &[char]) -> bool {
    let mut token_index = 0;
    let mut candidate_index = 0;
    let mut last_many = None;
    let mut last_many_candidate = 0;
    while candidate_index < candidate.len() {
        match tokens.get(token_index) {
            Some(WildcardToken::Literal(expected))
                if candidate.get(candidate_index) == Some(expected) =>
            {
                token_index += 1;
                candidate_index += 1;
            }
            Some(WildcardToken::One) => {
                token_index += 1;
                candidate_index += 1;
            }
            Some(WildcardToken::Many) => {
                last_many = Some(token_index);
                token_index += 1;
                last_many_candidate = candidate_index;
            }
            Some(WildcardToken::Literal(_)) | None => {
                let Some(many_index) = last_many else {
                    return false;
                };
                last_many_candidate += 1;
                candidate_index = last_many_candidate;
                token_index = many_index + 1;
            }
        }
    }
    while tokens.get(token_index) == Some(&WildcardToken::Many) {
        token_index += 1;
    }
    token_index == tokens.len()
}
