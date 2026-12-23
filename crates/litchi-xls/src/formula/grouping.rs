//! Keep the exact BIFF spelling of literals and references. The renderer
//! wraps every binary operand for native consumers. For the cell property,
//! keep only groups required by precedence or written by PtgParen.

use litchi_sheet::formula::BinaryOp;
use std::sync::Arc;

/// Only a written group or a range under percent can require respelling
/// a large integral literal. Check at opcode boundaries, since operand
/// payloads can contain the same bytes as PtgParen or PtgPercent.
#[derive(Default)]
pub(super) struct Projection {
    pub(super) enabled: bool,
    pub(super) decimal: bool,
    grouped: bool,
    large_integer: bool,
}

impl Projection {
    pub(super) fn note_grouping(&mut self, operand: &Operand, before: &str, after: &str) {
        self.grouped |= before == "("
            || (after == "%"
                && matches!(
                    operand.op,
                    Some(BinaryOp::Range | BinaryOp::Intersect | BinaryOp::Union)
                ));
    }

    pub(super) fn needs_decimal(&mut self, value: f64) -> bool {
        if self.enabled && value.abs() > f64::from(u16::MAX) && value.fract() == 0.0 {
            self.large_integer = true;
            return self.decimal;
        }
        false
    }

    pub(super) fn needs_decimal_retry(&self) -> bool {
        self.grouped && self.large_integer && !self.decimal
    }
}

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct Rendered {
    native: Arc<str>,
    display: Option<Arc<str>>,
}

impl Rendered {
    pub(crate) fn native(&self) -> &Arc<str> {
        &self.native
    }

    pub(crate) fn display(&self) -> &str {
        self.display.as_deref().unwrap_or_else(|| {
            let text = self.native.strip_prefix('=').unwrap_or(&self.native);
            text.strip_prefix('(')
                .and_then(|s| s.strip_suffix(')'))
                .unwrap_or(text)
        })
    }

    pub(crate) fn literal(text: Arc<str>) -> Self {
        Self {
            native: text,
            display: None,
        }
    }
}

/// Start of a token's fully parenthesized text and, only when an inner
/// operator loses a wrapper, its compact spelling.
pub(super) struct Operand {
    pub(super) start: usize,
    op: Option<BinaryOp>,
    inner: Option<String>,
}

impl Operand {
    pub(super) fn atom(start: usize) -> Self {
        Self {
            start,
            op: None,
            inner: None,
        }
    }

    fn text<'a>(&'a self, native: &'a str, minimum: u8) -> &'a str {
        let text = self.inner.as_deref().unwrap_or(native);
        // A comma can be bare at the root or on the left of another
        // union. In an argument it would separate two arguments.
        if self.op.is_some_and(|op| {
            op.precedence() >= minimum
                && (op != BinaryOp::Union || minimum == 0 || minimum == op.precedence())
        }) {
            &text[1..text.len() - 1]
        } else {
            text
        }
    }

    pub(super) fn argument<'a>(&'a self, native: &'a str) -> &'a str {
        self.text(native, 1)
    }

    pub(super) fn changed(&self) -> bool {
        self.op.is_some() || self.inner.is_some()
    }

    pub(super) fn formatted(start: usize, text: String) -> Self {
        Self {
            start,
            op: None,
            inner: Some(text),
        }
    }

    pub(super) fn binary(self, right: Self, op: BinaryOp, native: &str) -> Self {
        let operator = op.text();
        let inner = if self.changed() || right.changed() {
            let l = self.text(&native[self.start..right.start], op.precedence());
            let r = right.text(&native[right.start..], op.precedence() + 1);
            Some(["(", l, operator, r, ")"].concat())
        } else {
            None
        };
        Self {
            start: self.start,
            op: Some(op),
            inner,
        }
    }

    pub(super) fn wrapped(self, before: &str, after: &str, native: &str) -> Self {
        let inner = if before == "(" {
            // PtgParen explicitly wraps the operand, including at the root.
            Some(["(", self.text(&native[self.start..], 0), ")"].concat())
        } else {
            self.inner.map(|text| [before, &text, after].concat())
        };
        Self {
            start: self.start,
            op: None,
            inner,
        }
    }

    pub(super) fn finish(self, text: String) -> Rendered {
        let display = self
            .inner
            .as_ref()
            .map(|_| Arc::from(self.text(&text[self.start..], 0)));
        Rendered {
            native: Arc::from(text),
            display,
        }
    }
}

#[test]
fn unions_keep_only_written_groups_and_argument_boundaries() {
    let check = |tokens: &[u8], expected: &str| {
        assert_eq!(super::render_cell(tokens, None).unwrap().display(), expected);
    };
    // References in postfix order, with PtgUnion between successive areas.
    let mut tokens = vec![0x24, 0, 0, 0, 0xc0, 0x24, 0, 0, 1, 0xc0, 0x10];
    let mut inner = tokens.clone();
    inner.push(0x15); // PtgParen around the first two references.
    for group in [&mut tokens, &mut inner] {
        group.extend([0x24, 0, 0, 2, 0xc0, 0x10]);
    }
    inner.push(0x15);
    check(&inner, "((A1,B1),C1)");
    let mut three = tokens.clone();
    three.push(0x15);
    check(&three, "(A1,B1,C1)");
    for mut argument in [tokens.clone(), three] {
        argument.extend([0x22, 1, 4, 0]); // SUM with one argument.
        check(&argument, "SUM((A1,B1,C1))");
    }
    tokens.extend([0x24, 1, 0, 0, 0xc0, 0x10, 0x15]);
    check(&tokens, "(A1,B1,C1,A2)");
}
