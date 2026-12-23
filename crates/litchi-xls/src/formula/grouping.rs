//! Keep the exact BIFF spelling of literals and references. The renderer
//! wraps every binary operand for native consumers. For the cell property,
//! keep only groups required by precedence or written by PtgParen.

use litchi_sheet::formula::BinaryOp;
use std::sync::Arc;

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

    pub(super) fn sheet_reference(start: usize, prefix: &str, address: &str) -> Self {
        if let Some(name) = prefix.strip_prefix('\'').and_then(|s| s.strip_suffix("'!"))
            && !litchi_sheet::formula::text::needs_quotes(name)
        {
            return Self::formatted(start, [name, "!", address].concat());
        }
        Self::atom(start)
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

    pub(super) fn binary(&mut self, right: &Self, op: BinaryOp, native: &str) {
        self.inner = if self.changed() || right.changed() {
            let l = self.text(&native[self.start..right.start], op.precedence());
            let r = right.text(&native[right.start..], op.precedence() + 1);
            Some(["(", l, op.text(), r, ")"].concat())
        } else {
            None
        };
        self.op = Some(op);
    }

    pub(super) fn wrapped(self, before: &str, after: &str, native: &str) -> Self {
        let inner = if before == "(" {
            // PtgParen explicitly wraps the operand, including at the root.
            Some(["(", self.text(&native[self.start..], 0), ")"].concat())
        } else if matches!(before, "+" | "-")
            && matches!(self.op, Some(BinaryOp::Range | BinaryOp::Intersect))
        {
            // Reference operators bind more tightly than a prefix sign.
            Some([before, self.text(&native[self.start..], 0)].concat())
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
            // Simple formulas keep the native quoted sheet prefix. A lone
            // written pair at the root still needs its explicit spelling.
            .filter(|_| {
                (self.op.is_none() && text[self.start..].starts_with('('))
                    || text.matches('(').nth(1).is_some()
                    || (text[self.start..].starts_with(['-', '+']) && !text.contains("'!"))
            })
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
        assert_eq!(
            super::render_cell(tokens, None).unwrap().display(),
            expected
        );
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

#[test]
fn simple_and_nested_sheet_references_keep_their_display_spelling() {
    let mut context = super::FormulaContext::default();
    context.add_sup_book(&[1, 0, 1, 4]);
    context.add_extern_sheet(&[1, 0, 0, 0, 0, 0, 0, 0]).unwrap();
    for (name, nested) in [
        ("Totals", "Totals!B3+1+2"),
        ("Grand Total", "'Grand Total'!B3+1+2"),
        ("B3", "'B3'!B3+1+2"),
    ] {
        context.set_sheet_names(vec![name.into()]);
        let mut tokens = vec![0x5a, 0, 0, 2, 0, 1, 0xc0];
        let simple = super::render_cell(&tokens, Some(&context)).unwrap();
        assert_eq!(simple.display(), format!("'{name}'!B3"));
        tokens.extend([0x1e, 1, 0, 0x03]);
        let single = super::render_cell(&tokens, Some(&context)).unwrap();
        assert_eq!(single.display(), format!("'{name}'!B3+1"));
        tokens.extend([0x1e, 2, 0, 0x03]);
        let grouped = super::render_cell(&tokens, Some(&context)).unwrap();
        assert_eq!(grouped.display(), nested);
        assert_eq!(grouped.native().as_ref(), format!("=(('{name}'!B3+1)+2)"));
    }
}
