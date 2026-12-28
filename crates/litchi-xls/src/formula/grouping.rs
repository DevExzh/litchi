//! Keep the exact BIFF spelling of literals and references. The renderer
//! wraps every binary operand for native consumers. For the cell property,
//! keep only groups required by precedence or written by PtgParen.

use litchi_sheet::formula::BinaryOp;
use std::sync::Arc;

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct Rendered {
    native: Arc<str>,
    display: Option<Arc<str>>,
    pub(crate) local: bool,
    pub(crate) first_name: Option<std::num::NonZeroU32>,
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

    /// The display spelling as shared text, without a copy where it has its
    /// own allocation.
    pub(crate) fn display_arc(&self) -> Arc<str> {
        self.display
            .clone()
            .unwrap_or_else(|| Arc::from(self.display()))
    }

    pub(crate) fn literal(text: Arc<str>) -> Self {
        Self {
            native: text,
            display: None,
            local: false,
            first_name: None,
        }
    }
}

/// Start of a token's fully parenthesized text and, only when an inner
/// operator loses a wrapper, its compact spelling.
#[derive(Debug)]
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

    /// Whether the operand's own parentheses are redundant beside an
    /// operator of precedence `minimum`.
    fn drops_parentheses(&self, minimum: u8) -> bool {
        // A comma can be bare at the root or on the left of another
        // union. In an argument it would separate two arguments.
        self.op.is_some_and(|op| {
            op.precedence() >= minimum
                && (op != BinaryOp::Union || minimum == 0 || minimum == op.precedence())
        })
    }

    fn text<'a>(&'a self, native: &'a str, minimum: u8) -> &'a str {
        let text = self.inner.as_deref().unwrap_or(native);
        if self.drops_parentheses(minimum) {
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
            let r = right.text(&native[right.start..], op.precedence() + 1);
            let additional = op.text().len() + r.len() + 2;
            let drops = self.drops_parentheses(op.precedence());
            // Extend the left operand's text in place: a chain of operators
            // would otherwise copy it once for every operator.
            let mut text = self.inner.take().unwrap_or_else(|| {
                let left = &native[self.start..right.start];
                let mut text = String::with_capacity(left.len() + additional);
                text.push_str(left);
                text
            });
            text.reserve(additional);
            if drops {
                // Its opening parenthesis becomes that of the result.
                text.pop();
            } else {
                text.insert(0, '(');
            }
            text.push_str(op.text());
            text.push_str(r);
            text.push(')');
            Some(text)
        } else {
            None
        };
        self.op = Some(op);
    }

    pub(super) fn wrapped(self, before: &str, after: &str, native: &str) -> Self {
        let inner = if before == "(" {
            // PtgParen explicitly wraps the operand, including at the root.
            if self.op.is_some() {
                // The text of an operator already has one pair.
                self.inner.or_else(|| Some(native[self.start..].to_owned()))
            } else {
                Some(["(", self.text(&native[self.start..], 0), ")"].concat())
            }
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

    pub(super) fn finish(
        self,
        text: &str,
        local: bool,
        first_name: Option<std::num::NonZeroU32>,
    ) -> Rendered {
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
            local,
            first_name,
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
        assert!(!simple.local);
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

#[test]
fn replay_recognizes_local_tokens_without_inspecting_literal_bytes() {
    let local = |tokens: &[u8]| super::render_cell(tokens, None).unwrap().local;
    // A1 + 1, and an optimized SUM containing a name opcode as string data.
    assert!(local(&[0x44, 0, 0, 0, 0xc0, 0x1e, 1, 0, 3]));
    assert!(local(&[0x17, 2, 0, 0x23, 0x39, 0x19, 0x10, 0, 0]));
    assert!(local(&[0x1e, 3, 0, 0x41, 24, 0])); // ABS(3)
    assert!(!local(&[0x1e, 1, 0, 0x1e, 2, 0, 0x11])); // 1:2
    assert!(!local(&[0x42, 0, 0, 0x80])); // macro command
}

#[test]
fn replay_checks_names_and_hidden_functions_in_each_operand_class() {
    use litchi_sheet::names::{NameBinding, NameScope};
    let mut context = super::FormulaContext::default();
    let rate = NameBinding::new(0, NameScope::Workbook, None, "Rate".into());
    let mut function = NameBinding::new(1, NameScope::Workbook, None, "_xlfn.SEQUENCE".into());
    function.kind.function = true;
    context.set_scoped_defined_names(vec![Some(rate), Some(function)]);
    for op in [0x23, 0x43, 0x63] {
        let name = super::render_cell(&[op, 1, 0, 0, 0], Some(&context)).unwrap();
        assert!(!name.local);
        assert_eq!(name.first_name.unwrap().get(), 1);
        let call = [op, 2, 0, 0, 0, 0x1e, 3, 0, 0x42, 2, 255, 0];
        let array = super::render_cell(&call, Some(&context)).unwrap();
        assert!(!array.local);
        assert!(array.first_name.is_none());
    }
}
