//! Context-free formula rendering during one worksheet scan.

use super::{FormulaDecoder, MAX_FORMULA_TOKEN_BYTES, Operand, Rendered};

/// The growing buffers of a decoder, kept from one formula to the next.
#[derive(Debug, Default)]
pub(super) struct Buffers {
    text: String,
    operands: Vec<Operand>,
}

impl Buffers {
    /// Runs `render` on `decoder` with these buffers.
    pub(super) fn lend<'t, R>(
        &mut self,
        mut decoder: FormulaDecoder<'t>,
        render: impl FnOnce(&mut FormulaDecoder<'t>) -> R,
    ) -> R {
        decoder.text = std::mem::take(&mut self.text);
        decoder.operands = std::mem::take(&mut self.operands);
        let mut decoder = decoder.with_equals_sign();
        let result = render(&mut decoder);
        // Do not pin the largest formula's allocation for the whole sheet.
        if decoder.text.capacity() <= 4096 {
            decoder.text.clear();
            self.text = decoder.text;
        }
        if decoder.operands.capacity() <= 64 {
            decoder.operands.clear();
            self.operands = decoder.operands;
        }
        result
    }
}

/// Reuse the text buffer and operand stack across cells. Consecutive
/// copies of a short expression can share the immutable result too. This
/// is only valid without workbook context or a shared-formula origin.
#[derive(Default)]
pub(crate) struct StreamRenderer {
    buffers: Buffers,
    last: Vec<u8>,
    rendered: Option<Rendered>,
    native_only: bool,
}

impl StreamRenderer {
    /// A renderer that skips the display spelling, for callers that only
    /// need to know whether a formula can be rendered.
    pub(crate) fn native_only() -> Self {
        Self {
            native_only: true,
            ..Self::default()
        }
    }

    pub(crate) fn render(&mut self, tokens: &[u8]) -> Option<Rendered> {
        if tokens.is_empty() || tokens.len() > MAX_FORMULA_TOKEN_BYTES {
            return None;
        }
        if tokens == self.last {
            return self.rendered.clone();
        }
        let decoder = FormulaDecoder::new(tokens, None, None);
        let result = self.buffers.lend(decoder, |decoder| {
            if self.native_only {
                decoder.render_native()
            } else {
                decoder.render_cell()
            }
        });
        self.last.clear();
        if tokens.len() <= 64 && self.last.try_reserve(tokens.len()).is_ok() {
            self.last.extend_from_slice(tokens);
            self.rendered.clone_from(&result);
        }
        result
    }
}

#[test]
fn stream_reuses_only_matching_expressions_and_resets_after_invalid_input() {
    let mut renderer = StreamRenderer::default();
    let sum = [0x1e, 1, 0, 0x1e, 2, 0, 3, 0x15];
    let first = renderer.render(&sum).unwrap();
    let copy = renderer.render(&sum).unwrap();
    assert!(std::sync::Arc::ptr_eq(first.native(), copy.native()));
    for tokens in [
        &sum[..7],
        &sum[..6],
        &[0x1e, 9, 0],
        &sum,
        &[1, 0, 0, 0, 0],
        &sum,
    ] {
        assert_eq!(renderer.render(tokens), super::render_cell(tokens, None));
    }
    assert_eq!(first.display(), "(1+2)");
}

#[test]
fn the_native_only_renderer_accepts_the_same_formulas() {
    let mut both = StreamRenderer::default();
    let mut native = StreamRenderer::native_only();
    let mut large = vec![0x1f];
    large.extend_from_slice(&1e300_f64.to_le_bytes());
    for tokens in [
        // (1+2)*3, a sum without its operator, an unknown name, 1E+300
        &[0x1e, 1, 0, 0x1e, 2, 0, 3, 0x15, 0x1e, 3, 0, 5][..],
        &[0x1e, 1, 0, 0x1e, 2, 0],
        &[1, 0, 0, 0, 0],
        &large,
    ] {
        let expected = both.render(tokens);
        let actual = native.render(tokens);
        assert_eq!(
            actual.as_ref().map(Rendered::native),
            expected.as_ref().map(Rendered::native)
        );
    }
}
