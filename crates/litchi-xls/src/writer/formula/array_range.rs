//! A group on a range endpoint cannot be represented by a single PtgArea.

use super::{Area, ArrayOperandClass, Error, Ptg};

pub(super) fn classify(
    tokens: &[Ptg],
    stack: &mut Vec<Option<usize>>,
    classes: &mut [Option<ArrayOperandClass>],
    index: usize,
) -> Result<(), Error> {
    let invalid = || {
        Error::InvalidFormula("array formula contains a non-rectangular range expression".into())
    };
    let last = stack.pop().flatten().ok_or_else(invalid)?;
    let first = stack.pop().flatten().ok_or_else(invalid)?;
    let (Ptg::Ref(a), Ptg::Ref(b)) = (&tokens[first], &tokens[last]) else {
        return Err(invalid());
    };
    Area::new(*a, *b)?;
    classes[first] = Some(ArrayOperandClass::Reference);
    classes[last] = Some(ArrayOperandClass::Reference);
    stack.push(Some(index));
    Ok(())
}

pub(super) fn emit(
    bytes: &mut Vec<u8>,
    preceding: &[Ptg],
    class: Option<ArrayOperandClass>,
) -> Result<(), Error> {
    bytes.push(0x11);
    if class == Some(ArrayOperandClass::Array) {
        // PtgMemFunc supplies the array class for the two reference-class
        // endpoints, their intervening groups and PtgRange.
        let first = preceding
            .iter()
            .rev()
            .enumerate()
            .filter(|(_, t)| matches!(t, Ptg::Ref(_)))
            .nth(1)
            .ok_or_else(|| Error::InvalidFormula("missing array range endpoint".into()))?
            .0;
        // Two five-byte references and a one-byte range operator.
        let length = 11 + (first - 1);
        let [lo, hi] = u16::try_from(length)
            .map_err(|_| Error::InvalidFormula("array range exceeds u16".into()))?
            .to_le_bytes();
        let start = bytes.len() - length;
        bytes.splice(start..start, [0x69, lo, hi]);
    }
    Ok(())
}
