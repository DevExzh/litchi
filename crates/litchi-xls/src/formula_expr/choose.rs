//! `CHOOSE` with the jumps Excel writes. Without them Excel calculates every
//! choice and takes only the first element of an array constant.

use super::{Biff8Function, Class, EncodeError, Encoder, Slot};
use litchi_sheet::formula::Expr;

/// A jump over `length` bytes. A formula too long for it is refused later.
fn jump(length: usize) -> [u8; 2] {
    u16::try_from(length).unwrap_or(0).to_le_bytes()
}

impl Encoder<'_> {
    /// The index, `tAttrChoose` with the start of every choice and of the
    /// function, then each choice with a `tAttrGoto` to the end.
    pub(super) fn choose_call(
        &mut self,
        function: &Biff8Function,
        arguments: &[Expr],
        class: Class,
        slot: Slot,
    ) -> Result<(), EncodeError> {
        self.emit(&arguments[0], slot.argument(function, class, 0))?;
        let choices = &arguments[1..];
        self.out.rgce.extend_from_slice(&[0x19, 0x04]);
        self.out.rgce.extend_from_slice(&jump(choices.len()));
        let table = self.out.rgce.len();
        self.out.rgce.resize(table + 2 * (choices.len() + 1), 0);
        let mut starts = vec![self.out.rgce.len()];
        for (index, choice) in choices.iter().enumerate() {
            self.emit(choice, slot.argument(function, class, index + 1))?;
            self.out.rgce.extend_from_slice(&[0x19, 0x08, 0, 0]);
            starts.push(self.out.rgce.len());
        }
        self.function_token(function, arguments.len(), class);
        let end = self.out.rgce.len();
        for (index, start) in starts.iter().enumerate() {
            let entry = table + 2 * index;
            self.out.rgce[entry..entry + 2].copy_from_slice(&jump(start - table));
            if index > 0 {
                self.out.rgce[start - 2..*start].copy_from_slice(&jump(end - start - 1));
            }
        }
        Ok(())
    }
}
