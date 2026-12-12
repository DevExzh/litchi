//! Independent Boolean resolution for the DOC edit shortcut. The public
//! reader continues to expose the MS-DOC style cascade.
use super::FormatChecks as Flags;

const TOGGLES: Flags = Flags::BOLD
    .union(Flags::ITALIC)
    .union(Flags::HIDDEN)
    .union(Flags::DOUBLE_STRIKE);

/// An omitted style property inherits for display. An explicit off does not.
#[derive(Clone, Copy, Default)]
struct Values {
    defined: Flags,
    enabled: Flags,
}

/// LibreOffice uses the first selected character style as the reference
/// for relative operands, but displays the last selected style. Keep the
/// direct operands independently, including across sprmCPlain. This also
/// handles a selection that comes after a relative operand.
#[derive(Clone, Copy, Default)]
pub(crate) struct OfficeToggles {
    /// None while resolving the parent-first list of a style hierarchy.
    paragraph: Option<Flags>,
    first_style: Option<Flags>,
    last_style: Values,
    /// For a relative operand, the enabled bit means invert the reference.
    assignments: Values,
    relative: Flags,
    unknown: Flags,
}

impl OfficeToggles {
    pub(crate) fn run(paragraph: Self) -> Self {
        Self {
            paragraph: Some(paragraph.assignments.enabled),
            unknown: paragraph.unknown,
            ..Self::default()
        }
    }

    pub(crate) fn select(&mut self, character: Self) {
        // The character hierarchy alone supplies the reference. Omitted
        // properties start off here even when enabled on the paragraph.
        self.first_style
            .get_or_insert(character.assignments.enabled);
        self.last_style = character.assignments;
        self.unknown |= character.unknown;
    }

    pub(crate) fn apply(&mut self, flag: Flags, operand: u8) {
        let value = match operand {
            0 | 1 => {
                self.unknown.remove(flag);
                operand != 0
            },
            0x80 | 0x81 if self.paragraph.is_none() => {
                self.assignments.enabled.contains(flag) ^ (operand == 0x81)
            },
            0x80 | 0x81 => operand == 0x81,
            _ => {
                self.unknown.insert(flag);
                return;
            },
        };
        self.relative.set(flag, operand > 1);
        self.assignments.defined.insert(flag);
        self.assignments.enabled.set(flag, value);
        // This assignment follows the most recent style selection.
        self.last_style.defined.remove(flag);
    }

    pub(crate) fn unsupported(&mut self) {
        self.unknown = TOGGLES;
    }

    pub(crate) fn disputed(&self, native: Flags) -> Flags {
        let paragraph = self.paragraph.unwrap_or_default();
        let reference = self.first_style.unwrap_or(paragraph);
        let direct = self.assignments.enabled ^ (reference & self.relative);
        let inherited = (paragraph - self.assignments.defined) | direct;
        let displayed = (inherited - self.last_style.defined)
            | (self.last_style.enabled & self.last_style.defined);
        (native ^ displayed) | self.unknown
    }
}
