//! LibreOffice toggle evaluation for explicit formatting assignments.
use super::FormatChecks as Flags;

pub(super) const TOGGLES: Flags = Flags::BOLD
    .union(Flags::ITALIC)
    .union(Flags::HIDDEN)
    .union(Flags::DOUBLE_STRIKE)
    .union(Flags::STRIKE)
    .union(Flags::CAPS)
    .union(Flags::SMALL_CAPS)
    .union(Flags::BOLD_CS)
    .union(Flags::ITALIC_CS);

/// Independent results for one physical span. Unknown attributes are
/// neither true nor false for the purpose of skipping a write.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct ToggleValues {
    pub(crate) native: Flags,
    pub(super) office: Flags,
    pub(super) unknown: Flags,
}

impl ToggleValues {
    pub(crate) fn literal(native: Flags) -> Self {
        Self {
            native,
            office: native,
            unknown: Flags::empty(),
        }
    }

    pub(crate) fn matches(self, flag: Flags, value: bool) -> bool {
        TOGGLES.contains(flag)
            && flag.bits().is_power_of_two()
            && !self.unknown.contains(flag)
            && self.native.contains(flag) == value
            && self.office.contains(flag) == value
    }

    pub(crate) fn checks(self) -> Flags {
        (self.native ^ self.office) | self.unknown
    }
}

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
    // The double-strike bit remains available to relative operands
    // after single strike has taken over the displayed strike setting.
    reference: Flags,
    inherited: Flags,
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
            reference: paragraph.reference,
            unknown: paragraph.unknown,
            ..Self::default()
        }
    }

    // A style publishes its reference only to its descendants. Earlier
    // literals in the same UPX are never the base of a relative operand.
    pub(crate) fn begin_style(&mut self) {
        self.inherited = self.reference;
    }

    pub(crate) fn select(&mut self, character: Self) {
        // The character hierarchy alone supplies the reference. Omitted
        // properties start off here even when enabled on the paragraph.
        self.first_style.get_or_insert(character.reference);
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
                self.inherited.contains(flag) ^ (operand == 0x81)
            },
            0x80 | 0x81 => operand == 0x81,
            _ => {
                self.unknown.insert(flag);
                return;
            },
        };
        if self.paragraph.is_none() {
            self.reference.set(flag, value);
        }
        self.relative.set(flag, operand > 1);
        self.assignments.defined.insert(flag);
        self.assignments.enabled.set(flag, value);
        // This assignment follows the most recent style selection.
        self.last_style.defined.remove(flag);

        // Single and double strike share a display slot. Each has its
        // own toggle reference, including when a later operand hides it.
        let other = match flag {
            Flags::STRIKE => Flags::DOUBLE_STRIKE,
            Flags::DOUBLE_STRIKE => Flags::STRIKE,
            _ => return,
        };
        self.assignments.defined.insert(other);
        self.assignments.enabled.remove(other);
        self.relative.remove(other);
        self.last_style.defined.remove(other);
    }

    pub(crate) fn unsupported(&mut self) {
        self.unknown = TOGGLES;
    }

    pub(crate) fn resolve(&self, native: Flags) -> ToggleValues {
        let paragraph = self.paragraph.unwrap_or_default();
        let reference = self.first_style.unwrap_or(self.reference);
        let direct = self.assignments.enabled ^ (reference & self.relative);
        let inherited = (paragraph - self.assignments.defined) | direct;
        let displayed = (inherited - self.last_style.defined)
            | (self.last_style.enabled & self.last_style.defined);
        ToggleValues {
            native,
            office: displayed,
            unknown: self.unknown,
        }
    }
}
