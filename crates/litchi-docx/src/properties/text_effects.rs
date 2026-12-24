//! The Word 2010 text effects of a run: glow, shadow, reflection, outline
//! and fill, stored as `w14:` children of `w:rPr`.

use super::scan::Resolution;
use crate::error::{Error, Result};
use crate::run_effects::{Effect, EffectKind, Effects, WORD_2010_NAMESPACE, codec};

const COUNT: usize = 5;
/// The effects in the order Word writes them.
const KINDS: [EffectKind; COUNT] = [
    EffectKind::Glow,
    EffectKind::Shadow,
    EffectKind::Reflection,
    EffectKind::TextOutline,
    EffectKind::TextFill,
];
/// Their names in the schema orders of the property splicer.
const NAMES: [&str; COUNT] = [
    "w14:glow",
    "w14:shadow",
    "w14:reflection",
    "w14:textOutline",
    "w14:textFill",
];
const DECLARATION: &str = " xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";
const IGNORABLE: &str = " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\"";

/// The text effects one `w:rPr` states itself, at most one of each kind.
///
/// Reading keeps the stored elements as they are and interprets one only when
/// [`Self::get`] asks for it, so a damaged effect hides nothing else and an
/// edit of another property keeps every byte of an effect. Two values are
/// equal when their effects mean the same.
///
/// ```
/// use litchi_docx::Run;
/// use litchi_docx::run_effects::{Effect, EffectKind};
///
/// let run = Run::new(
///     br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:rPr><w14:glow w14:rad="63500"><w14:srgbClr w14:val="00B0F0"/></w14:glow></w:rPr><w:t>x</w:t></w:r>"#.to_vec(),
/// );
/// let effects = run.direct_properties()?.text_effects;
/// let Some(Effect::Glow(glow)) = effects.get(EffectKind::Glow) else { panic!() };
/// assert_eq!(glow.radius, Some(63_500));
/// assert!(!effects.states(EffectKind::Shadow));
/// # Ok::<(), litchi_docx::Error>(())
/// ```
#[derive(Clone, Default)]
pub struct TextEffects(Option<Box<[Option<Box<str>>; COUNT]>>);

fn slot(kind: EffectKind) -> Option<usize> {
    KINDS.iter().position(|k| *k == kind)
}

fn parse(raw: &str, kind: EffectKind) -> Option<Effect> {
    // The prefix is declared outside of the element. Attributes need one,
    // so an element without a prefix cannot be read.
    let name = raw
        .get(1..)?
        .split([' ', '\t', '\r', '\n', '/', '>'])
        .next()?;
    let (prefix, _) = name.split_once(':')?;
    codec::parse_element(kind, prefix.as_bytes(), raw.as_bytes()).ok()
}

impl TextEffects {
    /// Whether `w:rPr` states an effect of this kind, readable or not.
    #[must_use]
    pub fn states(&self, kind: EffectKind) -> bool {
        self.raw(kind).is_some()
    }

    /// The effect of this kind, or `None` when it is absent or not readable.
    #[must_use]
    pub fn get(&self, kind: EffectKind) -> Option<Effect> {
        parse(self.raw(kind)?, kind)
    }

    /// State an effect, replacing the one of its kind.
    ///
    /// # Errors
    ///
    /// Returns an error for a kind this type does not hold and for a value
    /// outside its schema domain.
    pub fn set(&mut self, effect: Effect) -> Result<()> {
        let index = slot(effect.kind()).ok_or_else(|| {
            Error::Invalid("this run effect is not one of the five text effects".into())
        })?;
        let mut effects = Effects::new();
        effects.push(effect)?;
        let mut xml = String::new();
        codec::write(&effects, &mut xml)?;
        self.0.get_or_insert_default()[index] = Some(xml.into());
        Ok(())
    }

    /// Stop stating the effect of this kind; a style may still supply one.
    pub fn remove(&mut self, kind: EffectKind) {
        if let (Some(all), Some(index)) = (self.0.as_mut(), slot(kind)) {
            all[index] = None;
            if all.iter().all(Option::is_none) {
                self.0 = None;
            }
        }
    }

    fn raw(&self, kind: EffectKind) -> Option<&str> {
        self.0.as_ref()?[slot(kind)?].as_deref()
    }

    /// Keep the first element of each kind, as for other properties.
    pub(super) fn read(&mut self, local: &[u8], raw: &[u8]) {
        if let (Some(index), Ok(raw)) = (index_of(local), std::str::from_utf8(raw)) {
            self.0.get_or_insert_default()[index].get_or_insert_with(|| raw.into());
        }
    }

    pub(super) fn bytes(&self) -> usize {
        let all = self.0.iter().flat_map(|all| all.iter().flatten());
        all.map(|raw| raw.len()).sum()
    }

    /// The elements that turn `self` into `target`, by splicer name. `bound`
    /// says that the place of insertion binds the `w14` prefix. Otherwise a
    /// new element declares the prefix and that it may be ignored.
    pub(super) fn changes<'t>(
        &'t self,
        target: &'t Self,
        bound: bool,
    ) -> impl Iterator<Item = (&'static str, Option<Vec<u8>>)> + 't {
        KINDS
            .into_iter()
            .zip(NAMES)
            .filter_map(move |(kind, name)| {
                let (old, new) = (self.raw(kind), target.raw(kind));
                if same(old, new, kind) {
                    return None;
                }
                let xml = new.map(|raw| match raw.split_once(DECLARATION) {
                    Some((head, tail)) if bound => format!("{head}{tail}"),
                    Some((head, tail)) if !raw.contains("Ignorable=") => {
                        format!("{head}{DECLARATION}{IGNORABLE}{tail}")
                    },
                    _ => raw.to_owned(),
                });
                Some((name, xml.map(String::into_bytes)))
            })
    }
}

fn same(left: Option<&str>, right: Option<&str>, kind: EffectKind) -> bool {
    match (left, right) {
        (None, None) => true,
        (Some(left), Some(right)) => {
            left == right || parse(left, kind).is_some_and(|l| parse(right, kind) == Some(l))
        },
        _ => false,
    }
}

impl PartialEq for TextEffects {
    fn eq(&self, other: &Self) -> bool {
        (self.0.is_none() && other.0.is_none())
            || KINDS
                .into_iter()
                .all(|kind| same(self.raw(kind), other.raw(kind), kind))
    }
}

impl Eq for TextEffects {}

fn index_of(local: &[u8]) -> Option<usize> {
    NAMES.iter().position(|name| &name.as_bytes()[4..] == local)
}

/// Whether a resolved element is one of the text effects.
pub(super) fn is_effect(local: &[u8], prefix: Option<&[u8]>, resolution: Resolution<'_>) -> bool {
    index_of(local).is_some()
        && match resolution {
            Resolution::Bound(name) => name == WORD_2010_NAMESPACE.as_bytes(),
            Resolution::Undeclared => prefix == Some(b"w14"),
            Resolution::Unbound => false,
        }
}

/// Whether `xml` inside `inherited` declarations sees the usual prefix bound.
pub(super) fn is_bound(xml: &[u8], inherited: &[(Option<Vec<u8>>, Vec<u8>)]) -> bool {
    inherited
        .iter()
        .rev()
        .find(|(prefix, _)| prefix.as_deref() == Some(b"w14"))
        .is_some_and(|(_, namespace)| namespace == WORD_2010_NAMESPACE.as_bytes())
        && !xml.windows(9).any(|bytes| bytes == b"xmlns:w14")
}

#[cfg(test)]
mod tests;
