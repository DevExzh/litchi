//! The Word 2010 text effects of a run: glow, shadow, reflection, outline
//! and fill, stored as `w14:` children of `w:rPr`.

mod element;

use std::sync::Arc;

use super::scan::Resolution;
use crate::error::{Error, Result};
use crate::run_effects::{Effect, EffectKind, Effects, WORD_2010_NAMESPACE, codec};

pub use element::EffectElement;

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
/// equal when they store the same elements.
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
pub struct TextEffects(Option<Arc<[Option<Box<str>>; COUNT]>>);

fn slot(kind: EffectKind) -> Option<usize> {
    KINDS.iter().position(|k| *k == kind)
}

fn not_an_effect() -> Error {
    Error::Invalid("this run effect is not one of the five text effects".into())
}

/// The prefix of the element, which is declared outside of it.
fn prefix(raw: &str) -> Option<&str> {
    let name = raw
        .get(1..)?
        .split([' ', '\t', '\r', '\n', '/', '>'])
        .next()?;
    Some(name.split_once(':')?.0)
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
        let raw = self.raw(kind)?;
        codec::parse_element(kind, prefix(raw)?.as_bytes(), raw.as_bytes()).ok()
    }

    /// The effect of this kind as its element, for a caller that edits only
    /// a part of it. `None` when it is absent or not a Word 2010 element.
    #[must_use]
    pub fn element(&self, kind: EffectKind) -> Option<EffectElement> {
        let raw = self.raw(kind)?;
        // Attributes need a prefix, so an element without one says nothing.
        prefix(raw)?;
        EffectElement::parse(raw)
    }

    /// State an effect as its element, replacing the one of its kind. The
    /// values of the element are stored as they are.
    ///
    /// # Errors
    ///
    /// Returns an error when the element is not one of the five text effects
    /// or holds a name that XML does not allow.
    pub fn set_element(&mut self, element: &EffectElement) -> Result<()> {
        let index = index_of(element.name.as_bytes()).filter(|_| element.is_valid());
        let index = index.ok_or_else(not_an_effect)?;
        let mut xml = String::new();
        element.write(DECLARATION, &mut xml);
        self.own()[index] = Some(xml.into());
        Ok(())
    }

    /// State an effect, replacing the one of its kind. An effect that means
    /// the same keeps its element.
    ///
    /// # Errors
    ///
    /// Returns an error for a kind this type does not hold and for a value
    /// outside its schema domain.
    pub fn set(&mut self, effect: Effect) -> Result<()> {
        let index = slot(effect.kind()).ok_or_else(not_an_effect)?;
        if self.get(effect.kind()).as_ref() == Some(&effect) {
            return Ok(());
        }
        let mut effects = Effects::new();
        effects.push(effect)?;
        let mut xml = String::new();
        codec::write(&effects, &mut xml)?;
        self.own()[index] = Some(xml.into());
        Ok(())
    }

    /// Stop stating the effect of this kind; a style may still supply one.
    pub fn remove(&mut self, kind: EffectKind) {
        if let (Some(all), Some(index)) = (self.0.as_mut(), slot(kind)) {
            let all = Arc::make_mut(all);
            all[index] = None;
            if all.iter().all(Option::is_none) {
                self.0 = None;
            }
        }
    }

    fn own(&mut self) -> &mut [Option<Box<str>>; COUNT] {
        Arc::make_mut(self.0.get_or_insert_default())
    }

    fn raw(&self, kind: EffectKind) -> Option<&str> {
        self.0.as_ref()?[slot(kind)?].as_deref()
    }

    /// Keep the first element of each kind, as for other properties.
    pub(super) fn read(&mut self, local: &[u8], raw: &[u8]) {
        if let (Some(index), Ok(raw)) = (index_of(local), std::str::from_utf8(raw)) {
            self.own()[index].get_or_insert_with(|| raw.into());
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
                if same(old, new) {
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

/// Whether two elements say the same. Prefixes and declarations may differ.
fn same(left: Option<&str>, right: Option<&str>) -> bool {
    left == right
        || left.zip(right).is_some_and(|(left, right)| {
            let left = EffectElement::parse(left);
            left.is_some() && left == EffectElement::parse(right)
        })
}

impl PartialEq for TextEffects {
    fn eq(&self, other: &Self) -> bool {
        (self.0.is_none() && other.0.is_none())
            || (KINDS.into_iter()).all(|kind| same(self.raw(kind), other.raw(kind)))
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

/// Whether an effect inside `xml` needs no declarations of its own: the
/// `inherited` ones bind the usual prefix, and the root of `part` says that a
/// reader may ignore it.
pub(super) fn is_bound(xml: &[u8], inherited: &[(Option<Vec<u8>>, Vec<u8>)], part: &[u8]) -> bool {
    inherited
        .iter()
        .rev()
        .find(|(prefix, _)| prefix.as_deref() == Some(b"w14"))
        .is_some_and(|(_, namespace)| namespace == WORD_2010_NAMESPACE.as_bytes())
        && !xml.windows(9).any(|bytes| bytes == b"xmlns:w14")
        && ignorable_at_root(part)
}

/// Whether the root of a part binds `w14` and lists it in `mc:Ignorable`.
fn ignorable_at_root(part: &[u8]) -> bool {
    use litchi_opc::xml_attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    let mut reader = quick_xml::NsReader::from_reader(part);
    let root = loop {
        match reader.read_event() {
            Ok(Event::Start(root) | Event::Empty(root)) => break root,
            Ok(Event::Eof) | Err(_) => return false,
            Ok(_) => {},
        }
    };
    let resolver = reader.resolver();
    let bound = resolver.bindings().any(|(prefix, namespace)| match prefix {
        quick_xml::name::PrefixDeclaration::Named(prefix) => {
            prefix == b"w14" && namespace.into_inner() == WORD_2010_NAMESPACE.as_bytes()
        },
        quick_xml::name::PrefixDeclaration::Default => false,
    });
    bound
        && root.checked_attributes().flatten().any(|attribute| {
            let (namespace, local) = resolver.resolve_attribute(attribute.key);
            local.as_ref() == b"Ignorable"
                && matches!(namespace, quick_xml::name::ResolveResult::Bound(name)
                    if name.into_inner() == litchi_ooxml_common::mce::NAMESPACE.as_bytes())
                && (attribute.value.split(u8::is_ascii_whitespace)).any(|prefix| prefix == b"w14")
        })
}

#[cfg(test)]
mod tests;
