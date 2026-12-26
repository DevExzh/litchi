//! Which text effects reach a run through styles.
//!
//! Removing `w14:glow` from a run does not switch off the glow of its style.
//! `none` therefore needs the styles that state the effect: Word overrides
//! them with an effect that draws nothing.

use litchi_docx::run_effects::EffectKind;
use litchi_docx::styles::Type;
use litchi_docx::styles::catalog::{Catalog, Entry};

use super::super::element::path_with;
use super::super::parts::PartValue;
use super::super::setters::character::Character;
use super::super::setters::text_effects;
use super::super::spec::{PARAGRAPH_REGISTRY, RUN_REGISTRY};
use super::{Assignment, Docx, Kind, Nav, Node, Result, Setter};
use crate::path::Path;
use crate::props::{PropValue, Props};
use crate::registry::Access;

/// The styles of a document that switch one effect on.
pub(in super::super) struct Styles<'c> {
    catalog: &'c Catalog,
    /// What each style states itself: on, off or nothing.
    own: Vec<Option<bool>>,
    defaults: bool,
}

impl<'c> Styles<'c> {
    /// `None` when the styles part does not mention the effect.
    pub(in super::super) fn load(docx: &'c Docx, kind: EffectKind) -> Result<Option<Self>> {
        let Some(catalog) = super::super::parts::styles(docx)? else {
            return Ok(None);
        };
        if memchr::memmem::find(catalog.xml(), kind.as_str().as_bytes()).is_none() {
            return Ok(None);
        }
        let on = |run: &litchi_docx::properties::Run| text_effects::state(&run.text_effects, kind);
        let own: Vec<_> = catalog
            .entries()
            .iter()
            .map(|entry| Ok(on(&catalog.run_properties(entry)?)))
            .collect::<Result<_>>()?;
        let defaults = on(&catalog.document_defaults()?.run) == Some(true);
        let found = defaults || own.contains(&Some(true));
        Ok(found.then_some(Self {
            catalog,
            own,
            defaults,
        }))
    }

    /// Whether the style, or the nearest one it is based on that states the
    /// effect, switches it on.
    pub(in super::super) fn of(&self, id: &str) -> Option<bool> {
        let mut next = Some(id);
        // A chain longer than the part has styles is a cycle.
        for _ in &self.own {
            let entries = self.catalog.entries();
            let index = entries.iter().position(|entry| Some(entry.id()) == next)?;
            if let Some(on) = self.own[index] {
                return Some(on);
            }
            next = entries[index].based_on();
        }
        None
    }

    /// Whether a style based on `parent` inherits the effect.
    pub(in super::super) fn below(&self, parent: Option<&str>) -> bool {
        parent.and_then(|id| self.of(id)).unwrap_or(self.defaults)
    }

    fn entries(&self, kind: Type) -> impl Iterator<Item = &'c Entry> + '_ {
        let entries = self.catalog.entries().iter();
        entries.filter(move |entry| entry.kind() == Some(kind))
    }

    fn any(&self, kind: Type) -> bool {
        self.entries(kind)
            .any(|entry| self.of(entry.id()) == Some(true))
    }

    /// Whether a paragraph of this style shows the effect.
    fn paragraph(&self, style: Option<&str>) -> bool {
        let default = || {
            self.entries(Type::Paragraph)
                .find(|entry| entry.is_default())
        };
        let style = style.or_else(|| default().map(Entry::id));
        self.below(style)
    }

    /// Whether `node` shows the effect without the run stating it. `style` is
    /// the paragraph style that replaces the stored one, if any.
    fn reaches(&self, docx: &Docx, node: &Node<'_>, style: Option<Option<&str>>) -> Result<bool> {
        let steps = node.address.steps();
        if steps.iter().any(|step| step.kind == Kind::Table) && self.any(Type::Table) {
            return Ok(true);
        }
        if !self.defaults && !self.any(Type::Paragraph) {
            return Ok(false);
        }
        let of = |paragraph: &litchi_docx::Paragraph| -> Result<bool> {
            Ok(match style {
                Some(style) => self.paragraph(style),
                None => self.paragraph(paragraph.direct_properties()?.style.as_deref()),
            })
        };
        if let Some(paragraph) = node.as_paragraph()? {
            return of(paragraph);
        }
        if let Some(cell) = node.as_cell()? {
            for paragraph in cell.paragraphs()? {
                if of(&paragraph)? {
                    return Ok(true);
                }
            }
            return Ok(false);
        }
        let Some(depth) = steps.iter().rposition(|step| step.kind == Kind::Paragraph) else {
            // A wider range, such as the body of a find.
            return Ok(true);
        };
        let path = Path::from_steps(path_with(node, None).steps()[..=depth].to_vec());
        let parent = crate::path::resolve::get(&Nav::new(docx), &(&path).into())?;
        match parent.as_paragraph()? {
            Some(paragraph) => of(paragraph),
            None => Ok(true),
        }
    }
}

/// The effect that a property switches off.
fn switched_off(setter: Setter, value: &PropValue<'_>) -> Option<EffectKind> {
    match setter {
        Setter::Character(Character::Effect(kind)) if text_effects::switches_off(value) => {
            Some(kind)
        },
        _ => None,
    }
}

const fn setter(access: Access<Setter>) -> Option<Setter> {
    match access {
        Access::Set(setter) | Access::Add(setter) | Access::SetAndAdd(setter) => Some(setter),
        _ => None,
    }
}

/// Move the effects that are switched off behind the properties their form
/// depends on. Everything else keeps its order.
pub(in super::super) fn order<T>(items: &mut [T], property: impl Fn(&T) -> (Option<Setter>, bool)) {
    let depended = |item: &T| matches!(property(item).0, Some(Setter::RunStyle | Setter::RunColor));
    let off = |item: &T| {
        let (setter, off) = property(item);
        off && matches!(setter, Some(Setter::Character(Character::Effect(_))))
    };
    if let Some(last) = items.iter().rposition(depended)
        && let Some(first) = items[..last].iter().position(off)
    {
        litchi_core::sort::by_key(&mut items[first..=last], off);
    }
}

/// Whether the properties of a new paragraph or run clear its text fill, so
/// that the styles decide what the new text states.
pub(in super::super) fn clears_fill(props: &Props<'_>) -> bool {
    props.iter().any(|(key, value)| {
        key.as_str().eq_ignore_ascii_case("textFill") && text_effects::switches_off(value)
    })
}

impl Assignment<'_> {
    /// Whether the property needs the styles of the document it is set in.
    pub(super) fn needs_styles(&self) -> bool {
        matches!(self.setter(), Setter::ParagraphStyle | Setter::RunStyle)
            || switched_off(self.setter(), &self.value).is_some()
    }
}

/// The paragraph style that `assignments` set, by its identifier.
pub(super) fn new_style<'a>(assignments: &'a [Assignment<'_>]) -> Option<Option<&'a str>> {
    let mut assignments = assignments.iter().rev();
    let set = assignments.find(|a| a.setter() == Setter::ParagraphStyle)?;
    Some(set.value.as_text())
}

impl Docx {
    /// Tell each `none` of a text effect where the effect is inherited from.
    /// `staged` is the paragraph style that an unpublished edit has set.
    pub(super) fn resolve_effects(
        &self,
        nodes: &[Node<'_>],
        assignments: &mut [Assignment<'_>],
        staged: Option<Option<&str>>,
    ) -> Result<()> {
        if !assignments
            .iter()
            .any(|a| switched_off(a.setter(), &a.value).is_some())
        {
            return Ok(());
        }
        order(assignments, |a| {
            (Some(a.setter()), text_effects::switches_off(&a.value))
        });
        // The command's own style counts, not the one it replaces.
        let style = match new_style(assignments) {
            Some(Some(key)) => Some(Some(super::super::parts::write::resolve_style_id(
                self, key,
            )?)),
            Some(None) => Some(None),
            None => staged.map(|style| style.map(str::to_owned)),
        };
        let style = style.as_ref().map(Option::as_deref);
        for assignment in assignments {
            let Some(kind) = switched_off(assignment.setter(), &assignment.value) else {
                continue;
            };
            let Some(styles) = Styles::load(self, kind)? else {
                continue;
            };
            let mut everywhere = false;
            for node in nodes {
                if styles.reaches(self, node, style)? {
                    everywhere = true;
                    break;
                }
            }
            let characters: Vec<_> = styles
                .entries(Type::Character)
                .map(Entry::id)
                .filter(|id| styles.of(id) == Some(true))
                .collect();
            text_effects::for_inherited(&mut assignment.value, everywhere, &characters);
        }
        Ok(())
    }

    /// Whether `props` clear the fill of new text that shows one of a style:
    /// its own, or the one of the paragraph or container `parent`.
    pub(in super::super) fn covers_fill(
        &self,
        props: &Props<'_>,
        parent: &Node<'_>,
    ) -> Result<bool> {
        if !clears_fill(props) {
            return Ok(false);
        }
        let Some(styles) = Styles::load(self, EffectKind::TextFill)? else {
            return Ok(false);
        };
        let run = parent.element_kind() == Kind::Paragraph;
        let (mut character, mut paragraph) = (None, None);
        for (key, value) in props.iter() {
            let access = if run {
                RUN_REGISTRY.lookup(key.as_str()).map(|(_, e)| e.access)
            } else {
                PARAGRAPH_REGISTRY
                    .lookup(key.as_str())
                    .map(|(_, e)| e.access)
            };
            let style = match access.and_then(setter) {
                Some(Setter::RunStyle) => &mut character,
                Some(Setter::ParagraphStyle) => &mut paragraph,
                _ => continue,
            };
            *style = value
                .as_text()
                .map(|key| super::super::parts::write::resolve_style_id(self, key))
                .transpose()?;
        }
        if let Some(on) = character.as_deref().and_then(|id| styles.of(id)) {
            return Ok(on);
        }
        if run {
            return styles.reaches(self, parent, None);
        }
        let in_table = (parent.address.steps().iter()).any(|step| step.kind == Kind::Table);
        Ok(in_table && styles.any(Type::Table) || styles.paragraph(paragraph.as_deref()))
    }
}

impl Node<'_> {
    /// Whether a new run or style with the reported text effect stores the
    /// same effect. Other properties always do. `read` keeps the formatting
    /// of the element for its next property.
    pub(crate) fn replays_effect(
        &self,
        key: &str,
        read: &mut Option<litchi_docx::properties::TextEffects>,
    ) -> Result<bool> {
        let Some((_, kind)) = text_effects::KEYS.iter().find(|(name, _)| *name == key) else {
            return Ok(true);
        };
        if read.is_none() {
            *read = self.run_formatting()?.map(|run| run.text_effects);
        }
        Ok((read.as_ref()).is_none_or(|effects| text_effects::replays(effects, *kind)))
    }

    fn run_formatting(&self) -> Result<Option<litchi_docx::properties::Run>> {
        if let Some(run) = self.as_run()? {
            return Ok(Some(run.direct_properties()?));
        }
        let super::super::node::Value::Part(PartValue::Style(index)) = &self.value else {
            return Ok(None);
        };
        let Some(catalog) = super::super::parts::styles(self.docx)? else {
            return Ok(None);
        };
        let entry = catalog.entries().get(*index as usize);
        Ok(entry
            .map(|entry| catalog.run_properties(entry))
            .transpose()?)
    }
}
