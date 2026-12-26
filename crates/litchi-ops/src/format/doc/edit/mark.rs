//! Direct formatting of a body paragraph's terminating character.
use super::super::spec::PARAGRAPH_PROPS;
use super::{Assignment, Doc, Format, Position, Props, Result, run, story_text};
use crate::{Code, Key};

pub(super) fn named(key: &str) -> bool {
    key.get(..8)
        .is_some_and(|s| s.eq_ignore_ascii_case("markRPr."))
}

pub(super) fn paragraph_key(key: &str) -> bool {
    named(key)
        || key.eq_ignore_ascii_case("lineSpacing")
        || key.eq_ignore_ascii_case("lineRule")
        || PARAGRAPH_PROPS[67..75]
            .iter()
            .any(|p| key.eq_ignore_ascii_case(p.name))
}

pub(super) fn refuse_story(doc: &Doc, props: &Props<'_>) -> Result<()> {
    if let Some((key, _)) = props.iter().find(|(k, _)| named(k.as_str())) {
        Mark::parse(doc, props, false)?;
        return Err(run::unsupported(
            key.as_str(),
            "mark formatting requires a DOC body paragraph",
        ));
    }
    Ok(())
}

#[derive(Default)]
pub(super) struct Mark<'a>(Vec<(&'a str, Format)>);

impl<'a> Mark<'a> {
    pub(super) fn parse(
        doc: &Doc,
        props: &'a Props<'_>,
        replay: bool,
    ) -> Result<(Assignment, Self)> {
        if !props.iter().any(|(k, _)| named(k.as_str())) {
            return Ok((Assignment::parse(props, replay)?, Self::default()));
        }
        let mut rest = Props::new();
        let mut out = Vec::new();
        for (k, v) in props.iter() {
            let name = k.as_str();
            if !named(name) {
                rest.push(k.clone(), v.reborrow());
                continue;
            }
            let key = &name[8..];
            if !PARAGRAPH_PROPS
                .iter()
                .any(|p| name.eq_ignore_ascii_case(p.name))
            {
                return Err(run::unsupported(
                    name,
                    "unsupported DOC paragraph mark property",
                ));
            }
            let one = Props::new().with(Key::wire(key), v.reborrow());
            let mut formats = story_text::run_formats(doc, &one).map_err(|e| {
                if e.code() == Code::InvalidValue {
                    e.with_property_wire(name)
                } else {
                    story_text::named(e, name).with_property_wire(name)
                }
            })?;
            let format = formats
                .pop()
                .ok_or_else(|| run::unsupported(name, "unsupported DOC paragraph mark property"))?;
            if out.iter().any(|(_, prev): &(&str, Format)| {
                prev.same_property(&format)
                    || matches!(
                        (prev, &format),
                        (
                            Format::Ascii(_) | Format::HighAnsi(_),
                            Format::ScriptFont(litchi_doc::body_text::ScriptFont::Latin, _)
                        ) | (
                            Format::ScriptFont(litchi_doc::body_text::ScriptFont::Latin, _),
                            Format::Ascii(_) | Format::HighAnsi(_)
                        )
                    )
            }) {
                return Err(run::unsupported(
                    name,
                    "repeated DOC paragraph mark property",
                ));
            }
            // A sprmCIstd resets earlier direct overrides.
            if matches!(format, Format::Style(_)) {
                out.insert(0, (name, format));
            } else {
                out.push((name, format));
            }
        }
        Ok((Assignment::parse(&rest, replay)?, Self(out)))
    }

    pub(super) fn len(&self) -> usize {
        self.0.len()
    }
    pub(super) fn check_targets(&self, targets: &[super::Target]) -> Result<()> {
        if let Some(key) = self.first()
            && targets
                .iter()
                .any(|t| !matches!(t, super::Target::Paragraph { .. }))
        {
            return Err(run::unsupported(
                key,
                "paragraph mark formatting requires a body paragraph",
            ));
        }
        Ok(())
    }

    fn first(&self) -> Option<&str> {
        self.0.first().map(|m| m.0)
    }

    // Replacing text in an empty paragraph takes its formatting from the
    // mark. Apply the mark last, never as a default for that replacement.
    pub(super) fn stage_targets(
        &self,
        doc: &Doc,
        edit: &mut litchi_doc::Edit<'static>,
        targets: &[super::Target],
        views: &[Position],
        text_changed: bool,
    ) -> Result<()> {
        let blocks = doc.parsed().body_blocks()?;
        for (target, &view) in targets.iter().zip(views) {
            if let super::Target::Paragraph { position, .. } = target {
                let mark = if text_changed {
                    None
                } else {
                    blocks
                        .get_kind(litchi_doc::StoryBlockKind::Paragraph, view)
                        .and_then(|b| b.cp_range().end().checked_sub(1))
                };
                self.stage(edit, *position, mark)?;
            }
        }
        Ok(())
    }

    pub(super) fn stage(
        &self,
        edit: &mut litchi_doc::Edit<'static>,
        position: Position,
        existing: Option<u32>,
    ) -> Result<()> {
        let Some(first) = self.first() else {
            return Ok(());
        };
        let cp = match existing {
            Some(cp) => cp,
            None => edit
                .body_paragraph_range(position)
                .map_err(|e| story_text::named(e.into(), first))?
                .end(),
        };
        let range = litchi_doc::CpRange::new(cp, cp + 1)
            .ok_or_else(|| run::unsupported(first, "DOC paragraph has no mark"))?;
        for (name, f) in &self.0 {
            story_text::fonts(edit, std::slice::from_ref(f))
                .map_err(|e| story_text::named(e, name))?;
            edit.format_story_text(range, f.value(false))
                .map_err(|e| story_text::named(e.into(), name))?;
        }
        Ok(())
    }
}
