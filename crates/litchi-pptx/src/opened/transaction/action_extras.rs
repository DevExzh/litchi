//! On/off settings and embedded sounds of shape click and hover actions.
//!
//! [`Edit::set_shape_action_flag`] writes `highlightClick`, `history` or
//! `endSnd` on a shape's existing click or hover action, and
//! [`Edit::set_shape_action_sound`] its embedded WAV sound (`a:snd`, the
//! first child of `CT_Hyperlink`, ECMA-376 Part 1, 20.1.2.2.23). A click
//! is written where the shape's click action is: on its `p:cNvPr` and on
//! each text run whose click is the same action, as
//! [`Edit::set_shape_hyperlink`] writes it. Every other byte is kept.

use std::ops::Range;

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, PackURI};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::NamespaceResolver;

use super::{Edit, invalid};
use crate::Result;
use crate::actions::{Flag, SoundFile, Trigger};
use crate::hyperlinks::link::{REL, STRICT_REL, ShapeLinks};
use crate::opened::expanded;

const OPERATION: &str = "set_action";
const STRICT_AUDIO_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/audio";

fn refused(message: &'static str) -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        OPERATION,
        message,
    )
}

fn malformed() -> crate::Error {
    invalid("an existing action is malformed")
}

fn escape_attribute(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    for ch in value.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\t' => out.push_str("&#9;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            _ => out.push(ch),
        }
    }
    out
}

fn valid_text(value: &str) -> bool {
    value.len() <= 4_096
        && value.chars().all(|ch| {
            matches!(ch, '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
        })
}

/// Whether `data` is a RIFF WAVE file, the only audio `a:snd` embeds.
fn is_wave(data: &[u8]) -> bool {
    data.len() >= 12 && &data[..4] == b"RIFF" && &data[8..12] == b"WAVE"
}

/// The actions of one shape an edit writes, read from the slide.
struct Sites<'k> {
    part_name: PackURI,
    xml: Vec<u8>,
    /// The action elements, as spans of `xml`, with the scope in effect
    /// where each one starts.
    actions: Vec<(Range<usize>, NamespaceResolver)>,
    strict: bool,
    shape_id: Option<u32>,
    key: crate::shape::Key<'k>,
}

/// One action element: its start tag, its prefix and its direct sound.
struct Action<'a> {
    start: BytesStart<'a>,
    open_end: usize,
    empty: bool,
    prefix: Vec<u8>,
    local: Vec<u8>,
    /// The span of its direct `a:snd` child, relative to the action.
    sound: Option<Range<usize>>,
    decoder: quick_xml::encoding::Decoder,
}

impl<'a> Action<'a> {
    fn read(bytes: &'a [u8]) -> Result<Self> {
        let mut reader = quick_xml::Reader::from_reader(bytes);
        reader.config_mut().check_end_names = true;
        let (start, empty) = match reader.read_event().map_err(|_| malformed())? {
            Event::Start(start) => (start, false),
            Event::Empty(start) => (start, true),
            _ => return Err(malformed()),
        };
        let open_end = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
        let prefix = start
            .name()
            .prefix()
            .map(|prefix| prefix.into_inner().to_vec())
            .unwrap_or_default();
        let local = start.local_name().as_ref().to_vec();
        let mut sound: Option<Range<usize>> = None;
        if !empty {
            let mut depth = 0usize;
            // Whether the open direct child is the sound.
            let mut in_sound = false;
            loop {
                let before = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
                let event = reader.read_event().map_err(|_| malformed())?;
                let after = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
                match event {
                    Event::Start(ref child) | Event::Empty(ref child) => {
                        if depth == 0 && child.local_name().as_ref() == b"snd" {
                            // A sound in the action's own namespace, as
                            // the action spells it, is the one written.
                            let spelled = child
                                .name()
                                .prefix()
                                .map(|prefix| prefix.into_inner().to_vec())
                                .unwrap_or_default();
                            let same = spelled == prefix && !declares(child, &prefix)?;
                            if !same || sound.is_some() {
                                return Err(refused(
                                    "an action holds a sound element this edit does not write",
                                ));
                            }
                            sound = Some(before..after);
                            in_sound = matches!(event, Event::Start(_));
                        }
                        if matches!(event, Event::Start(_)) {
                            depth += 1;
                        }
                    },
                    Event::End(_) => {
                        if depth == 0 {
                            break;
                        }
                        depth -= 1;
                        if depth == 0
                            && in_sound
                            && let Some(span) = &mut sound
                        {
                            span.end = after;
                            in_sound = false;
                        }
                    },
                    Event::Eof => return Err(malformed()),
                    _ => {},
                }
            }
        }
        Ok(Self {
            start,
            open_end,
            empty,
            prefix,
            local,
            sound,
            decoder: reader.decoder(),
        })
    }

    /// The qualified name.
    fn name(&self) -> String {
        let local = String::from_utf8_lossy(&self.local);
        if self.prefix.is_empty() {
            local.into_owned()
        } else {
            format!("{}:{local}", String::from_utf8_lossy(&self.prefix))
        }
    }

    /// The raw value of the unprefixed attribute `local`.
    fn attribute(&self, local: &str) -> Result<Option<String>> {
        for attribute in self.start.checked_attributes() {
            let attribute = attribute.map_err(|_| malformed())?;
            if attribute.key.as_ref() == local.as_bytes() {
                let value = attribute
                    .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, self.decoder)
                    .map_err(|_| malformed())?;
                return Ok(Some(value.into_owned()));
            }
        }
        Ok(None)
    }

    /// The start tag without the unprefixed attribute `without`, with
    /// `extra` appended to its attributes; an empty-element tag when `empty`.
    fn start_tag(&self, without: Option<&str>, extra: &str, empty: bool) -> Result<Vec<u8>> {
        let mut out = b"<".to_vec();
        out.extend_from_slice(self.start.name().as_ref());
        for attribute in self.start.checked_attributes() {
            let attribute = attribute.map_err(|_| malformed())?;
            let key = attribute.key.as_ref();
            if without.is_some_and(|local| key == local.as_bytes()) {
                continue;
            }
            let raw = attribute.value.as_ref();
            let quote = if raw.contains(&b'"') { b'\'' } else { b'"' };
            out.push(b' ');
            out.extend_from_slice(key);
            out.push(b'=');
            out.push(quote);
            out.extend_from_slice(raw);
            out.push(quote);
        }
        out.extend_from_slice(extra.as_bytes());
        out.extend_from_slice(if empty { b"/>" } else { b">" });
        Ok(out)
    }
}

/// Whether `element` declares `prefix` (the default namespace when empty).
fn declares(element: &BytesStart<'_>, prefix: &[u8]) -> Result<bool> {
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|_| malformed())?;
        let key = attribute.key.as_ref();
        if (prefix.is_empty() && key == b"xmlns")
            || key.strip_prefix(b"xmlns:") == Some(prefix).filter(|p| !p.is_empty())
        {
            return Ok(true);
        }
    }
    Ok(false)
}

/// The relationship id (`r:embed`) of the sound element `bytes`, where
/// `scope` is in effect.
fn sound_relationship(bytes: &[u8], scope: &NamespaceResolver) -> Result<Option<String>> {
    let end = expanded::start_tag_end(bytes)?;
    let inner = expanded::inside(&bytes[..end], scope)?;
    let mut reader = quick_xml::Reader::from_reader(&bytes[..end]);
    let (Event::Start(start) | Event::Empty(start)) =
        reader.read_event().map_err(|_| malformed())?
    else {
        return Err(malformed());
    };
    litchi_ooxml_common::relationships::attribute_value(&start, b"embed", reader.decoder(), &inner)
        .map_err(|error| crate::Error::Xml(error.to_string()))
}

impl Edit {
    /// Set an on/off setting of the click or hover action of a shape
    /// (`p:sp`, `p:pic` or `p:grpSp`) at a depth-first position of a slide:
    /// `highlightClick`, `history` or `endSnd` (ECMA-376 Part 1,
    /// 20.1.2.2.23). The shape must have that action. A value equal to the
    /// schema default removes the attribute. Returns whether the slide
    /// changed; an equal value is an exact no-op.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_pptx::actions::{Flag, Trigger};
    /// use litchi_pptx::hyperlinks::{Link, Target};
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(Position::new(0), "Blank")?;
    /// edit.add_text_box(slide.name(), "Next", (0, 0, 914_400, 914_400))?;
    /// let next = Link {
    ///     target: Target::Action("ppaction://hlinkshowjump?jump=nextslide".into()),
    ///     tooltip: None,
    /// };
    /// edit.set_shape_hyperlink(0_usize, 0_usize, Some(&next))?;
    /// assert!(edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, Flag::HighlightClick, true)?);
    /// assert!(!edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, Flag::HighlightClick, true)?);
    /// let _package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a shape without that
    /// action, a shape that is not a `p:sp`, `p:pic` or `p:grpSp`, or
    /// markup-compatibility content.
    pub fn set_shape_action_flag<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        trigger: Trigger,
        flag: Flag,
        value: bool,
    ) -> Result<bool> {
        let sites = self.action_sites(slide.into(), shape.into(), trigger)?;
        let local = flag.local();
        let mut edits = Vec::new();
        for (span, _) in &sites.actions {
            let action = Action::read(&sites.xml[span.clone()])?;
            // An absent attribute reads as the default; one that is not a
            // boolean is rewritten.
            let current = action
                .attribute(local)?
                .as_deref()
                .map_or(Some(flag.default_value()), crate::actions::parse_boolean);
            if current == Some(value) {
                continue;
            }
            let extra = if value == flag.default_value() {
                String::new()
            } else {
                format!(" {local}=\"{}\"", if value { "1" } else { "0" })
            };
            let tag = action.start_tag(Some(local), &extra, action.empty)?;
            edits.push((span.start..span.start + action.open_end, tag));
        }
        if edits.is_empty() {
            return Ok(false);
        }
        let out = splice(&sites.xml, edits)?;
        self.verify_flags(&sites, &out, trigger, flag, value)?;
        let mut candidate = self.working.clone();
        candidate.get_part_mut(&sites.part_name)?.set_blob(out);
        self.working = candidate;
        Ok(true)
    }

    /// Set (`Some`) or remove (`None`) the embedded sound of the click or
    /// hover action of a shape (`p:sp`, `p:pic` or `p:grpSp`) at a
    /// depth-first position of a slide: an `a:snd` naming a WAV audio part
    /// (ECMA-376 Part 1, 20.1.2.2.32). The shape must have that action. A
    /// new sound adds the audio part (`/ppt/media/audioN.wav`) and its slide
    /// relationship; an audio relationship and part a replacement or
    /// removal leaves unreferenced are removed. Returns whether the slide
    /// changed; a sound with equal bytes and name is an exact no-op.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_pptx::actions::{SoundFile, Trigger};
    /// use litchi_pptx::hyperlinks::{Link, Target};
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(Position::new(0), "Blank")?;
    /// edit.add_text_box(slide.name(), "Next", (0, 0, 914_400, 914_400))?;
    /// let next = Link {
    ///     target: Target::Action("ppaction://hlinkshowjump?jump=nextslide".into()),
    ///     tooltip: None,
    /// };
    /// edit.set_shape_hyperlink(0_usize, 0_usize, Some(&next))?;
    /// let wave = b"RIFF\x04\0\0\0WAVE";
    /// let sound = SoundFile { data: wave, name: "chime.wav" };
    /// assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&sound))?);
    /// assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, None)?);
    /// let _package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// As [`Self::set_shape_action_flag`], and for data that is not a RIFF
    /// WAVE file, a name XML cannot carry, an action holding a sound in a
    /// form this edit does not write, or a signed package.
    pub fn set_shape_action_sound<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        trigger: Trigger,
        sound: Option<&SoundFile<'_>>,
    ) -> Result<bool> {
        if let Some(sound) = sound
            && (!is_wave(sound.data) || !valid_text(sound.name))
        {
            return Err(invalid(
                "an action sound must be a RIFF WAVE file with a name XML can carry",
            ));
        }
        let sites = self.action_sites(slide.into(), shape.into(), trigger)?;
        let slide_part = self.working.get_part(&sites.part_name)?;
        // An exact no-op: no action has a sound to remove, or every one
        // already names a part with these bytes under this name.
        let mut unchanged = true;
        for (span, scope) in &sites.actions {
            let bytes = &sites.xml[span.clone()];
            let action = Action::read(bytes)?;
            let Some(current) = &action.sound else {
                unchanged &= sound.is_none();
                continue;
            };
            let Some(sound) = sound else {
                unchanged = false;
                continue;
            };
            let inner = expanded::inside(&bytes[..action.open_end], scope)?;
            let snd = &bytes[current.clone()];
            let same_part = sound_relationship(snd, &inner)?
                .and_then(|id| slide_part.rels().get(&id).cloned())
                .filter(|relationship| !relationship.is_external())
                .and_then(|relationship| relationship.target_partname().ok())
                .and_then(|name| self.working.get_part(&name).ok())
                .is_some_and(|part| part.blob() == sound.data);
            let snd_action = Action::read(snd)?;
            let same_name = snd_action.attribute("name")?.unwrap_or_default() == sound.name;
            unchanged &= same_part && same_name;
        }
        if unchanged {
            return Ok(false);
        }

        let mut candidate = self.working.clone();
        crate::package::signature::refuse_signed_change(&candidate)?;
        let mut audio_part = None;
        // An audio part of the slide with these bytes is reused.
        let reused = sound.and_then(|sound| same_audio(&candidate, &sites.part_name, sound.data));
        let id = match sound {
            None => None,
            Some(_) if reused.is_some() => reused,
            Some(sound) => {
                let name =
                    crate::shape::theme::next_part_uri(&candidate, "/ppt/media/audio", ".wav")?;
                let reference = name.relative_ref(sites.part_name.base_uri());
                let reltype = if sites.strict {
                    STRICT_AUDIO_REL
                } else {
                    rt::AUDIO
                };
                candidate.add_part(Box::new(BlobPart::new_shared(
                    name.clone(),
                    ct::AUDIO_WAV.to_owned(),
                    std::sync::Arc::new(sound.data.to_vec()),
                )));
                let id = candidate
                    .get_part_mut(&sites.part_name)?
                    .relate_to(&reference, reltype);
                audio_part = Some(name);
                Some(id)
            },
        };
        let mut edits = Vec::new();
        for (span, scope) in &sites.actions {
            let bytes = &sites.xml[span.clone()];
            let action = Action::read(bytes)?;
            let written = match (&id, sound) {
                (Some(id), Some(sound)) => {
                    let inner = expanded::inside(&bytes[..action.open_end], scope)?;
                    new_sound(&action, &inner, id, sound.name, sites.strict)?
                },
                _ => Vec::new(),
            };
            match (&action.sound, action.empty) {
                (Some(current), _) if written.is_empty() && only_child(bytes, &action, current) => {
                    // The action held the sound alone: it closes again.
                    edits.push((span.clone(), action.start_tag(None, "", true)?));
                },
                (Some(current), _) => {
                    edits.push((
                        span.start + current.start..span.start + current.end,
                        written,
                    ));
                },
                (None, true) if !written.is_empty() => {
                    // An empty action element opens to hold the sound.
                    let mut tag = action.start_tag(None, "", false)?;
                    tag.extend_from_slice(&written);
                    tag.extend_from_slice(format!("</{}>", action.name()).as_bytes());
                    edits.push((span.clone(), tag));
                },
                (None, false) if !written.is_empty() => {
                    let at = span.start + action.open_end;
                    edits.push((at..at, written));
                },
                (None, _) => {},
            }
        }
        let out = splice(&sites.xml, edits)?;
        self.verify_sounds(&sites, &out, trigger, id.as_deref())?;
        let part = candidate.get_part_mut(&sites.part_name)?;
        let roots = drop_unreferenced_audio(part, &sites.xml, &out)?;
        part.set_blob(out);
        super::remove_unreferenced_dependencies(&mut candidate, roots)?;
        if let Some(name) = audio_part
            && !candidate.contains_part(&name)
        {
            return Err(invalid("the action sound did not round-trip"));
        }
        crate::package::signature::settle_unsigned_change(&mut candidate)?;
        self.working = candidate;
        Ok(true)
    }

    /// The shape's action elements of `trigger` an edit writes.
    fn action_sites<'k>(
        &mut self,
        slide: crate::slide::Selector<'_>,
        key: crate::shape::Key<'k>,
        trigger: Trigger,
    ) -> Result<Sites<'k>> {
        self.ensure_ready()?;
        let selected = self.resolve_slide(slide)?;
        let owner = self.working.get_part(&selected.part_name)?;
        crate::parts::validate_content_type(owner, ct::PML_SLIDE)?;
        expanded::refuse_unwritten_namespace_forms(owner.blob(), OPERATION)?;
        let xml = owner.blob().to_vec();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(&xml, shape_limits)?;
        if scene.is_rewritten() {
            return Err(refused(
                "action edits do not select markup-compatibility branches",
            ));
        }
        let shape = scene.shape(key)?;
        if !matches!(
            shape,
            crate::shape::Shape::Auto(_)
                | crate::shape::Shape::Picture(_)
                | crate::shape::Shape::Group(_)
        ) {
            return Err(invalid(
                "action settings are written on p:sp, p:pic and p:grpSp shapes",
            ));
        }
        let span = shape.common().span()?.range(xml.len())?;
        let fragment = shape.common().self_contained_xml()?;
        let links = ShapeLinks::scan_for_edit(&fragment, None, false)?;
        let delta = fragment
            .len()
            .checked_sub(span.len())
            .ok_or_else(|| invalid("the self-contained shape is shorter than its span"))?;
        let hover = trigger == Trigger::Hover;
        let non_visual = links
            .non_visual
            .as_ref()
            .ok_or_else(|| invalid("the shape has no non-visual properties"))?;
        let first = if hover {
            non_visual.hovers.first()
        } else {
            non_visual.clicks.first()
        };
        let Some(first) = first else {
            return Err(invalid(if hover {
                "the shape has no hover action"
            } else {
                "the shape has no click action"
            }));
        };
        let mut spans = vec![first.clone()];
        // A shape-wide click is also on the runs that carry the same action.
        if !hover && let Some(shape_click) = &links.shape_click {
            for run in links.paragraphs.iter().flatten().filter(|run| run.text) {
                if let Some(properties) = &run.properties
                    && properties.click.as_ref() == Some(shape_click)
                    && let Some(click) = properties.clicks.first()
                {
                    spans.push(click.clone());
                }
            }
        }
        let places: Vec<usize> = spans.iter().map(|span| span.start).collect();
        let scopes = expanded::scopes_at(&fragment, &places)?;
        let mut actions = Vec::with_capacity(spans.len());
        for (local, scope) in spans.into_iter().zip(scopes) {
            if local.start < links.root_open_end {
                return Err(invalid("an action edit falls inside the shape's root tag"));
            }
            let absolute = span.start + local.start - delta..span.start + local.end - delta;
            actions.push((absolute, scope));
        }
        let shape_id = shape.id();
        drop(scene);
        Ok(Sites {
            part_name: selected.part_name.clone(),
            xml,
            actions,
            strict: links.strict,
            shape_id,
            key,
        })
    }

    /// Read the shape back from `out`: the same shape, each written action
    /// with the flag's value.
    fn verify_flags(
        &self,
        sites: &Sites<'_>,
        out: &[u8],
        trigger: Trigger,
        flag: Flag,
        value: bool,
    ) -> Result<()> {
        for bytes in self.staged_actions(sites, out, trigger)? {
            let action = Action::read(&bytes)?;
            let read = action
                .attribute(flag.local())?
                .as_deref()
                .map_or(Some(flag.default_value()), crate::actions::parse_boolean);
            if read != Some(value) {
                return Err(expanded::changed(OPERATION));
            }
        }
        Ok(())
    }

    /// Read the shape back from `out`: the same shape, each written action
    /// with a sound naming `id`, or none.
    fn verify_sounds(
        &self,
        sites: &Sites<'_>,
        out: &[u8],
        trigger: Trigger,
        id: Option<&str>,
    ) -> Result<()> {
        let staged = self.staged_actions(sites, out, trigger)?;
        if staged.len() != sites.actions.len() {
            return Err(expanded::changed(OPERATION));
        }
        for (bytes, (_, scope)) in staged.iter().zip(&sites.actions) {
            let action = Action::read(bytes)?;
            let inner = expanded::inside(&bytes[..action.open_end], scope)?;
            let read = match &action.sound {
                Some(span) => sound_relationship(&bytes[span.clone()], &inner)?,
                None => None,
            };
            if read.as_deref() != id {
                return Err(expanded::changed(OPERATION));
            }
        }
        Ok(())
    }

    /// The action elements of `trigger` of the edited shape in `out`.
    fn staged_actions(
        &self,
        sites: &Sites<'_>,
        out: &[u8],
        trigger: Trigger,
    ) -> Result<Vec<Vec<u8>>> {
        let staged = crate::shape::Scene::read(out, self.semantic_limits().shape())?;
        let shape = staged.shape(sites.key)?;
        if shape.id() != sites.shape_id {
            return Err(invalid("the action edit moved the shape"));
        }
        let fragment = shape.common().self_contained_xml()?;
        let links = ShapeLinks::scan_for_edit(&fragment, None, false)?;
        let non_visual = links
            .non_visual
            .as_ref()
            .ok_or_else(|| expanded::changed(OPERATION))?;
        let mut spans: Vec<Range<usize>> = Vec::new();
        if trigger == Trigger::Hover {
            spans.extend(non_visual.hovers.first().cloned());
        } else {
            spans.extend(non_visual.clicks.first().cloned());
            if let Some(shape_click) = &links.shape_click {
                for run in links.paragraphs.iter().flatten().filter(|run| run.text) {
                    if let Some(properties) = &run.properties
                        && properties.click.as_ref() == Some(shape_click)
                        && let Some(click) = properties.clicks.first()
                    {
                        spans.push(click.clone());
                    }
                }
            }
        }
        if spans.len() != sites.actions.len() {
            return Err(expanded::changed(OPERATION));
        }
        Ok(spans
            .into_iter()
            .map(|span| fragment[span].to_vec())
            .collect())
    }
}

/// Whether `sound` is all the content of the non-empty `action` element
/// `bytes` holds.
fn only_child(bytes: &[u8], action: &Action<'_>, sound: &Range<usize>) -> bool {
    let close = bytes
        .iter()
        .rposition(|&byte| byte == b'<')
        .unwrap_or(bytes.len());
    bytes[action.open_end..sound.start].is_empty() && bytes[sound.end..close].is_empty()
}

/// A new `a:snd` for `action`, in its namespace, naming relationship `id`.
/// The relationship prefix is `r` where `scope` binds it as spelled to the
/// relationship namespace, else a prefix the sound declares.
fn new_sound(
    action: &Action<'_>,
    scope: &NamespaceResolver,
    id: &str,
    name: &str,
    strict: bool,
) -> Result<Vec<u8>> {
    let relationship = if strict { STRICT_REL } else { REL };
    let element = if action.prefix.is_empty() {
        "snd".to_owned()
    } else {
        format!("{}:snd", String::from_utf8_lossy(&action.prefix))
    };
    let prefix = if action.prefix == b"r" { "r1" } else { "r" };
    let mut out = format!("<{element}");
    if !expanded::binds_as_spelled(scope, prefix.as_bytes(), relationship.as_bytes()) {
        out.push_str(&format!(" xmlns:{prefix}=\"{relationship}\""));
    }
    out.push_str(&format!(" {prefix}:embed=\"{}\"", escape_attribute(id)));
    if !name.is_empty() {
        out.push_str(&format!(" name=\"{}\"", escape_attribute(name)));
    }
    out.push_str("/>");
    Ok(out.into_bytes())
}

/// The id of an audio relationship of `slide` whose part holds `data`.
fn same_audio(package: &litchi_opc::OpcPackage, slide: &PackURI, data: &[u8]) -> Option<String> {
    let part = package.get_part(slide).ok()?;
    part.rels()
        .iter()
        .filter(|relationship| {
            !relationship.is_external()
                && matches!(relationship.reltype(), rt::AUDIO | STRICT_AUDIO_REL)
        })
        .find(|relationship| {
            relationship
                .target_partname()
                .ok()
                .and_then(|name| package.get_part(&name).ok())
                .is_some_and(|audio| audio.blob() == data)
        })
        .map(|relationship| relationship.r_id().to_owned())
}

/// `xml` with each range replaced by its bytes.
fn splice(xml: &[u8], mut edits: Vec<(Range<usize>, Vec<u8>)>) -> Result<Vec<u8>> {
    edits.sort_by_key(|(range, _)| (range.start, range.end));
    if edits.windows(2).any(|pair| pair[0].0.end > pair[1].0.start) {
        return Err(invalid("action edits overlap"));
    }
    let mut out = Vec::with_capacity(xml.len() + 256);
    let mut cursor = 0;
    for (range, bytes) in edits {
        out.extend_from_slice(&xml[cursor..range.start]);
        out.extend_from_slice(&bytes);
        cursor = range.end;
    }
    out.extend_from_slice(&xml[cursor..]);
    Ok(out)
}

/// Remove the audio relationships of `part` that `before` referenced and
/// `after` no longer does, returning their target parts.
pub(super) fn drop_unreferenced_audio(
    part: &mut dyn litchi_opc::Part,
    before: &[u8],
    after: &[u8],
) -> Result<Vec<PackURI>> {
    let ids: Vec<String> = part
        .rels()
        .iter()
        .filter(|relationship| matches!(relationship.reltype(), rt::AUDIO | STRICT_AUDIO_REL))
        .map(|relationship| relationship.r_id().to_owned())
        .collect();
    let kept = super::links::referenced(after, &ids)?;
    let mut roots = Vec::new();
    for index in super::links::referenced(before, &ids)? {
        if kept.contains(&index) {
            continue;
        }
        let id = ids[index].as_str();
        if let Some(relationship) = part.rels().get(id)
            && !relationship.is_external()
            && let Ok(target) = relationship.target_partname()
        {
            roots.push(target);
        }
        part.rels_mut().remove(id);
    }
    Ok(roots)
}
