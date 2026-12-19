//! Shape and text-run click and hover actions.
//!
//! [`Edit::set_shape_hyperlink`] writes a shape's click action on its
//! `p:cNvPr` and on every text run, as OfficeCLI does so readers that look
//! at either place agree; [`Edit::set_run_hyperlink`] writes one run's.
//! [`Edit::set_shape_hover_hyperlink`] and
//! [`Edit::set_text_run_hover_hyperlink`] write the hover action
//! (`a:hlinkHover` on `p:cNvPr`, `a:hlinkMouseOver` on a run's `a:rPr`).
//! `None` removes them. An external target reuses the slide's hyperlink
//! relationship to the same URL, a slide target its relationship to that
//! slide; a hyperlink or slide relationship that an edit leaves without a
//! reference in the slide is removed. Every byte outside the actions the
//! verb names is kept.

use std::ops::Range;

use litchi_core::Position;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::constants::relationship_type as rt;

use quick_xml::name::NamespaceResolver;

use super::{Edit, invalid};
use crate::Result;
use crate::actions::Trigger;
use crate::hyperlinks::link::{Element, REL, STRICT_REL, ShapeLinks};
use crate::hyperlinks::{Link, Target};
use crate::opened::expanded;

const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DML: &str = "http://purl.oclc.org/ooxml/drawingml/main";
const STRICT_SLIDE_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/slide";

/// Which clicks of a shape a verb writes.
#[derive(Clone, Copy)]
enum Scope {
    Shape,
    Run {
        paragraph: usize,
        run: usize,
    },
    /// A run by its position among the paragraph's text runs.
    TextRun {
        paragraph: usize,
        run: usize,
    },
}

pub(super) fn escape_attribute(value: &str) -> String {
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
    value.len() <= 1 << 20
        && value.chars().all(|ch| {
            matches!(ch, '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
        })
}

/// What an existing click holds besides the action this verb writes.
struct ClickContent {
    /// The end of the click's start tag.
    open_end: usize,
    /// Whether the click is an empty element.
    empty: bool,
    /// Attributes and children the verb does not write, such as a sound,
    /// a target frame, an identity or an extension.
    extra: bool,
    /// Content whose removal would lose more than the action: an extension,
    /// an identity or an unrecognized attribute or child.
    opaque: bool,
}

/// The attributes of `a:hlinkClick` (`CT_Hyperlink`) besides its
/// relationship, action and tooltip.
const CLICK_ATTRIBUTES: &[&[u8]] = &[
    b"invalidUrl",
    b"tgtFrame",
    b"history",
    b"highlightClick",
    b"endSnd",
];

const OPERATION: &str = "set_hyperlink";

/// Whether `name` is an attribute this verb writes, by its expanded name:
/// the relationship id, the action or the tooltip.
fn is_written(name: &expanded::Name) -> bool {
    name.attribute
        && match &name.space {
            expanded::Space::None => matches!(name.local.as_slice(), b"action" | b"tooltip"),
            expanded::Space::Uri(uri) => {
                name.local == b"id" && (uri == REL.as_bytes() || uri == STRICT_REL.as_bytes())
            },
            expanded::Space::Unknown(_) => false,
        }
}

/// The attributes the verb writes on a click.
struct Written {
    id: String,
    action: Option<String>,
    tooltip: Option<String>,
    strict: bool,
}

impl Written {
    fn relationship(&self) -> &'static str {
        if self.strict { STRICT_REL } else { REL }
    }

    fn drawing(&self) -> &'static str {
        if self.strict { STRICT_DML } else { DML }
    }

    /// The written attributes, the relationship id under `prefix`.
    fn attributes(&self, prefix: &str) -> String {
        let mut out = format!(" {prefix}:id=\"{}\"", escape_attribute(&self.id));
        if let Some(action) = &self.action {
            out.push_str(&format!(" action=\"{}\"", escape_attribute(action)));
        }
        if let Some(tooltip) = &self.tooltip {
            out.push_str(&format!(" tooltip=\"{}\"", escape_attribute(tooltip)));
        }
        out
    }

    /// The expanded names of the written attributes, sorted.
    fn names(&self) -> Vec<expanded::Name> {
        let mut out = vec![expanded::Name {
            attribute: true,
            space: expanded::Space::Uri(self.relationship().as_bytes().to_vec()),
            local: b"id".to_vec(),
        }];
        for (present, local) in [
            (self.action.is_some(), "action"),
            (self.tooltip.is_some(), "tooltip"),
        ] {
            if present {
                out.push(expanded::Name {
                    attribute: true,
                    space: expanded::Space::None,
                    local: local.as_bytes().to_vec(),
                });
            }
        }
        out.sort();
        out
    }

    /// A new click (or hover action, named `name`) where `scope` is in
    /// effect. Its DrawingML prefix is `prefix` where the scope binds it to
    /// DrawingML as spelled, else a prefix the click declares; it declares
    /// its relationship prefix.
    fn new_click(
        &self,
        scope: &NamespaceResolver,
        prefix: Option<&[u8]>,
        name: &str,
    ) -> Result<Vec<u8>> {
        let (prefix, declare) = match prefix {
            Some(prefix)
                if !prefix.is_empty()
                    && prefix != b"r"
                    && expanded::binds_as_spelled(scope, prefix, self.drawing().as_bytes()) =>
            {
                (
                    String::from_utf8(prefix.to_vec())
                        .map_err(|_| invalid("the DrawingML prefix is not UTF-8"))?,
                    false,
                )
            },
            _ => ("a".to_owned(), true),
        };
        let mut out = format!("<{prefix}:{name}");
        if declare {
            out.push_str(&format!(" xmlns:{prefix}=\"{}\"", self.drawing()));
        }
        out.push_str(&format!(" xmlns:r=\"{}\"", self.relationship()));
        out.push_str(&self.attributes("r"));
        out.push_str("/>");
        let out = out.into_bytes();
        // Read the click where it goes: a DrawingML click with exactly the
        // written attributes.
        let mut names = expanded::names(&out, scope)?;
        let element = names.remove(0);
        names.sort();
        if !element.in_space(self.drawing().as_bytes())
            || element.local != name.as_bytes()
            || names != self.names()
        {
            return Err(expanded::changed(OPERATION));
        }
        reads_back(&out, scope, self)?;
        Ok(out)
    }
}

fn click_content(click: &[u8], scope: &NamespaceResolver) -> Result<ClickContent> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(click);
    reader.config_mut().check_end_names = true;
    let malformed = |_| invalid("an existing click is malformed");
    let (start, empty) = match reader.read_event().map_err(malformed)? {
        Event::Start(start) => (start.into_owned(), false),
        Event::Empty(start) => (start.into_owned(), true),
        _ => return Err(invalid("an existing click is malformed")),
    };
    let open_end = usize::try_from(reader.buffer_position())
        .map_err(|_| invalid("an existing click is too long"))?;
    let mut extra = false;
    let mut opaque = false;
    let tag_scope = expanded::inside(&click[..open_end], scope)?;
    for attribute in start.checked_attributes() {
        let attribute = attribute.map_err(|_| invalid("an existing click is malformed"))?;
        let key = attribute.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            continue;
        }
        let (resolved, local) = tag_scope.resolve_attribute(attribute.key);
        let unprefixed = matches!(resolved, quick_xml::name::ResolveResult::Unbound);
        let name = expanded::Name {
            attribute: true,
            space: match resolved {
                quick_xml::name::ResolveResult::Unbound => expanded::Space::None,
                quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) => {
                    expanded::Space::Uri(
                        litchi_opc::xml_namespace::decoded_uri(uri, reader.decoder())
                            .map_err(|error| crate::Error::Xml(error.to_string()))?
                            .as_bytes()
                            .to_vec(),
                    )
                },
                quick_xml::name::ResolveResult::Unknown(prefix) => expanded::Space::Unknown(prefix),
            },
            local: local.as_ref().to_vec(),
        };
        if is_written(&name) {
            continue;
        }
        extra = true;
        opaque |= !(unprefixed && CLICK_ATTRIBUTES.contains(&local.as_ref()));
    }
    if !empty {
        let mut depth = 0usize;
        loop {
            match reader.read_event().map_err(malformed)? {
                Event::Start(child) => {
                    extra = true;
                    opaque |= depth > 0 || !kept_child(&child, true)?;
                    depth += 1;
                },
                Event::Empty(child) => {
                    extra = true;
                    opaque |= depth > 0 || !kept_child(&child, false)?;
                },
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                },
                Event::Text(text) => {
                    if !text.iter().all(u8::is_ascii_whitespace) {
                        extra = true;
                        opaque = true;
                    }
                },
                Event::Eof => return Err(invalid("an existing click is malformed")),
                _ => {
                    extra = true;
                    opaque = true;
                },
            }
        }
    }
    Ok(ClickContent {
        open_end,
        empty,
        extra,
        opaque,
    })
}

/// Whether a direct child of a click carries nothing removing the click
/// would lose: a sound, or an extension list with only namespace
/// declarations (its content, if any, is checked as the click's).
fn kept_child(child: &quick_xml::events::BytesStart<'_>, _open: bool) -> Result<bool> {
    match child.local_name().as_ref() {
        b"snd" => Ok(true),
        b"extLst" => {
            for attribute in child.checked_attributes() {
                let attribute = attribute.map_err(|_| invalid("an existing click is malformed"))?;
                let key = attribute.key.as_ref();
                if key != b"xmlns" && !key.starts_with(b"xmlns:") {
                    return Ok(false);
                }
            }
            Ok(true)
        },
        _ => Ok(false),
    }
}

/// Refuse to remove `click`, where `scope` is in effect, when it holds an
/// extension, an identity or other content that removing the action would
/// lose.
fn removable(click: &[u8], scope: &NamespaceResolver) -> Result<()> {
    if click_content(click, scope)?.opaque {
        return Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            OPERATION,
            "an existing click holds an extension, an identity or other content that removing \
             it would lose",
        ));
    }
    Ok(())
}

/// The existing `click`, where `scope` is in effect, with the written
/// attributes in place of its own, keeping its other attributes, its
/// namespace declarations and its children; `None` when it holds nothing
/// else, so a new click replaces it. The relationship id takes a prefix
/// already bound to the relationship namespace, or one the click does not
/// use, which it declares.
fn retarget(click: &[u8], scope: &NamespaceResolver, written: &Written) -> Result<Option<Vec<u8>>> {
    let content = click_content(click, scope)?;
    if !content.extra {
        return Ok(None);
    }
    let tag = &click[..content.open_end];
    let tag_scope = expanded::inside(tag, scope)?;
    let mut reader = quick_xml::Reader::from_reader(tag);
    let (quick_xml::events::Event::Start(start) | quick_xml::events::Event::Empty(start)) = reader
        .read_event()
        .map_err(|_| invalid("an existing click is malformed"))?
    else {
        return Err(invalid("an existing click is malformed"));
    };
    let mut out = b"<".to_vec();
    out.extend_from_slice(start.name().as_ref());
    for attribute in start.checked_attributes() {
        let attribute = attribute.map_err(|_| invalid("an existing click is malformed"))?;
        let key = attribute.key.as_ref();
        if !(key == b"xmlns" || key.starts_with(b"xmlns:")) {
            let names = expanded::names(&[b"<x ", key, b"=\"\"/>"].concat(), &tag_scope)?;
            if names.get(1).is_some_and(is_written) {
                continue;
            }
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
    let relationship = written.relationship().as_bytes();
    let used = expanded::prefixes(click)?;
    // A reader finds the relationship id only through a binding spelled as
    // the relationship namespace; one spelled with character references is
    // passed over, and a literal declaration is written instead.
    let bound = std::iter::once(b"r".to_vec())
        .chain(used.iter().cloned())
        .find(|prefix| expanded::binds_as_spelled(&tag_scope, prefix, relationship));
    let prefix = match bound {
        Some(prefix) => {
            String::from_utf8(prefix).map_err(|_| invalid("a relationship prefix is not UTF-8"))?
        },
        None => {
            let prefix = std::iter::once("r".to_owned())
                .chain((1..).map(|n| format!("r{n}")))
                .find(|prefix| {
                    // A new prefix must not shadow a binding in scope, which
                    // content of the click may use in a qualified value, nor
                    // be spelled anywhere in the click.
                    let spelled = [prefix.as_bytes(), b":"].concat();
                    !used.contains(prefix.as_bytes())
                        && !expanded::binds(&tag_scope, prefix.as_bytes())
                        && memchr::memmem::find(click, &spelled).is_none()
                })
                .unwrap_or_else(|| "r".to_owned());
            out.extend_from_slice(
                format!(" xmlns:{prefix}=\"{}\"", written.relationship()).as_bytes(),
            );
            prefix
        },
    };
    out.extend_from_slice(written.attributes(&prefix).as_bytes());
    out.extend_from_slice(if content.empty { b"/>" } else { b">" });
    out.extend_from_slice(&click[content.open_end..]);
    // Read both clicks where they sit: everything but the written
    // attributes of the click itself keeps its expanded name, and those
    // are written once. Descendants keep every name, an attribute spelled
    // like a written one included.
    let split =
        |fragment: &[u8], open_end: usize| -> Result<(Vec<expanded::Name>, Vec<expanded::Name>)> {
            let mut tag = fragment[..open_end].to_vec();
            if !tag.ends_with(b"/>") {
                tag.pop();
                tag.extend_from_slice(b"/>");
            }
            let own = expanded::names(&tag, scope)?.len();
            let mut names = expanded::names(fragment, scope)?;
            let rest = names.split_off(own.min(names.len()));
            Ok((names, rest))
        };
    let (own_before, rest_before) = split(click, content.open_end)?;
    let (own_after, rest_after) = split(&out, expanded::start_tag_end(&out)?)?;
    let kept = |names: &[expanded::Name]| -> Vec<expanded::Name> {
        names
            .iter()
            .filter(|name| !is_written(name))
            .cloned()
            .collect()
    };
    let mut written_names: Vec<expanded::Name> = own_after
        .iter()
        .filter(|name| is_written(name))
        .cloned()
        .collect();
    written_names.sort();
    if kept(&own_before) != kept(&own_after)
        || rest_before != rest_after
        || written_names != written.names()
    {
        return Err(expanded::changed(OPERATION));
    }
    reads_back(&out, scope, written)?;
    Ok(Some(out))
}

/// Check that a reader resolving `click`, where `scope` is in effect, finds
/// the written relationship id, action and tooltip: the id through a
/// binding spelled as the relationship namespace, as the reader matches it.
fn reads_back(click: &[u8], scope: &NamespaceResolver, written: &Written) -> Result<()> {
    use quick_xml::name::{Namespace, ResolveResult};
    let end = expanded::start_tag_end(click)?;
    let tag_scope = expanded::inside(&click[..end], scope)?;
    let mut reader = quick_xml::Reader::from_reader(&click[..end]);
    let (quick_xml::events::Event::Start(start) | quick_xml::events::Event::Empty(start)) = reader
        .read_event()
        .map_err(|_| invalid("a written click is malformed"))?
    else {
        return Err(invalid("a written click is malformed"));
    };
    let (mut id, mut action, mut tooltip) = (Vec::new(), None, None);
    for attribute in start.checked_attributes() {
        let attribute = attribute.map_err(|_| invalid("a written click is malformed"))?;
        let key = attribute.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|_| invalid("a written click is malformed"))?
            .into_owned();
        match tag_scope.resolve_attribute(attribute.key) {
            (ResolveResult::Bound(Namespace(uri)), local)
                if local.as_ref() == b"id"
                    && (uri == REL.as_bytes() || uri == STRICT_REL.as_bytes()) =>
            {
                id.push(value);
            },
            (ResolveResult::Unbound, local) if local.as_ref() == b"action" => action = Some(value),
            (ResolveResult::Unbound, local) if local.as_ref() == b"tooltip" => {
                tooltip = Some(value);
            },
            _ => {},
        }
    }
    if id != [written.id.clone()] || action != written.action || tooltip != written.tooltip {
        return Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            OPERATION,
            "the written hyperlink would not read back as its target and tooltip",
        ));
    }
    Ok(())
}

fn expand(tag: &[u8], element: &Element, content: &[u8]) -> Result<Vec<u8>> {
    let open = tag
        .strip_suffix(b"/>")
        .ok_or_else(|| invalid("an empty element does not end with />"))?;
    let open = open.trim_ascii_end();
    let mut out = Vec::with_capacity(tag.len() + content.len() + 16);
    out.extend_from_slice(open);
    out.push(b'>');
    out.extend_from_slice(content);
    out.extend_from_slice(b"</");
    if !element.prefix.is_empty() {
        out.extend_from_slice(&element.prefix);
        out.push(b':');
    }
    out.extend_from_slice(&element.local);
    out.push(b'>');
    Ok(out)
}

impl Edit {
    /// Set (`Some`) or remove (`None`) the click action of a shape (`p:sp`)
    /// at a depth-first position of a slide: on its `p:cNvPr` and on every
    /// text run of its text body. A picture (`p:pic`) or a group
    /// (`p:grpSp`) carries it on its `p:cNvPr` only. Returns whether the slide
    /// changed; an equal action is an exact no-op.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_pptx::hyperlinks::{Link, Target};
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(Position::new(0), "Blank")?;
    /// edit.add_text_box(slide.name(), "Docs", (0, 0, 914_400, 914_400))?;
    /// let link = Link { target: Target::Url("https://example.com/".into()), tooltip: None };
    /// assert!(edit.set_shape_hyperlink(0_usize, 0_usize, Some(&link))?);
    /// assert!(!edit.set_shape_hyperlink(0_usize, 0_usize, Some(&link))?);
    /// let _package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a shape that is not a
    /// `p:sp`, `p:pic` or `p:grpSp`, a slide target past the last slide, text XML cannot carry,
    /// or markup-compatibility content.
    pub fn set_shape_hyperlink<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        link: Option<&Link>,
    ) -> Result<bool> {
        self.write_clicks(slide.into(), shape.into(), Scope::Shape, link)
    }

    /// Set (`Some`) or remove (`None`) the click action of one text run: the
    /// run at a zero-based position among the run-like children (`a:r`,
    /// `a:br`, `a:fld`) of a zero-based paragraph of a shape's text body.
    /// Returns whether the slide changed; an equal action is an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide, shape, paragraph or run, a run
    /// that is not a text run, a slide target past the last slide, text XML
    /// cannot carry, or markup-compatibility content.
    pub fn set_run_hyperlink<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        paragraph: Position,
        run: Position,
        link: Option<&Link>,
    ) -> Result<bool> {
        self.write_clicks(
            slide.into(),
            shape.into(),
            Scope::Run {
                paragraph: paragraph.get(),
                run: run.get(),
            },
            link,
        )
    }

    /// [`Self::set_run_hyperlink`] for the run at a zero-based position
    /// among the text runs (`a:r`) of the paragraph: line breaks and fields
    /// do not count towards the position.
    ///
    /// # Errors
    ///
    /// As [`Self::set_run_hyperlink`], with a missing text run in place of
    /// a missing run.
    pub fn set_text_run_hyperlink<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        paragraph: Position,
        text_run: Position,
        link: Option<&Link>,
    ) -> Result<bool> {
        self.write_clicks(
            slide.into(),
            shape.into(),
            Scope::TextRun {
                paragraph: paragraph.get(),
                run: text_run.get(),
            },
            link,
        )
    }

    /// Set (`Some`) or remove (`None`) the hover action of a shape (`p:sp`,
    /// `p:pic` or `p:grpSp`) at a depth-first position of a slide: the
    /// `a:hlinkHover` of its `p:cNvPr` (ECMA-376 Part 1, 20.1.2.2.23). The
    /// shape's click action and its runs are left alone. Returns whether
    /// the slide changed; an equal action is an exact no-op.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_pptx::hyperlinks::{Link, Target};
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(Position::new(0), "Blank")?;
    /// edit.add_text_box(slide.name(), "Next", (0, 0, 914_400, 914_400))?;
    /// let next = Link {
    ///     target: Target::Action("ppaction://hlinkshowjump?jump=nextslide".into()),
    ///     tooltip: None,
    /// };
    /// assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, Some(&next))?);
    /// assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, None)?);
    /// let _package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// As [`Self::set_shape_hyperlink`].
    pub fn set_shape_hover_hyperlink<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        link: Option<&Link>,
    ) -> Result<bool> {
        self.write_actions(
            slide.into(),
            shape.into(),
            Scope::Shape,
            link,
            Trigger::Hover,
        )
    }

    /// Set (`Some`) or remove (`None`) the hover action of one text run:
    /// the `a:hlinkMouseOver` of the run at a zero-based position among the
    /// text runs (`a:r`) of a zero-based paragraph of a shape's text body
    /// (ECMA-376 Part 1, 21.1.2.3.6). Returns whether the slide changed; an
    /// equal action is an exact no-op.
    ///
    /// # Errors
    ///
    /// As [`Self::set_text_run_hyperlink`].
    pub fn set_text_run_hover_hyperlink<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        paragraph: Position,
        text_run: Position,
        link: Option<&Link>,
    ) -> Result<bool> {
        self.write_actions(
            slide.into(),
            shape.into(),
            Scope::TextRun {
                paragraph: paragraph.get(),
                run: text_run.get(),
            },
            link,
            Trigger::Hover,
        )
    }

    fn write_clicks(
        &mut self,
        slide: crate::slide::Selector<'_>,
        key: crate::shape::Key<'_>,
        scope: Scope,
        link: Option<&Link>,
    ) -> Result<bool> {
        self.write_actions(slide, key, scope, link, Trigger::Click)
    }

    fn write_actions(
        &mut self,
        slide: crate::slide::Selector<'_>,
        key: crate::shape::Key<'_>,
        scope: Scope,
        link: Option<&Link>,
        trigger: Trigger,
    ) -> Result<bool> {
        let hover = trigger == Trigger::Hover;
        // The element a written action is and the spans, first action and
        // insertion point of that kind in a slot.
        let name = |non_visual: bool| match (hover, non_visual) {
            (false, _) => "hlinkClick",
            (true, true) => "hlinkHover",
            (true, false) => "hlinkMouseOver",
        };
        let first = |element: &Element| -> Option<crate::hyperlinks::Click> {
            if hover {
                element.hover.clone()
            } else {
                element.click.clone()
            }
        };
        let insertion = |element: &Element| -> Option<usize> {
            if hover {
                element.hover_insertion()
            } else {
                element.insertion()
            }
        };
        self.ensure_ready()?;
        if let Some(link) = link {
            let text_ok = match &link.target {
                Target::Url(url) => !url.is_empty() && valid_text(url),
                Target::Action(action) => !action.is_empty() && valid_text(action),
                Target::Slide(position) => position.get() < self.slides.len(),
            };
            if !text_ok || link.tooltip.as_deref().is_some_and(|tip| !valid_text(tip)) {
                return Err(invalid("the hyperlink target or tooltip is not valid"));
            }
        }
        let selected = self.resolve_slide(slide)?;
        let owner = self.working.get_part(&selected.part_name)?;
        crate::parts::validate_content_type(owner, litchi_opc::constants::content_type::PML_SLIDE)?;
        expanded::refuse_unwritten_namespace_forms(owner.blob(), "set_hyperlink")?;
        let xml = owner.blob().to_vec();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(&xml, shape_limits)?;
        if scene.is_rewritten() {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "set_hyperlink",
                "hyperlink edits do not select markup-compatibility branches",
            ));
        }
        let shape = scene.shape(key)?;
        // A picture's and a group's click lives on its `p:cNvPr` alone: a
        // picture has no text body, and a group's runs belong to its members.
        match (shape, scope) {
            (crate::shape::Shape::Auto(_), _)
            | (crate::shape::Shape::Picture(_) | crate::shape::Shape::Group(_), Scope::Shape) => {},
            _ => {
                return Err(invalid(
                    "hyperlinks are written on p:sp shapes, and on p:pic and p:grpSp non-visual properties",
                ));
            },
        }
        let span = shape.common().span()?.range(xml.len())?;
        let fragment = shape.common().self_contained_xml()?;
        // A hover edit is checked as a write even when it removes: the scan
        // records where clicks sit, not hover actions.
        let removal = link.is_none() && !hover;
        // The run, by its position among the paragraph's run-like children.
        let (links, target) = match scope {
            Scope::Shape => (ShapeLinks::scan_for_edit(&fragment, None, removal)?, None),
            Scope::Run { paragraph, run } => (
                ShapeLinks::scan_for_edit(&fragment, Some((paragraph, run)), removal)?,
                Some((paragraph, run)),
            ),
            Scope::TextRun { paragraph, run } => {
                let (links, run) =
                    ShapeLinks::scan_for_text_run_edit(&fragment, paragraph, run, removal)?;
                (links, Some((paragraph, run)))
            },
        };
        if hover && links.decoded_hover {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "set_hyperlink",
                "a hover action cannot be placed when one is bound to its namespace only through a character reference",
            ));
        }
        let delta = fragment
            .len()
            .checked_sub(span.len())
            .ok_or_else(|| invalid("the self-contained shape is shorter than its span"))?;
        let map = |position: usize| -> Result<usize> {
            if position < links.root_open_end {
                return Err(invalid(
                    "a hyperlink edit falls inside the shape's root tag",
                ));
            }
            Ok(span.start + position - delta)
        };
        let shape_id = shape.id();

        // The elements the verb writes and the runs that lack properties.
        let mut targets: Vec<&Element> = Vec::new();
        let mut bare: Vec<(usize, &[u8])> = Vec::new();
        match target {
            None => {
                if let Some(non_visual) = &links.non_visual {
                    targets.push(non_visual);
                }
                // A shape's hover action lives on its `p:cNvPr` alone.
                for run in links
                    .paragraphs
                    .iter()
                    .flatten()
                    .filter(|run| run.text && !hover)
                {
                    match &run.properties {
                        Some(properties) => targets.push(properties),
                        None => bare.push((run.open_end, &run.prefix)),
                    }
                }
            },
            Some((paragraph, run)) => {
                let slot = links
                    .paragraphs
                    .get(paragraph)
                    .and_then(|runs| runs.get(run))
                    .ok_or_else(|| invalid("the run position is past the last run"))?;
                if !slot.text {
                    return Err(invalid("hyperlinks are written on text runs"));
                }
                match &slot.properties {
                    Some(properties) => targets.push(properties),
                    None => bare.push((slot.open_end, &slot.prefix)),
                }
            },
        }
        // An exact no-op: every slot already carries an equal action (or,
        // for a removal, none).
        let unchanged = match link {
            None => targets
                .iter()
                .all(|element| action_spans(element, hover).is_empty()),
            Some(link) => {
                bare.is_empty()
                    && targets.iter().all(|element| {
                        action_spans(element, hover).len() == 1
                            && first(element).is_some_and(|click| {
                                self.resolve_click(&selected.part_name, &click)
                                    .ok()
                                    .flatten()
                                    .is_some_and(|current| current == *link)
                            })
                    })
            },
        };
        if unchanged {
            return Ok(false);
        }

        // The new click, with its relationship staged on a candidate.
        let mut candidate = self.working.clone();
        let written = match link {
            None => None,
            Some(link) => {
                let part = candidate.get_part_mut(&selected.part_name)?;
                let (id, action) = match &link.target {
                    Target::Url(url) => {
                        let reltype = if links.strict {
                            rt::STRICT_HYPERLINK
                        } else {
                            rt::HYPERLINK
                        };
                        (part.relate_to_ext(url, reltype), None)
                    },
                    Target::Slide(position) => {
                        let target = &self.slides[position.get()].part_name;
                        let reference = target.relative_ref(selected.part_name.base_uri());
                        let reltype = if links.strict {
                            STRICT_SLIDE_REL
                        } else {
                            rt::SLIDE
                        };
                        (
                            part.relate_to(&reference, reltype),
                            Some("ppaction://hlinksldjump".to_owned()),
                        )
                    },
                    Target::Action(action) => (String::new(), Some(action.clone())),
                };
                Some(Written {
                    id,
                    action,
                    tooltip: link.tooltip.clone().filter(|tip| !tip.is_empty()),
                    strict: links.strict,
                })
            },
        };
        let drawing_prefix = links.drawing_prefix.as_deref();

        // Every click is read and written where it sits: the scopes in
        // effect at each place the verb writes, found in one pass.
        let mut places = Vec::new();
        for element in &targets {
            if element.empty {
                places.push(element.tag.start);
            } else {
                places.extend(action_spans(element, hover).iter().map(|span| span.start));
                places.extend(insertion(element));
            }
        }
        places.extend(bare.iter().map(|(at, _)| *at));
        let scopes = expanded::scopes_at(&fragment, &places)?;
        let scope_at = |position: usize| -> Result<&NamespaceResolver> {
            places
                .iter()
                .position(|&place| place == position)
                .map(|index| &scopes[index])
                .ok_or_else(|| invalid("a hyperlink edit has no scope"))
        };

        // Whether an existing action is replaced or removed, which can
        // leave its relationship without a reference.
        let replaced = targets
            .iter()
            .any(|element| !action_spans(element, hover).is_empty());
        let mut edits: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
        for element in targets {
            let tag = &fragment[element.tag.clone()];
            let name = name(element.local == b"cNvPr");
            match (&written, element.empty) {
                (Some(written), true) => {
                    let inner = expanded::inside(tag, scope_at(element.tag.start)?)?;
                    let click = written.new_click(&inner, drawing_prefix, name)?;
                    edits.push((element.tag.clone(), expand(tag, element, &click)?));
                },
                (Some(written), false) => match action_spans(element, hover).split_first() {
                    // Update the first click in place, drop any others.
                    Some((first, rest)) => {
                        let scope = scope_at(first.start)?;
                        let existing = &fragment[first.clone()];
                        let updated = match retarget(existing, scope, written)? {
                            Some(updated) => updated,
                            None => written.new_click(scope, drawing_prefix, name)?,
                        };
                        edits.push((first.clone(), updated));
                        for span in rest {
                            removable(&fragment[span.clone()], scope_at(span.start)?)?;
                            edits.push((span.clone(), Vec::new()));
                        }
                    },
                    None => {
                        let at = insertion(element)
                            .ok_or_else(|| invalid("an element has no end tag"))?;
                        let click = written.new_click(scope_at(at)?, drawing_prefix, name)?;
                        edits.push((at..at, click));
                    },
                },
                (None, _) => {
                    for span in action_spans(element, hover) {
                        removable(&fragment[span.clone()], scope_at(span.start)?)?;
                        edits.push((span.clone(), Vec::new()));
                    }
                },
            }
        }
        if let Some(written) = &written {
            let action = name(false);
            for (at, prefix) in bare {
                let name = if prefix.is_empty() {
                    "rPr".to_owned()
                } else {
                    format!("{}:rPr", String::from_utf8_lossy(prefix))
                };
                let click = written.new_click(scope_at(at)?, drawing_prefix, action)?;
                let mut content = format!("<{name}>").into_bytes();
                content.extend_from_slice(&click);
                content.extend_from_slice(format!("</{name}>").as_bytes());
                edits.push((at..at, content));
            }
        }
        if edits.is_empty() {
            return Ok(false);
        }
        let mut mapped = Vec::with_capacity(edits.len());
        for (range, bytes) in edits {
            mapped.push((map(range.start)?..map(range.end)?, bytes));
        }
        mapped.sort_by_key(|(range, _)| (range.start, range.end));
        if mapped
            .windows(2)
            .any(|pair| pair[0].0.end > pair[1].0.start)
        {
            return Err(invalid("hyperlink edits overlap"));
        }
        let mut out = Vec::with_capacity(xml.len() + 256);
        let mut cursor = 0;
        for (range, bytes) in mapped {
            out.extend_from_slice(&xml[cursor..range.start]);
            out.extend_from_slice(&bytes);
            cursor = range.end;
        }
        out.extend_from_slice(&xml[cursor..]);
        // Read the candidate back: the same shapes, the click in place.
        let staged = crate::shape::Scene::read(&out, shape_limits)?;
        let staged_shape = staged.shape(key)?;
        if staged_shape.id() != shape_id {
            return Err(invalid("the hyperlink edit moved the shape"));
        }
        let read = ShapeLinks::scan(&staged_shape.common().self_contained_xml()?)?;
        let present = match target {
            None if hover => read
                .non_visual
                .as_ref()
                .is_some_and(|non_visual| !non_visual.hovers.is_empty()),
            None => read.shape_click.is_some(),
            Some((paragraph, run)) => read
                .paragraphs
                .get(paragraph)
                .and_then(|runs| runs.get(run))
                .and_then(|slot| slot.properties.as_ref())
                .is_some_and(|properties| !action_spans(properties, hover).is_empty()),
        };
        if present != written.is_some() {
            return Err(invalid("the hyperlink edit did not round-trip"));
        }
        let part = candidate.get_part_mut(&selected.part_name)?;
        // A removed action can take its sound with it: its audio
        // relationship and part go as well when nothing else uses them.
        let mut sounds = Vec::new();
        if replaced {
            drop_unreferenced_links(part, &xml, &out)?;
            sounds = super::action_extras::drop_unreferenced_audio(part, &xml, &out)?;
        }
        part.set_blob(out);
        if !sounds.is_empty() {
            super::remove_unreferenced_dependencies(&mut candidate, sounds)?;
        }
        self.working = candidate;
        Ok(true)
    }
}

/// The spans of a slot's direct click actions, or its hover actions.
fn action_spans(element: &Element, hover: bool) -> &[Range<usize>] {
    if hover {
        &element.hovers
    } else {
        &element.clicks
    }
}

/// Whether a relationship type is one a click or hover action writes.
fn is_link_type(reltype: &str) -> bool {
    [
        rt::HYPERLINK,
        rt::STRICT_HYPERLINK,
        rt::SLIDE,
        STRICT_SLIDE_REL,
    ]
    .contains(&reltype)
}

/// Remove the hyperlink and slide relationships of `part` that the slide
/// XML `before` referenced and `after` no longer does. Any attribute whose
/// value equals a relationship id counts as a reference, so an id still
/// spelled anywhere in the slide is kept.
fn drop_unreferenced_links(
    part: &mut dyn litchi_opc::Part,
    before: &[u8],
    after: &[u8],
) -> Result<()> {
    let ids: Vec<String> = part
        .rels()
        .iter()
        .filter(|relationship| is_link_type(relationship.reltype()))
        .map(|relationship| relationship.r_id().to_owned())
        .collect();
    if ids.is_empty() {
        return Ok(());
    }
    let kept = referenced(after, &ids)?;
    for id in referenced(before, &ids)? {
        if !kept.contains(&id) {
            part.rels_mut().remove(ids[id].as_str());
        }
    }
    Ok(())
}

/// The indices of `ids` that some attribute of `xml` spells as its value.
pub(super) fn referenced(xml: &[u8], ids: &[String]) -> Result<Vec<usize>> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut found = vec![false; ids.len()];
    loop {
        match reader
            .read_event()
            .map_err(|error| crate::Error::Xml(error.to_string()))?
        {
            Event::Start(element) | Event::Empty(element) => {
                for attribute in element.checked_attributes() {
                    let attribute =
                        attribute.map_err(|error| crate::Error::Xml(error.to_string()))?;
                    let value = attribute
                        .decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            reader.decoder(),
                        )
                        .map_err(|error| crate::Error::Xml(error.to_string()))?;
                    if let Some(index) = ids.iter().position(|id| *id == value) {
                        found[index] = true;
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(found
        .iter()
        .enumerate()
        .filter_map(|(index, &seen)| seen.then_some(index))
        .collect())
}

impl Edit {
    /// Resolve a click action of the slide part `slide` against the staged
    /// relationships and slide order.
    fn resolve_click(
        &self,
        slide: &litchi_opc::PackURI,
        click: &crate::hyperlinks::Click,
    ) -> Result<Option<Link>> {
        let rels = self.working.get_part(slide)?.rels();
        Link::resolve(
            click,
            |id| {
                let Some(relationship) = rels.get(id) else {
                    return Ok(None);
                };
                Ok(Some(if relationship.is_external() {
                    (true, relationship.target_ref().to_owned())
                } else {
                    (false, relationship.target_partname()?.to_string())
                }))
            },
            |part| {
                Ok(self
                    .slides
                    .iter()
                    .position(|slide| slide.part_name.as_str() == part)
                    .map(Position::new))
            },
        )
    }
}

#[cfg(test)]
mod tests {
    use litchi_core::Position;

    use crate::hyperlinks::{Click, Link, Target};

    fn deck() -> crate::Package {
        let source = crate::Package::new().unwrap();
        let mut edit = source.edit().unwrap();
        for at in 0..2 {
            let slide = edit.insert_slide(Position::new(at), "Blank").unwrap();
            edit.add_text_box(slide.name(), "Docs", (0, 0, 914_400, 914_400))
                .unwrap();
        }
        edit.commit().unwrap().into_package()
    }

    fn shape_link(package: &crate::Package) -> Option<Link> {
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide(0).unwrap().unwrap();
        let scene = slide.scene().unwrap();
        let handle = scene.shape(0_usize).unwrap().unwrap();
        let click = Click::of_shape(handle.view()).unwrap()?;
        slide.hyperlink(&click).unwrap()
    }

    #[test]
    fn shape_and_run_links_round_trip() {
        let source = deck();
        let url = Link {
            target: Target::Url("https://example.com/a?b&c".into()),
            tooltip: Some("Open \"docs\"".into()),
        };
        let mut edit = source.edit().unwrap();
        assert!(
            edit.set_shape_hyperlink(0_usize, 0_usize, Some(&url))
                .unwrap()
        );
        let package = edit.commit().unwrap().into_package();
        assert_eq!(shape_link(&package), Some(url.clone()));
        // Equal again: an exact no-op, even after a reopen.
        let reopened = crate::Package::from_bytes(&package.to_bytes().unwrap()).unwrap();
        let mut edit = reopened.edit().unwrap();
        assert!(
            !edit
                .set_shape_hyperlink(0_usize, 0_usize, Some(&url))
                .unwrap()
        );
        // A slide jump replaces it; a removal drops it.
        let jump = Link {
            target: Target::Slide(Position::new(1)),
            tooltip: None,
        };
        assert!(
            edit.set_shape_hyperlink(0_usize, 0_usize, Some(&jump))
                .unwrap()
        );
        let package = edit.commit().unwrap().into_package();
        assert_eq!(shape_link(&package), Some(jump));
        let mut edit = package.edit().unwrap();
        assert!(edit.set_shape_hyperlink(0_usize, 0_usize, None).unwrap());
        assert!(!edit.set_shape_hyperlink(0_usize, 0_usize, None).unwrap());
        let package = edit.commit().unwrap().into_package();
        assert_eq!(shape_link(&package), None);
        // A run action.
        let next = Link {
            target: Target::Action("ppaction://hlinkshowjump?jump=nextslide".into()),
            tooltip: None,
        };
        let mut edit = package.edit().unwrap();
        assert!(
            edit.set_run_hyperlink(
                0_usize,
                0_usize,
                Position::new(0),
                Position::new(0),
                Some(&next)
            )
            .unwrap()
        );
        assert!(
            edit.set_run_hyperlink(
                0_usize,
                0_usize,
                Position::new(0),
                Position::new(9),
                Some(&next)
            )
            .is_err()
        );
        let package = edit.commit().unwrap().into_package();
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide(0).unwrap().unwrap();
        let scene = slide.scene().unwrap();
        let handle = scene.shape(0_usize).unwrap().unwrap();
        let body = handle.view().text_body().unwrap().unwrap();
        let run = &body.paragraphs[0].runs[0];
        let click = Click::from_text(run.properties.hyperlink.as_ref().unwrap());
        assert_eq!(slide.hyperlink(&click).unwrap(), Some(next));
    }
}
