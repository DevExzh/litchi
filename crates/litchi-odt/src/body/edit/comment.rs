//! Annotation elements, their header fields and the range they comment on.
use super::super::{Body, Kind, Node, NodeId};
use super::{
    BodyEdits, Claim, Fragment, Location, Ns, Placement, Result, Splice, end_tag, invalid,
    open_form, push_attribute, start_tag_range, xml,
};
mod anchors;
mod scope;
pub(super) mod structure;
pub(in crate::body) use anchors::{Index, RunIndex};
use std::ops::Range;

/// A comment with its identity, state and place.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct NewComment {
    /// The text.
    pub text: String,
    /// The author, date, initials and state.
    pub fields: CommentUpdate,
    /// The numeric identifier of the comment this one answers.
    pub parent: Option<u32>,
    /// One-based body paragraph containing the end marker, if different.
    pub end_paragraph: Option<usize>,
    /// Number of runs preceding the end marker, defaulting to all runs.
    pub end_run: Option<usize>,
    /// The number of runs of the paragraph before the comment. A comment
    /// without it goes to the place of the insertion.
    pub after_runs: Option<usize>,
    /// Whether the comment covers the text up to the end of the paragraph.
    pub range: bool,
}

/// Changes to the fields of a comment.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct CommentUpdate {
    /// The author (`dc:creator`).
    pub author: Option<String>,
    /// The date (`dc:date`) as an XML Schema `date` or `dateTime`.
    pub date: Option<String>,
    /// The initials of the author (`meta:creator-initials`).
    pub initials: Option<String>,
    /// Whether the comment is resolved (`loext:resolved`).
    pub done: Option<bool>,
}

impl CommentUpdate {
    /// Whether the update changes nothing.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    fn validate(&self) -> Result<()> {
        for value in [&self.author, &self.initials].into_iter().flatten() {
            xml::check_text(value, "comment field")?;
        }
        if let Some(date) = &self.date {
            litchi_odf_common::value::parse_date_time(date)
                .map_err(|_| invalid("a comment date has the form 2026-01-31T12:00:00"))?;
        }
        Ok(())
    }

    /// The header elements in schema order with their new text.
    fn elements(&self) -> [(Ns, &'static str, Option<&str>); 3] {
        [
            (Ns::Dc, "creator", self.author.as_deref()),
            (Ns::Dc, "date", self.date.as_deref()),
            (Ns::Meta, "creator-initials", self.initials.as_deref()),
        ]
    }
}

const INITIALS: [(Ns, &str); 3] = [
    (Ns::Meta, "creator-initials"),
    (Ns::Loext, "sender-initials"),
    (Ns::Text, "sender-initials"),
];

fn is_initials(ns: Ns, local: &[u8]) -> bool {
    matches!(
        (ns, local),
        (Ns::Meta, b"creator-initials") | (Ns::Loext | Ns::Text, b"sender-initials")
    )
}

/// Whether a child of an annotation describes it and is not its text.
pub(in crate::body) fn is_header(ns: Ns, local: &[u8]) -> bool {
    ns == Ns::Dc || (ns, local) == (Ns::Meta, b"date-string") || is_initials(ns, local)
}

/// Each new element owns any declaration missing from its insertion scope.
fn declare(out: &mut String, parent: Node<'_>, ns: Ns) {
    let prefix = parent.body().prefixes().prefix(ns);
    if !parent.bound(ns, prefix) {
        scope::declare(out, prefix, ns.uri());
    }
}

pub(super) fn paragraph(out: &mut String, parent: Node<'_>, text: &str, kept: &[super::Kept]) {
    let body = parent.body();
    let prefixes = body.prefixes();
    prefixes.tag(out, "<", Ns::Text, "p", "");
    declare(out, parent, Ns::Text);
    super::close_element(out, prefixes, Ns::Text, "p", &mut |out| {
        crate::body::kept::encode(out, prefixes, body.content(), text, kept);
    });
}

fn element(out: &mut String, parent: Node<'_>, ns: Ns, local: &str, text: &str) {
    let prefixes = parent.body().prefixes();
    out.push('<');
    prefixes.push_name(out, ns, local);
    declare(out, parent, ns);
    out.push('>');
    xml::escape_into(out, text);
    out.push_str("</");
    prefixes.push_name(out, ns, local);
    out.push('>');
}

impl<'a> Node<'a> {
    /// The initials of the author of a comment.
    #[must_use]
    pub fn initials(self) -> Option<std::borrow::Cow<'a, str>> {
        if self.kind() != Kind::Annotation || !self.xml().contains("initials") {
            return None;
        }
        INITIALS
            .into_iter()
            .find_map(|(ns, local)| self.child_element_text(ns, local))
    }

    fn bound(self, ns: Ns, prefix: &str) -> bool {
        self.body()
            .binding(self.range().start + 1, prefix)
            .is_some_and(|(_, uri)| uri == ns.uri())
    }

    fn field(self, ns: Ns, local: &str) -> Option<(&'a str, &'a str)> {
        let tag = self.start_tag();
        if !tag.contains(local) {
            return None;
        }
        xml::attributes(tag).find(|(key, _)| {
            key.split_once(':')
                .is_some_and(|(prefix, attr)| attr == local && self.bound(ns, prefix))
        })
    }

    /// Writer only treats the literal true in its extension as resolved.
    #[must_use]
    pub fn resolved(self) -> bool {
        self.field(Ns::Loext, "resolved")
            .is_some_and(|(_, raw)| xml::unescape(raw) == "true")
    }

    /// The native name of the comment that this one answers.
    #[must_use]
    pub fn answered_comment(self) -> Option<std::borrow::Cow<'a, str>> {
        [Ns::Loext, Ns::Office]
            .into_iter()
            .find_map(|ns| self.field(ns, "parent-name"))
            .map(|(_, v)| xml::unescape(v))
    }

    /// Whether all native spellings agree with the new state and initials.
    #[must_use]
    pub fn comment_fields_agree(self, fields: &CommentUpdate) -> bool {
        if let Some(done) = fields.done {
            for ns in [Ns::Loext, Ns::Office] {
                if let Some((_, v)) = self.field(ns, "resolved")
                    && xml::unescape(v) != if done { "true" } else { "false" }
                {
                    return false;
                }
            }
        }
        if let Some(initials) = &fields.initials {
            for (ns, local) in INITIALS {
                if self
                    .child_element_text(ns, local)
                    .is_some_and(|v| v != *initials)
                {
                    return false;
                }
            }
        }
        true
    }
}

fn end_marker(out: &mut String, parent: Node<'_>, name: &str) {
    let prefixes = parent.body().prefixes();
    prefixes.tag(out, "<", Ns::Office, "annotation-end", "");
    declare(out, parent, Ns::Office);
    push_attribute(out, prefixes, Ns::Office, "name", name);
    out.push_str("/>");
}

impl BodyEdits {
    fn render_comment(
        &mut self,
        owner: Node<'_>,
        last: Node<'_>,
        new: &NewComment,
    ) -> Result<(String, String)> {
        let body = owner.body();
        let prefixes = body.prefixes();
        xml::check_text(&new.text, "comment text")?;
        new.fields.validate()?;
        let mut id = self.generated.next_comment.unwrap_or_else(|| body.free(1));
        let parent = if let Some(number) = new.parent {
            if let Some(node) = body.comment(number) {
                if let Some(name) = node.comment_name().filter(|v| !v.is_empty()) {
                    Some(name.into_owned())
                } else {
                    self.claim(body, node.id(), start_tag_range(node), Claim::StartTag)?;
                    let fields = &mut self.edit_mut(node.id()).attributes;
                    if let Some((_, _, name)) = fields.first() {
                        name.clone()
                    } else {
                        let assigned = if body.reserved(number) {
                            let held = id;
                            id = body.free(id + 1);
                            held
                        } else {
                            number
                        };
                        let name = assigned.to_string();
                        fields.push((Ns::Office, "name", Some(name.clone())));
                        let mut end = String::new();
                        let owner = node
                            .parent()
                            .ok_or_else(|| invalid("the ODT comment has no parent"))?;
                        end_marker(&mut end, owner, &name);
                        self.place(
                            body,
                            owner,
                            Placement::After(node.id()),
                            Fragment::Markup(end),
                        )?;
                        Some(name)
                    }
                }
            } else if number > 0 && number < id && !body.reserved(number) {
                Some(number.to_string())
            } else {
                return Err(invalid("parentId names no comment to reply to"));
            }
        } else {
            None
        };
        self.generated.next_comment = Some(body.free(id + 1));
        let name = id.to_string();
        let mut out = String::from("<");
        prefixes.push_name(&mut out, Ns::Office, "annotation");
        declare(&mut out, owner, Ns::Office);
        push_attribute(&mut out, prefixes, Ns::Office, "name", &name);
        if new.parent.is_some() || new.fields.done == Some(true) {
            let ext = owner.attribute_prefixes(&mut out, Ns::Loext);
            if new.fields.done == Some(true) {
                push_attribute(&mut out, &ext, Ns::Loext, "resolved", "true");
            }
            if let Some(parent) = &parent {
                push_attribute(&mut out, &ext, Ns::Loext, "parent-name", parent);
            }
        }
        out.push('>');
        for (ns, local, text) in new.fields.elements() {
            if let Some(text) = text {
                element(&mut out, owner, ns, local, text);
            }
        }
        paragraph(&mut out, owner, &new.text, &[]);
        out.push_str("</");
        prefixes.push_name(&mut out, Ns::Office, "annotation");
        out.push('>');
        let mut end = String::new();
        // Word drops a named point comment without its matching marker.
        // Keep the pair together even when another edit uses this offset.
        end_marker(if new.range { &mut end } else { &mut out }, last, &name);
        Ok((out, end))
    }

    pub(super) fn insert_comment(
        &mut self,
        body: Body<'_>,
        location: Location,
        new: &NewComment,
    ) -> Result<()> {
        let parent = super::node(body, location.parent)?;
        let start = match new.after_runs {
            Some(count) => parent.boundary(count)?,
            None if new.range => Placement::Start,
            None => location.placement,
        };
        let last = if let Some(n) = new.end_paragraph {
            body.comment_paragraph(n)
                .filter(|p| {
                    p.id() >= parent.id() && parent.parent().map(Node::id) == Some(NodeId::BODY)
                })
                .ok_or_else(|| invalid("the end paragraph must follow the comment start"))?
        } else {
            parent
        };
        if !new.range && (new.end_paragraph.is_some() || new.end_run.is_some())
            || parent.id() == last.id()
                && new
                    .end_run
                    .is_some_and(|end| end < new.after_runs.unwrap_or_default())
        {
            return Err(invalid("inconsistent ODT comment range"));
        }
        let finish = match new.end_run {
            Some(count) => last.boundary(count)?,
            None => Placement::End,
        };
        let (markup, end) = self.render_comment(parent, last, new)?;
        self.place(body, parent, start, Fragment::Markup(markup))?;
        if !end.is_empty() {
            self.place(body, last, finish, Fragment::Markup(end))?;
        }
        Ok(())
    }

    /// Change the author, date, initials or state of a comment.
    pub(crate) fn update_comment(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        update: &CommentUpdate,
    ) -> Result<()> {
        let target = super::node(body, id)?;
        if target.kind() != Kind::Annotation {
            return Err(invalid("only an ODT comment has comment fields"));
        }
        update.validate()?;
        self.claim(body, id, start_tag_range(target), Claim::StartTag)?;
        let held = self.edit_mut(id).comment.get_or_insert_default();
        for (held, new) in [
            (&mut held.author, &update.author),
            (&mut held.date, &update.date),
            (&mut held.initials, &update.initials),
        ] {
            if new.is_some() {
                held.clone_from(new);
            }
        }
        held.done = update.done.or(held.done);
        Ok(())
    }
}

/// A formerly unnamed point must have a name before it can receive a reply.
pub(super) fn named_tag(target: Node<'_>, name: &str) -> String {
    let mut tag = super::normalize_tag(target.start_tag());
    let mut pair = String::new();
    let prefixes = target.attribute_prefixes(&mut pair, Ns::Office);
    push_attribute(&mut pair, &prefixes, Ns::Office, "name", name);
    tag.insert_str(1 + xml::tag_name(&tag).len(), &pair);
    tag
}

/// The start tag of `target` with the state `done`.
pub(super) fn tag(target: Node<'_>, done: Option<bool>) -> String {
    let mut tag = super::normalize_tag(target.start_tag());
    let Some(done) = done else {
        return tag;
    };
    let value = if done { "true" } else { "false" };
    for ns in [Ns::Office, Ns::Loext] {
        if let Some((key, _)) = target.field(ns, "resolved") {
            if let Some((_, span)) = xml::attribute_span(&tag, key) {
                tag.replace_range(span, value);
            }
        } else if ns == Ns::Loext {
            let mut pair = String::new();
            let prefixes = target.attribute_prefixes(&mut pair, ns);
            push_attribute(&mut pair, &prefixes, ns, "resolved", value);
            tag.insert_str(1 + xml::tag_name(&tag).len(), &pair);
        }
    }
    tag
}

/// Reuse existing field tags, including local bindings and legacy initials.
fn header(
    target: Node<'_>,
    update: &CommentUpdate,
    whole: bool,
) -> Result<Vec<(Range<usize>, String)>> {
    let source = &target.body().content()[target.content_range()];
    let mut out: Vec<(Range<usize>, String)> = Vec::new();
    let mut fields = update.elements();
    let mut seen = [false; 3];
    let mut after = 0;
    for (name, range) in super::direct_children(source)? {
        let Some((ns, local)) = target
            .body()
            .comment_element(target.content_range().start + range.start, name.as_bytes())
        else {
            continue;
        };
        if !is_header(ns, local) {
            continue;
        }
        let index = match (ns, local) {
            (Ns::Dc, b"creator") => 0,
            (Ns::Dc, b"date") => 1,
            (Ns::Meta, b"date-string") if update.date.is_some() => {
                out.push((range, String::new()));
                continue;
            },
            _ if is_initials(ns, local) => 2,
            _ => {
                if whole {
                    out.push((range.clone(), source[range].to_owned()));
                }
                continue;
            },
        };
        let mut bytes = String::new();
        for (i, (space, key, value)) in fields.iter_mut().enumerate().take(index) {
            if !seen[i]
                && let Some(text) = value.take()
            {
                element(&mut bytes, target, *space, key, text);
            }
        }
        let raw = &source[range.clone()];
        if fields[index].2.is_some() || whole || !bytes.is_empty() {
            let end =
                xml::tag_end(raw.as_bytes(), 0).ok_or_else(|| invalid("invalid comment field"))?;
            let tag = super::normalize_tag(&raw[..end]);
            if let Some(text) = fields[index].2 {
                bytes.push_str(&open_form(&tag));
                xml::escape_into(&mut bytes, text);
                bytes.push_str(&end_tag(&tag));
            } else {
                bytes.push_str(&tag);
                bytes.push_str(&raw[end..]);
            }
        }
        seen[index] = true;
        after = range.end;
        if !bytes.is_empty() {
            out.push((range, bytes));
        }
    }
    let mut extra = String::new();
    for (i, (ns, key, value)) in fields.into_iter().enumerate() {
        if !seen[i]
            && let Some(text) = value
        {
            element(&mut extra, target, ns, key, text);
        }
    }
    if !extra.is_empty() {
        out.push((after..after, extra));
    }
    Ok(out)
}

pub(super) fn whole_header(
    target: Node<'_>,
    update: Option<&CommentUpdate>,
    out: &mut String,
) -> Result<()> {
    for (_, bytes) in header(target, update.unwrap_or(&CommentUpdate::default()), true)? {
        out.push_str(&bytes);
    }
    Ok(())
}

/// The splices of a comment whose text stays.
pub(super) fn splices(
    target: Node<'_>,
    update: &CommentUpdate,
    out: &mut Vec<Splice>,
) -> Result<()> {
    let tag = tag(target, update.done);
    if target.is_empty_element() {
        let mut bytes = open_form(&tag);
        whole_header(target, Some(update), &mut bytes)?;
        bytes.push_str(&end_tag(&tag));
        out.push(Splice {
            range: target.range(),
            bytes,
            start_tag: false,
        });
        return Ok(());
    }
    let base = target.content_range().start;
    let changes = header(target, update, false)?;
    if update.done.is_some() {
        // A field inserted right behind the start tag touches its splice.
        out.push(Splice {
            range: start_tag_range(target),
            bytes: tag,
            start_tag: true,
        });
    }
    for (range, bytes) in changes {
        out.push(Splice {
            range: base + range.start..base + range.end,
            bytes,
            start_tag: false,
        });
    }
    Ok(())
}

/// A plain unnamed point annotation for the original low-level insertion.
pub(super) fn render(
    out: &mut String,
    parent: Node<'_>,
    text: &str,
    author: Option<&str>,
) -> Result<()> {
    let prefixes = parent.body().prefixes();
    xml::check_text(text, "comment text")?;
    prefixes.tag(out, "<", Ns::Office, "annotation", "");
    declare(out, parent, Ns::Office);
    out.push('>');
    if let Some(author) = author {
        xml::check_text(author, "comment author")?;
        element(out, parent, Ns::Dc, "creator", author);
    }
    paragraph(out, parent, text, &[]);
    prefixes.tag(out, "</", Ns::Office, "annotation", ">");
    Ok(())
}
