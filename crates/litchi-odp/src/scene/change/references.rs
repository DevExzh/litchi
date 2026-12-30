//! Keep the targets of internal links, shows, animations and connectors
//! consistent with the IDs and names actually removed by a structural edit.
use super::{Attribute, Change, Fragment, GridEdit, Planner, Range, Result, invalid, unsupported};
use crate::attributes::Bindings;
use crate::scene::parts;
use litchi_odf_common::namespace::{ANIMNS, DRAWNS, PRESENTATIONNS, SMILNS, TEXTNS, XLINKNS};
use quick_xml::{Reader, events::Event};
use std::collections::HashMap;

#[derive(Default)]
struct Targets<'a> {
    names: HashMap<&'a str, Option<&'a str>>,
    pages: HashMap<&'a str, Option<&'a str>>,
    ids: std::collections::HashSet<String>,
    moved: std::collections::HashSet<String>,
}

fn rename_refusal(reason: &'static str) -> litchi_core::Error {
    litchi_core::Error::Refused(litchi_core::edit::Refusal::new(
        litchi_core::edit::RefusalKind::UnsupportedOperation,
        "odp.rename",
        reason,
    ))
}

fn notice(out: &mut Vec<&'static str>, value: &'static str) {
    if !out.contains(&value) {
        out.push(value);
    }
}

/// An open element of the part.
struct Open {
    mark: usize,
    unwrap: bool,
    opening: Range<usize>,
    /// Whether children were deleted, and whether any stays.
    dropped: bool,
    kept: bool,
    parallel: bool,
    sounds: Vec<Range<usize>>,
}

impl<'a> Planner<'a> {
    pub(super) fn repair(
        &mut self,
        changes: &'a [Change],
        out: &mut Vec<&'static str>,
    ) -> Result<()> {
        let mut targets = Targets::default();
        let mut removal = false;
        for c in changes {
            match c {
                Change::SetPageName { page, .. } | Change::RemovePage { page } => {
                    let next = if let Change::SetPageName { name, .. } = c {
                        Some(name.as_str())
                    } else {
                        None
                    };
                    removal |= next.is_none();
                    if let Some(old) = self.page(*page)?.name()
                        && Some(old) != next
                    {
                        targets.pages.insert(old, next);
                        targets.names.insert(old, next);
                    }
                },
                Change::SetAttribute {
                    object,
                    attribute: Attribute::Name,
                    ..
                }
                | Change::RemoveObject { object } => {
                    let next = if let Change::SetAttribute { value, .. } = c {
                        value.as_deref().filter(|s| !s.is_empty())
                    } else {
                        None
                    };
                    removal |= next.is_none();
                    if let Some(old) = self.object(object)?.name()
                        && Some(old) != next
                    {
                        targets.names.insert(old, next);
                    }
                },
                Change::TransferText { from, to, action }
                    if from.story.object.page != to.story.object.page
                        && !matches!(
                            action,
                            super::TextAction::Copy | super::TextAction::CopyBefore
                        )
                        && self.xml.contains(":targetElement") =>
                {
                    ids(
                        &self.xml[self.text_range(from)?.0],
                        &mut targets.moved,
                        true,
                    )?;
                    if *action == super::TextAction::Swap {
                        ids(&self.xml[self.text_range(to)?.0], &mut targets.moved, true)?;
                    }
                },
                Change::RemoveParagraph { .. }
                | Change::RemoveRun { .. }
                | Change::RemoveRunKeepingBoundaries { .. }
                | Change::EditGrid {
                    edit: GridEdit::Remove,
                    ..
                } => removal = true,
                _ => {},
            }
        }
        if !removal && targets.names.is_empty() && targets.moved.is_empty() {
            return Ok(());
        }
        // Most decks have no internal references. Only inspect candidate
        // attributes when the part can actually contain one.
        if !self.xml.contains(":href")
            && !self.xml.contains("target")
            && !self.xml.contains("idref")
            && !self.xml.contains(":begin")
            && !self.xml.contains(":end")
            && (targets.pages.is_empty() || !self.xml.contains(":settings"))
            && (!removal || !(self.xml.contains("-shape") || self.xml.contains(":targetElement")))
        {
            return Ok(());
        }
        let mut deleted = Vec::new();
        if removal {
            for (range, fragment) in &self.edits {
                if !matches!(fragment, Fragment::Delete) {
                    continue;
                }
                deleted.push(range.clone());
                let raw = &self.xml[range.clone()];
                if raw.contains(":id") {
                    ids(raw, &mut targets.ids, true)?;
                }
            }
            // A promoted merged cell keeps the identity of its old anchor.
            if !targets.ids.is_empty() {
                for (_, fragment) in &self.edits {
                    if matches!(fragment, Fragment::Markup(_) | Fragment::Retagged(_))
                        && fragment.bytes(self.xml).contains(":id")
                    {
                        ids(fragment.bytes(self.xml), &mut targets.ids, false)?;
                    }
                }
            }
        }
        if targets.names.is_empty() && targets.ids.is_empty() && targets.moved.is_empty() {
            return Ok(());
        }
        // A slide takes precedence over an identically named drawing
        // when resolving a fragment link. IDs still bind connectors.
        for name in self.scene.pages.iter().filter_map(|page| page.name()) {
            if !targets.pages.contains_key(name) {
                targets.names.remove(name);
                if targets.ids.contains(name) {
                    targets.names.insert(name, Some(name));
                }
            }
        }
        deleted.sort_unstable_by_key(|r| r.start);
        self.retarget(&targets, &deleted, out)
    }

    fn retarget(
        &mut self,
        targets: &Targets<'_>,
        deleted: &[Range<usize>],
        out: &mut Vec<&'static str>,
    ) -> Result<()> {
        let mut reader = Reader::from_str(self.xml);
        let mut scope = Bindings::default();
        let mut stack: Vec<Open> = Vec::new();
        let mut removed = deleted.iter().peekable();
        let mut selected = None;
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader.read_event().map_err(|e| invalid(e.to_string()))?;
            let end = reader.buffer_position() as usize;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::End(tag) => {
                    if let Some(open) = stack.pop() {
                        // An animation group without effects is invalid:
                        // PowerPoint then drops every effect of the slide.
                        let hollow = open.dropped
                            && !open.kept
                            && matches!(tag.local_name().as_ref(), b"par" | b"seq" | b"iterate")
                            && animation(&scope, tag.name());
                        if hollow {
                            if !open.sounds.is_empty() {
                                notice(out, "Removed the sound attached to the deleted ODP effect");
                                for sound in open.sounds {
                                    self.push(sound, Fragment::Delete);
                                }
                            }
                            // Remove just the wrapper tags. Producer comments
                            // between the deleted effects keep their bytes.
                            self.push(open.opening, Fragment::Delete);
                            self.push(start..end, Fragment::Delete);
                        } else if open.unwrap {
                            self.push(start..end, Fragment::Delete);
                        }
                        scope.0.truncate(open.mark);
                        if let Some(parent) = stack.last_mut() {
                            parent.dropped |= hollow;
                            parent.kept |= !hollow;
                        }
                    }
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let range = start..end;
            let raw = &self.xml[range.clone()];
            let mark = scope.enter(raw);
            while removed.peek().is_some_and(|r| r.end <= start) {
                removed.next();
            }
            if tag.local_name().as_ref() == b"audio"
                && animation(&scope, tag.name())
                && let Some(group) = stack.last_mut()
                && group.parallel
            {
                // Audio belongs to its parallel effect. It may precede the
                // target, so decide whether to keep it at the group's end.
                if !empty {
                    reader
                        .read_to_end(tag.name())
                        .map_err(|e| invalid(e.to_string()))?;
                }
                group.sounds.push(start..reader.buffer_position() as usize);
                scope.0.truncate(mark);
                continue;
            }
            let mut unwrap = false;
            let mut drop_element = false;
            if !removed.peek().is_some_and(|r| r.contains(&start))
                && (raw.contains(":href")
                    || raw.contains("target")
                    || raw.contains("idref")
                    || raw.contains(":begin")
                    || raw.contains(":end")
                    || !targets.pages.is_empty()
                        && (raw.contains(":settings")
                            || raw.contains(":pages")
                            || raw.contains(":start-page"))
                    || !targets.ids.is_empty()
                        && (raw.contains("-shape") || raw.contains(":targetElement")))
            {
                let qname = tag.name();
                let qname =
                    std::str::from_utf8(qname.as_ref()).map_err(|e| invalid(e.to_string()))?;
                let attr = |uri, local| {
                    scope
                        .attribute(raw, uri, local)
                        .map(|(key, text)| (key, parts::unescape(text.as_bytes())))
                };
                // Producers can add reference attributes outside the modeled
                // vocabulary. Leave those targets in place rather than guess
                // whether deleting the attribute or its owner is safe.
                for (key, value) in parts::raw_attributes(&raw.as_bytes()[1..]) {
                    let key = std::str::from_utf8(key).map_err(|e| invalid(e.to_string()))?;
                    if scope.matches(key, SMILNS, "targetElement") {
                        continue;
                    }
                    let local = key.rsplit(':').next().unwrap_or(key);
                    let timing = matches!(local, "begin" | "end");
                    if timing || local.contains("target") || local.contains("idref") {
                        let value = parts::unescape(value);
                        for token in value.split([' ', ',', ';']) {
                            let token = token.trim_start_matches('#');
                            let target = if timing {
                                token.split('.').next().unwrap_or(token)
                            } else {
                                token
                            };
                            if targets.ids.contains(target) || targets.names.contains_key(target) {
                                let reason = "unlink the unrecognized ODP target reference before changing its owner";
                                return Err(
                                    if targets.names.get(target).is_some_and(Option::is_some) {
                                        rename_refusal(reason)
                                    } else {
                                        unsupported(reason)
                                    },
                                );
                            }
                        }
                    }
                }
                if raw.contains('#')
                    && let Some((key, href)) = attr(XLINKNS, "href")
                    && let Some(target) = href.strip_prefix('#')
                    && let Some(next) = targets
                        .names
                        .get(target)
                        .copied()
                        .or_else(|| targets.ids.contains(target).then_some(None))
                {
                    if let Some(next) = next {
                        if next != target {
                            self.tag(&range, key.to_owned(), Some(format!("#{next}")));
                        }
                    } else {
                        if scope.matches(qname, TEXTNS, "a") || scope.matches(qname, DRAWNS, "a") {
                            if raw.contains("xmlns") && !empty {
                                return Err(unsupported(
                                    "the removed target has a link with local namespaces; unlink it first",
                                ));
                            }
                            unwrap = true;
                        } else if scope.matches(qname, PRESENTATIONNS, "event-listener") {
                            drop_element = true;
                        } else {
                            return Err(unsupported(
                                "unlink the reference to the ODP target before removing it",
                            ));
                        }
                        notice(
                            out,
                            "Removed the link to the deleted ODP target and kept the linked content",
                        );
                    }
                }
                if let Some((key, old)) = attr(PRESENTATIONNS, "start-page")
                    && let Some(next) = targets.pages.get(old.as_str())
                {
                    self.tag(&range, key.to_owned(), next.map(str::to_owned));
                    if next.is_none() {
                        notice(out, "Cleared the deleted ODP start page");
                    }
                }
                if let Some((key, name)) = attr(PRESENTATIONNS, "show") {
                    selected = Some((range.clone(), key, name));
                }
                if let Some((key, pages)) = attr(PRESENTATIONNS, "pages")
                    && pages
                        .split(',')
                        .any(|p| targets.pages.contains_key(p.trim()))
                {
                    let mut names = Vec::new();
                    for name in pages.split(',') {
                        match targets.pages.get(name.trim()) {
                            Some(Some(next)) if next.contains(',') => {
                                return Err(rename_refusal(
                                    "a custom show cannot use a slide name containing a comma",
                                ));
                            },
                            Some(Some(next)) => names.push(*next),
                            Some(None) => {},
                            None => names.push(name),
                        }
                    }
                    if names.is_empty() {
                        notice(
                            out,
                            "Removed the empty custom show after deleting its last slide",
                        );
                        drop_element = true;
                        if let Some((tag, k, active)) = &selected
                            && attr(PRESENTATIONNS, "name").is_some_and(|(_, v)| &v == active)
                        {
                            self.tag(tag, (*k).to_owned(), None);
                        }
                    } else {
                        if names.len() < pages.split(',').count() {
                            notice(out, "Removed the deleted slide from its ODP custom show");
                        }
                        self.tag(&range, key.to_owned(), Some(names.join(",")));
                    }
                }
                if !targets.ids.is_empty() {
                    for (end, site) in [
                        ("start-shape", "start-glue-point"),
                        ("end-shape", "end-glue-point"),
                    ] {
                        if let Some((key, id)) = attr(DRAWNS, end)
                            && targets.ids.contains(&id)
                        {
                            self.tag(&range, key.to_owned(), None);
                            if let Some((key, _)) = attr(DRAWNS, site) {
                                self.tag(&range, key.to_owned(), None);
                            }
                            notice(out, "Detached the ODP connector from its deleted endpoint");
                        }
                    }
                }
                if raw.contains(":targetElement")
                    && let Some((_, id)) = attr(SMILNS, "targetElement")
                    && (targets.ids.contains(&id) || targets.moved.contains(&id))
                {
                    if !animation(&scope, tag.name()) {
                        return Err(unsupported(
                            "remove the timing reference to this target first",
                        ));
                    }
                    drop_element = true;
                    notice(
                        out,
                        if targets.moved.contains(&id) {
                            "Removed the ODP animation whose target moved to another slide"
                        } else {
                            "Removed the ODP animation of the deleted target"
                        },
                    );
                }
            }
            if drop_element {
                if !empty {
                    reader
                        .read_to_end(tag.name())
                        .map_err(|e| invalid(e.to_string()))?;
                }
                self.push(start..reader.buffer_position() as usize, Fragment::Delete);
            } else if unwrap {
                self.push(range, Fragment::Delete);
            }
            if empty || drop_element {
                scope.0.truncate(mark);
                if let Some(parent) = stack.last_mut() {
                    parent.dropped |= drop_element;
                    parent.kept |= !drop_element;
                }
            } else {
                stack.push(Open {
                    mark,
                    unwrap,
                    opening: start..end,
                    dropped: false,
                    kept: false,
                    parallel: tag.local_name().as_ref() == b"par" && animation(&scope, tag.name()),
                    sounds: Vec::new(),
                });
            }
        }
        Ok(())
    }
}

fn animation(scope: &Bindings<'_>, name: quick_xml::name::QName<'_>) -> bool {
    let prefix = name.prefix().map_or(b"".as_slice(), |p| p.into_inner());
    std::str::from_utf8(prefix).is_ok_and(|p| scope.uri(p) == Some(ANIMNS))
}

fn ids(raw: &str, ids: &mut std::collections::HashSet<String>, add: bool) -> Result<()> {
    let mut reader = Reader::from_str(raw);
    loop {
        match reader.read_event().map_err(|e| invalid(e.to_string()))? {
            Event::Start(t) | Event::Empty(t) => {
                for (key, value) in parts::raw_attributes(&t) {
                    if key.ends_with(b":id") {
                        let id = parts::unescape(value);
                        if add {
                            ids.insert(id);
                        } else {
                            ids.remove(&id);
                        }
                    }
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}
