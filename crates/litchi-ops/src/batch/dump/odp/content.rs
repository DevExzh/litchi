//! Slide content independent of the original drawing and grouping commands.
use super::super::{BatchItem, Command, trial};
use super::{ElementKind, Node, Out, Props, put, warn};
use crate::format::odp::{
    Item, Kind,
    write::{comment_too_long, placeholder, replay_text},
};
use crate::transaction::SemanticLimits;
use litchi_odp::{annotation::Position, scene::Page};

#[derive(Default)]
pub(super) struct Content {
    pub(super) items: Vec<BatchItem<'static>>,
    pub(super) inherited: bool,
    pub(super) extended: bool,
    pub(super) retry: bool,
    /// Stand-ins for pictures, to weigh the commands before loading any.
    pub(super) only_sizes: bool,
    pub(super) pictures: bool,
    pub(super) skip_wrappers: bool,
    pub(super) skip_inherited: bool,
    pub(super) labels: Vec<BatchItem<'static>>,
    notes: Vec<BatchItem<'static>>,
    paragraphs: Vec<BatchItem<'static>>,
    runs: Vec<BatchItem<'static>>,
    // Each paragraph cleared by a set needs all its replacement runs.
    replacements: Vec<(usize, std::ops::Range<usize>)>,
    format_start: usize,
    comments: Option<Vec<litchi_odp::annotation::Info>>,
    comment: usize,
}

impl Content {
    pub(super) fn labels(
        &mut self,
        path: &str,
        kind: &str,
        ordinal: usize,
        object: &litchi_odp::scene::Object,
    ) -> bool {
        let mut props = Props::new();
        let available = object.editable_labels();
        for ((key, value), safe) in [
            ("title", object.title()),
            ("description", object.description()),
        ]
        .into_iter()
        .zip(available)
        {
            if safe
                && !(kind == "picture" && key == "description")
                && let Some(text) = value
            {
                put(&mut props, key, text.to_owned().into());
            }
        }
        if !props.is_empty() {
            let mut set = BatchItem::new("set");
            set.path = Some(format!("{path}/{kind}[{ordinal}]").into());
            set.props = Some(props);
            self.labels.push(set);
        }
        available == [true; 2]
    }

    pub(super) fn role(&mut self, path: &str, ordinal: usize, class: &str) -> bool {
        let Some(role) = placeholder(class) else {
            return false;
        };
        let mut props = Props::new();
        put(&mut props, "placeholderType", role.into());
        let mut set = BatchItem::new("set");
        set.path = Some(format!("{path}/shape[{ordinal}]").into());
        set.props = Some(props);
        self.items.push(set);
        true
    }

    pub(super) fn page(
        &mut self,
        out: &mut Out,
        root: &Node<'_>,
        page: &Page,
        index: usize,
        path: &str,
        transitions: bool,
    ) {
        let start = out.items.len();
        let file = root.file();
        let mut props = Props::new();
        if let Some(layout) = page.layout() {
            if litchi_odp::layout::Layout::new(layout).is_ok() {
                put(&mut props, "layout", layout.to_owned().into());
            } else {
                warn(out, "layout", path);
            }
        }
        if transitions && page.style_name().is_some() {
            let transition = file.automatic_styles().ok().and_then(|styles| {
                root.scene()
                    .page_settings(file.content_xml().ok()?, styles, page)
                    .transition
            });
            match transition {
                Some(effect) if effect != "none" => put(&mut props, "transition", effect.into()),
                None => warn(out, "transition", path),
                _ => {},
            }
        }
        out.set(path, props);
        if page.has_comments() {
            self.comments(out, root, index, path);
        }
        self.items.extend(out.items.drain(start..));
        if page.notes().is_some() {
            self.notes(out, root, index, path);
        }
    }

    fn comments(&mut self, out: &mut Out, root: &Node<'_>, index: usize, path: &str) {
        let list = self.comments.get_or_insert_with(|| {
            let file = root.file();
            file.content_xml()
                .ok()
                .and_then(|xml| {
                    root.scene()
                        .comments(xml, &file.odf_options().xml_limits_value())
                        .ok()
                })
                .unwrap_or_default()
        });
        let mut skipped = false;
        let mut date_lost = false;
        let mut details = [false; 3];
        let mut found = false;
        while let Some(info) = list.get(self.comment) {
            let page = match info.anchor.position() {
                Position::Page { index } => *index,
                Position::Shape { page_index, .. } => *page_index,
                _ => {
                    self.comment += 1;
                    continue;
                },
            };
            if page > index {
                break;
            }
            self.comment += 1;
            if page != index {
                continue;
            }
            found = true;
            for (lost, present) in details.iter_mut().zip(info.review_details()) {
                *lost |= present;
            }
            let Some(author) = info.author().filter(|a| !a.is_empty()) else {
                skipped = true;
                continue;
            };
            let text = info.body_text();
            let initials = info.initials();
            // An unpublishable comment must not cost later slides or notes
            // their place in the replay. Each body line is a separate paragraph.
            if comment_too_long(
                &text,
                &author,
                initials.as_deref().unwrap_or_default(),
                litchi_odf_common::GeneratedXmlLimits::default().max_token_bytes(),
            ) {
                skipped = true;
                continue;
            }
            let mut props = Props::new();
            put(&mut props, "author", author.into());
            put(&mut props, "text", text.into());
            if let Some(initials) = initials {
                put(&mut props, "initials", initials.into());
            }
            if let Some(date) = info.date() {
                if litchi_core::metadata::Timestamp::parse_exact(&date).is_some() {
                    put(&mut props, "date", date.into());
                } else {
                    date_lost = true;
                }
            }
            for key in ["x", "y"] {
                if let Some(length) = info
                    .coordinate(key)
                    .and_then(|v| crate::value::Length::parse(v).ok())
                {
                    put(&mut props, key, crate::PropValue::Length(length));
                }
            }
            out.add(path, ElementKind::Comment, props);
        }
        if skipped || !found {
            warn(out, "comments", path);
        }
        for (lost, label) in details.into_iter().zip([
            "comment resolved state",
            "comment reply links",
            "comment text formatting",
        ]) {
            if lost {
                warn(out, label, path);
            }
        }
        if date_lost {
            warn(out, "comment dates", path);
        }
    }

    fn notes(&mut self, out: &mut Out, root: &Node<'_>, index: usize, path: &str) {
        let notes = root.child(Item::Slide(index), "slide", Some(index)).child(
            Item::Notes(index),
            "notes",
            None,
        );
        let Some(owner) = notes.own_story() else {
            return;
        };
        let Some(story) = root.scene().story(&owner) else {
            return;
        };
        let inherited =
            root.scene().object(&owner.object).is_some_and(|frame| {
                frame.style_name().is_some() || frame.text_style_name().is_some()
            }) || root
                .file()
                .automatic_styles()
                .ok()
                .zip(root.file().common_styles().ok())
                .is_some_and(|(styles, common)| {
                    ["graphic", "paragraph"]
                        .iter()
                        .any(|family| styles.resolve(common, family, None).size().is_some())
                });
        let mut losses = [false; 3];
        let text = story.text();
        let empty = text.is_empty();
        if !empty {
            let mut props = Props::new();
            put(&mut props, "text", text.into());
            out.add(path, ElementKind::Notes, props);
            self.notes.push(out.items.pop().expect("added note"));
        }
        let mut offset = 0;
        let mut lost = false;
        for (i, p) in story.paragraphs().iter().enumerate() {
            let position = i + offset + 1;
            offset += p.text().matches('\n').count();
            let mut styled = inherited || p.style_name().is_some();
            let mut linked = false;
            losses[0] |= p.level() != 0;
            losses[2] |= p.has_fields();
            for run in p.runs() {
                if run.kind() == litchi_odp::scene::RunKind::Link {
                    linked = true;
                    losses[1] |= link(run).is_none();
                }
                styled |= run.style_name().is_some() || run.link_text_style_name().is_some();
            }
            if empty || !styled && !linked {
                continue;
            }
            let first = out.items.len();
            let para = notes.child(Item::Paragraph(owner.clone(), i), "paragraph", Some(i));
            let target = format!("{path}/notes/paragraph[{position}]");
            let result = formatted(out, &para, p, &owner, i, &target);
            if result.is_err() {
                lost |= styled;
                losses[1] |= linked;
                out.items.truncate(first);
            } else {
                let mut edits = out.items.drain(first..);
                if let Some(set) = edits.next() {
                    let count = edits
                        .as_slice()
                        .iter()
                        .take_while(|item| item.kind.as_deref() == Some("run"))
                        .count();
                    if count != 0 {
                        let start = self.runs.len();
                        self.replacements
                            .push((self.paragraphs.len(), start..start + count));
                    }
                    self.paragraphs.push(set);
                    self.runs.extend(edits);
                }
            }
        }
        for (lost, label) in losses.into_iter().zip([
            "speaker note lists and bullets",
            "speaker note links",
            "speaker note fields",
        ]) {
            if lost {
                warn(out, label, path);
            }
        }
        if lost {
            warn(out, "speaker note formatting", path);
        }
    }

    // Publish the complete text before replacing any paragraph with
    // formatted runs. Each pass addresses nodes created by the previous one.
    pub(super) fn finish(&mut self) {
        self.items.append(&mut self.notes);
        self.format_start = self.items.len();
        let runs = self.format_start + self.paragraphs.len();
        for (clear, range) in &mut self.replacements {
            *clear += self.items.len();
            range.start += runs;
            range.end += runs;
        }
        self.items.append(&mut self.paragraphs);
        self.items.append(&mut self.runs);
    }

    // On a large projection, try both the drawings and the additions in
    // the same replay. A cut into the drawings invalidates the projection.
    pub(super) fn settle(
        mut self,
        out: &mut Out,
        weigh: trial::Weigh<'_>,
        header: usize,
        near: bool,
    ) -> bool {
        // Label edits have the lowest priority. Leave the inherited
        // drawing and speaker note budgets unchanged.
        self.items.append(&mut self.labels);
        if self.items.is_empty() && !near {
            return true;
        }
        let required = out.items.len();
        let drawings_only = self.items.is_empty();
        let mut ranks = vec![0; header];
        out.items.extend(self.items);
        ranks.extend(1..=(out.items.len() - header) as u32);
        let limits = SemanticLimits::default();
        let near =
            near && drawings_only || super::replay::bound(&out.items) > limits.max_snapshot_bytes();
        let mut lost = [false; 8];
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            weigh,
            &mut |_, rank, item| {
                if rank as usize <= required - header {
                    return;
                }
                match item.kind.as_deref() {
                    Some("comment") => lost[0] = true,
                    Some("notes") => lost[1] = true,
                    Some("hyperlink") => lost[5] = true,
                    Some("run") => lost[6] = true,
                    _ if item
                        .path
                        .as_deref()
                        .is_some_and(|path| path.contains("/notes/")) =>
                    {
                        lost[6] = true
                    },
                    _ => {
                        if let Some(props) = item.props {
                            for (key, _) in props.iter() {
                                lost[match key.as_str() {
                                    "layout" => 2,
                                    "transition" => 3,
                                    "title" | "description" => 7,
                                    _ => 4,
                                }] = true;
                            }
                        }
                    },
                }
            },
        );
        // Only the last paragraph can have a partial run list. Discard
        // that fragment and its clear, leaving the original note text.
        // Links follow their runs and may be omitted independently.
        let kept = out.items.len().saturating_sub(required);
        let complete = self
            .replacements
            .partition_point(|(_, runs)| runs.end <= kept);
        let mut incomplete = self.replacements[complete..].iter().peekable();
        if let Some((clear, runs)) = incomplete.peek()
            && *clear < kept
        {
            out.items.truncate(required + runs.start);
            let mut index = 0;
            out.items.retain(|_| {
                let remove = incomplete
                    .next_if(|(at, _)| required + at == index)
                    .is_some();
                index += 1;
                !remove
            });
            // Plain text can cost more than a partial replacement. Recheck
            // only when retaining earlier formatting could approach a limit.
            let plain = required + self.format_start;
            if out.items.len() > plain
                && near
                && super::replay::bound(&out.items) > limits.max_snapshot_bytes()
            {
                ranks.truncate(out.items.len());
                ranks.fill(0);
                if !trial::settle_with(
                    out.format,
                    &mut out.items,
                    &mut ranks,
                    true,
                    true,
                    weigh,
                    &mut |_, _, _| {},
                ) {
                    out.items.truncate(plain);
                }
            }
        }
        for (skip, name) in lost.into_iter().zip([
            "comments",
            "speaker notes",
            "layout",
            "transition",
            "placeholder roles",
            "speaker note links",
            "speaker note formatting",
            "shape titles and descriptions",
        ]) {
            if skip {
                warn(out, &format!("{name} beyond replay limits"), "/");
            }
        }
        out.items.len() >= required
    }
}

fn link(run: &litchi_odp::scene::Run) -> Option<&str> {
    run.href().filter(|url| {
        !url.eq_ignore_ascii_case("none")
            && !run.text().is_empty()
            && crate::format::odp::check_url(url).is_ok()
    })
}

fn formatted(
    out: &mut Out,
    para: &Node<'_>,
    p: &litchi_odp::scene::Paragraph,
    owner: &litchi_odp::scene::StoryRef,
    i: usize,
    path: &str,
) -> super::Result<()> {
    let paragraph = crate::node::Node::Odp(para.clone());
    let mut props = out.props(&paragraph, ElementKind::Paragraph, Command::Set, &[])?;
    // The paragraph shortcut writes all scripts. Keep Latin font
    // assignments on the runs, including an inherited font on plain text.
    let latin = props.get(crate::Key::wire("font")).is_some();
    if latin {
        props.retain(&mut |key, _| key != "font");
    }
    if p.text().contains(['\r', '\n']) {
        return Err(crate::Error::new(
            crate::Code::UnsupportedProperty,
            "line break in speaker notes",
        ));
    }
    let runs = p.runs();
    replay_text(para.file(), Kind::Paragraph, &props)?;
    if !latin
        && !runs.iter().any(|r| {
            r.style_name().is_some() || r.link_text_style_name().is_some() || link(r).is_some()
        })
    {
        out.set(path, props);
        return Ok(());
    }
    // A collapsible space between spans appears in the paragraph's text
    // even when neither run owns it. Attach it to the following span.
    let mut remaining = p.text();
    let mut tail = Vec::new();
    for (r, run) in runs.iter().enumerate() {
        let node = para.child(Item::Run(owner.clone(), i, r), "run", Some(r));
        let mut style = out.props(
            &crate::node::Node::Odp(node),
            ElementKind::Run,
            Command::Add,
            &["font", "superscript", "subscript", "kern"],
        )?;
        let text = run.text();
        let mut end = text.len();
        if !remaining.starts_with(text) && remaining.starts_with(' ') {
            end += 1;
        }
        let Some(prefix) = remaining.get(..end).filter(|s| s.ends_with(text)) else {
            break;
        };
        remaining = &remaining[end..];
        put(&mut style, "text", prefix.to_owned().into());
        replay_text(para.file(), Kind::Run, &style)?;
        tail.push(style);
    }
    if !remaining.is_empty() || tail.len() != runs.len() {
        return Err(crate::Error::new(
            crate::Code::UnsupportedProperty,
            "unmodeled speaker notes run",
        ));
    }
    put(&mut props, "text", "".into());
    out.set(path, props);
    for run in tail {
        out.add(path, ElementKind::Run, run);
    }
    // Wrapping a span can split its whitespace controls into separate runs.
    // Link from the end so that earlier ordinals stay valid.
    for (r, run) in runs.iter().enumerate().rev() {
        if let Some(url) = link(run) {
            let mut props = Props::new();
            put(&mut props, "link", url.to_owned().into());
            out.add(
                &format!("{path}/run[{}]", r + 1),
                ElementKind::Hyperlink,
                props,
            );
        }
    }
    Ok(())
}
