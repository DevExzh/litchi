//! Playback of an audio or video picture: its media node in the timing tree
//! (`p:video`, `p:audio`), the main-sequence command that starts it and the
//! trim of its PowerPoint 2010 media element.
mod copy;
use super::super::picture::unqualified_attribute;
use super::index::{Edits, Index, Issue, Plan, number};
use super::tags;
use super::{Edit, Playback, has_timing, read, targets};
use crate::animations::{self, Limits, Sequence, Trigger, unsupported};
use crate::media_parts::{Kind, Trim};
use crate::opened::xml;
use crate::time::Offset;
use crate::{Error, Result};
pub(super) use copy::playback as copy_playback;
use std::collections::{BTreeMap, BTreeSet, btree_map};
use std::ops::Range;

/// The volume of a media node without `vol`, in thousandths of a percent.
const DEFAULT_VOLUME: u32 = 50_000;
/// The volume PowerPoint gives a new clip.
const NEW_VOLUME: u32 = 80_000;
const ROOT: &str = r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"#;

/// How a slide plays an audio or video picture.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct MediaPlayback {
    /// Volume in thousandths of a percent, for a picture with a media node.
    pub volume: Option<u32>,
    /// Whether the main sequence starts the clip without a click.
    pub auto_play: bool,
    /// Whether the clip repeats until it is stopped.
    pub repeat: bool,
}

impl MediaPlayback {
    /// The playback of the picture `shape` of the slide `xml`. A timing tree
    /// this crate cannot edit counts as none.
    #[must_use]
    pub fn read(xml: &[u8], shape: u32) -> Self {
        Self::read_slide(xml).remove(&shape).unwrap_or_default()
    }

    /// The playback of the pictures of the slide `xml` that its timing tree
    /// mentions, by shape identifier. Every other picture has the default.
    pub(crate) fn read_slide(xml: &[u8]) -> BTreeMap<u32, Self> {
        let find = |name: &[u8]| memchr::memmem::find(xml, name);
        if find(b"cMediaNode").is_none() && find(b"playFrom").is_none() {
            return BTreeMap::new();
        }
        const END: &[u8] = b"</p:timing>";
        let Some(timing) = find(b"<p:timing")
            .zip(memchr::memmem::rfind(xml, END))
            .and_then(|(start, end)| xml.get(start..end + END.len()))
        else {
            return BTreeMap::new();
        };
        Index::read(timing).map_or_else(|_| BTreeMap::new(), |ix| ix.playbacks())
    }
}

/// Changes to the playback of an audio or video picture. An absent field
/// leaves the setting alone.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct MediaPlaybackChange {
    /// Volume in thousandths of a percent, at most 100,000.
    pub volume: Option<u32>,
    /// Whether the main sequence starts the clip without a click.
    pub auto_play: Option<bool>,
    /// Whether the clip repeats until it is stopped.
    pub repeat: Option<bool>,
    /// Time to skip at the start of the clip. Zero removes the trim.
    pub trim_start: Option<Offset>,
    /// Time to skip at the end of the clip. Zero removes the trim.
    pub trim_end: Option<Offset>,
}

fn refused(key: &'static str, reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        key,
        reason,
    )
}

impl Index<'_> {
    fn within(&self, i: usize) -> Range<usize> {
        i + 1..self.tag(i).next
    }

    /// The shapes the element `i` refers to.
    fn shapes(&self, i: usize) -> impl Iterator<Item = u32> + '_ {
        self.within(i)
            .filter(|&j| self.tag(j).name == b"p:spTgt")
            .filter_map(|j| number(self.attr(j, b"spid")?).ok())
    }

    fn is_media(&self, i: usize) -> bool {
        matches!(self.tag(i).name, b"p:video" | b"p:audio")
    }

    /// The `p:cMediaNode` of `shape` and its time node.
    fn media_node(&self, shape: u32) -> Option<(usize, usize)> {
        let mut media = self.media.iter().copied();
        let i = media.find(|&i| self.shapes(i).any(|id| id == shape))?;
        let node = self.child(i, b"p:cMediaNode").ok()?;
        Some((node, self.child(node, b"p:cTn").ok()?))
    }

    /// The one shape the effect `i` of the main sequence starts to play, and
    /// whether it does so without a click.
    fn started(&self, i: usize) -> Option<(u32, bool)> {
        let t = self.tag(i);
        let names: [&[u8]; 2] = [b"presetClass", b"nodeType"];
        let [class, node] = tags::values(&self.xml[t.lo..t.head], names);
        if class != Some(b"mediacall") || !self.in_main(i) {
            return None;
        }
        let plays = self.within(i).any(|j| {
            self.tag(j).name == b"p:cmd"
                && self
                    .attr(j, b"cmd")
                    .is_some_and(|cmd| cmd.starts_with(b"playFrom"))
        });
        let mut shapes = self.shapes(i).filter(|_| plays);
        let shape = shapes.next().filter(|_| shapes.next().is_none())?;
        Some((shape, node != Some(b"clickEffect")))
    }

    /// The positions among the effects of the main-sequence commands that
    /// start `shape`, and whether each does so without a click.
    fn starts(&self, shape: u32) -> Vec<(usize, bool)> {
        self.effects
            .iter()
            .enumerate()
            .filter_map(|(at, &i)| self.started(i).map(|(id, alone)| (at, id, alone)))
            .filter(|&(_, id, _)| id == shape)
            .map(|(at, _, alone)| (at, alone))
            .collect()
    }

    fn volume(&self, node: usize) -> Option<u32> {
        let Some(text) = self.attr(node, b"vol") else {
            return Some(DEFAULT_VOLUME);
        };
        match text.strip_suffix(b"%") {
            Some(percent) => number(percent).ok()?.checked_mul(1000),
            None => number(text).ok(),
        }
    }

    /// The playback of every shape with a media node or a command that
    /// starts it, in one pass.
    fn playbacks(&self) -> BTreeMap<u32, MediaPlayback> {
        let mut all = BTreeMap::new();
        for &i in &self.media {
            let node = self.child(i, b"p:cMediaNode").ok();
            let node = node.and_then(|node| Some((node, self.child(node, b"p:cTn").ok()?)));
            for shape in self.shapes(i) {
                // The first media node of a shape plays it.
                if let btree_map::Entry::Vacant(entry) = all.entry(shape) {
                    entry.insert(MediaPlayback {
                        volume: node.and_then(|(node, _)| self.volume(node)),
                        auto_play: false,
                        repeat: node.is_some_and(|(_, time)| {
                            self.attr(time, b"repeatCount") == Some(b"indefinite")
                        }),
                    });
                }
            }
        }
        for &i in &self.effects {
            if let Some((shape, true)) = self.started(i) {
                all.entry(shape).or_default().auto_play = true;
            }
        }
        all
    }

    fn finish(&self, edits: Edits, limit: usize) -> Plan<Vec<u8>> {
        self.write(edits, &vec![false; self.tags.len()], limit)
    }

    /// Add `value` to the time nodes of the slide.
    fn append_root(&self, value: String, first: bool, limit: usize) -> Plan<Vec<u8>> {
        let mut edits = Edits::new();
        match self.child(self.root, b"p:childTnLst") {
            Ok(list) if first && self.children(list).next().is_some() => {
                let at = self.tag(list).head;
                edits.push((at..at, value.into_bytes()));
            },
            Ok(list) => self.append(&mut edits, list, value)?,
            Err(_) if self.root != 0 && self.children(self.root).next().is_none() => {
                let list = format!("<p:childTnLst>{value}</p:childTnLst>");
                self.append(&mut edits, self.root, list)?;
            },
            Err(issue) => return Err(issue),
        }
        self.finish(edits, limit)
    }

    /// The effect `i` with its group, to be started by `trigger`.
    fn moved(&self, i: usize, trigger: Trigger) -> Plan<String> {
        let par = self.tag(self.tag(i).parent);
        let mut edits = Edits::new();
        self.set(&mut edits, i, "nodeType", trigger.node_type().to_owned());
        let mut raw = self.xml[par.range()].to_vec();
        if let Some((range, bytes)) = edits.pop() {
            raw = spliced(&raw, range.start - par.lo..range.end - par.lo, &bytes);
        }
        String::from_utf8(raw).map_err(|_| Issue::Structure)
    }

    /// Start `shape` along with the slide, by the command `old` of the
    /// former tree when there is one. New identifiers lie above `floor`.
    fn start(
        &self,
        shape: u32,
        (old, floor): (Option<&dyn Fn(Trigger) -> Plan<String>>, u32),
        limit: usize,
    ) -> Plan<Vec<u8>> {
        let mut id = self.max_id.max(floor);
        let mut next = || {
            id = id.checked_add(1).ok_or(Issue::Structure)?;
            Ok(id)
        };
        let first = self.effects.iter().copied().find(|&i| self.in_main(i));
        let command = |trigger: Trigger, next: &mut dyn FnMut() -> Plan<u32>| match old {
            Some(old) => old(trigger),
            None => Ok(format!(
                r#"<p:par><p:cTn id="{}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="{}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{shape}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>"#,
                next()?,
                trigger.node_type(),
                next()?,
            )),
        };
        let mut edits = Edits::new();
        // A slide whose first effects start by themselves has a group that
        // begins with it.
        if let Some(first) = first
            && self.attr(first, b"nodeType") != Some(b"clickEffect")
            && self.tag(self.ancestor(first, 2)).name == b"p:childTnLst"
            && self.ancestor(first, 9) == self.main
        {
            let step = command(Trigger::WithPrevious, &mut next)?;
            self.append(&mut edits, self.ancestor(first, 2), step)?;
            return self.finish(edits, limit);
        }
        let main = match self.main {
            0 => next()?,
            main => number(self.attr(main, b"id").ok_or(Issue::Structure)?)?,
        };
        let (click, step) = (next()?, next()?);
        let command = command(Trigger::AfterPrevious, &mut next)?;
        let group = format!(
            r#"<p:par><p:cTn id="{click}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="{main}"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="{step}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{command}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"#
        );
        if self.main == 0 {
            let sequence = format!(
                r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="{main}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{group}</p:childTnLst></p:cTn>{}</p:seq>"#,
                animations::NAVIGATION
            );
            return self.append_root(sequence, true, limit);
        }
        match self.child(self.main, b"p:childTnLst") {
            Ok(list) if self.children(list).next().is_some() => {
                let at = self.tag(list).head;
                edits.push((at..at, group.into_bytes()));
            },
            Ok(list) => self.append(&mut edits, list, group)?,
            Err(_) => {
                let list = format!("<p:childTnLst>{group}</p:childTnLst>");
                self.append(&mut edits, self.main, list)?;
            },
        }
        self.finish(edits, limit)
    }

    /// Write the volume and repetition of the media node, which is made where
    /// there is none.
    fn set_node(
        &self,
        (shape, kind): (u32, Kind),
        (volume, repeat): (Option<u32>, Option<bool>),
        limit: usize,
    ) -> Plan<Vec<u8>> {
        let Some((node, time)) = self.media_node(shape) else {
            let id = self.max_id.checked_add(1).ok_or(Issue::Structure)?;
            let (name, end) = match kind {
                Kind::Video => ("video", ""),
                Kind::Audio => (
                    "audio",
                    r#"<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>"#,
                ),
            };
            let volume = volume.unwrap_or(NEW_VOLUME);
            let repeat = match repeat {
                Some(true) => r#" repeatCount="indefinite""#,
                _ => "",
            };
            let node = format!(
                r#"<p:{name}><p:cMediaNode vol="{volume}"><p:cTn id="{id}"{repeat} fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>{end}</p:cTn><p:tgtEl><p:spTgt spid="{shape}"/></p:tgtEl></p:cMediaNode></p:{name}>"#
            );
            return self.append_root(node, false, limit);
        };
        let mut edits = Edits::new();
        if let Some(volume) = volume.filter(|volume| self.volume(node) != Some(*volume)) {
            self.set_number(&mut edits, node, "vol", volume);
        }
        let current = self.attr(time, b"repeatCount") == Some(b"indefinite");
        match repeat {
            Some(true) if !current => {
                self.set(&mut edits, time, "repeatCount", "indefinite".to_owned());
            },
            Some(false) if current => {
                let tag = self.tag(time);
                let raw = &self.xml[tag.lo..tag.head];
                if let Some((_, _, whole)) = unqualified_attribute(raw, b"repeatCount") {
                    let whole = with_space(raw, whole);
                    edits.push((tag.lo + whole.start..tag.lo + whole.end, Vec::new()));
                }
            },
            _ => {},
        }
        self.finish(edits, limit)
    }

    /// The tree without the media nodes of the `removed` shapes and without
    /// the sequences that only they trigger and play.
    fn detach(&self, removed: &BTreeSet<u32>, limit: usize) -> Plan<Option<Vec<u8>>> {
        let Ok(list) = self.child(self.root, b"p:childTnLst") else {
            return Ok(None);
        };
        let mut drop = vec![false; self.tags.len()];
        let mut any = false;
        for i in self.children(list) {
            let clicked =
                self.tag(i).name == b"p:seq" && (self.main == 0 || self.tag(self.main).parent != i);
            if (self.is_media(i) || clicked)
                && self.shapes(i).next().is_some()
                && self.shapes(i).all(|id| removed.contains(&id))
            {
                drop[i] = true;
                any = true;
            }
        }
        if !any {
            return Ok(None);
        }
        self.remove_empty(&mut drop, false);
        if self.drop_timing(&mut drop) {
            return Ok(Some(Vec::new()));
        }
        self.write(Edits::new(), &drop, limit).map(Some)
    }
}

/// The attribute at `whole` of a start tag with the white space before it.
fn with_space(tag: &[u8], whole: Range<usize>) -> Range<usize> {
    let space = tag[..whole.start]
        .iter()
        .rev()
        .take_while(|byte| byte.is_ascii_whitespace())
        .count();
    whole.start - space..whole.end
}

/// `xml` without the media nodes and click sequences of the `removed` shapes,
/// and `candidate`, which has the same timing, without them as well.
pub(super) fn detach(
    xml: &[u8],
    candidate: &[u8],
    removed: &BTreeSet<u32>,
    limits: Limits,
) -> Result<Option<(Vec<u8>, Vec<u8>)>> {
    if memchr::memmem::find(xml, b"cMediaNode").is_none()
        && memchr::memmem::find(xml, b"interactiveSeq").is_none()
    {
        return Ok(None);
    }
    let (_, raw) = read(xml, limits)?;
    let next = Index::read(raw.as_bytes())
        .and_then(|ix| ix.detach(removed, limits.max_output_bytes))
        .map_err(Issue::error)?;
    let Some(next) = next else {
        return Ok(None);
    };
    Ok(Some((
        replace_timing(xml, &raw, &next)?,
        replace_timing(candidate, &raw, &next)?,
    )))
}

fn replace_timing(xml: &[u8], raw: &str, next: &[u8]) -> Result<Vec<u8>> {
    let start = crate::presentation::transition::timing_position(xml)?;
    if !xml[start..].starts_with(raw.as_bytes()) {
        return Err(unsupported());
    }
    let range = start..start + raw.len();
    Ok(xml::splice(xml, &range, range.clone(), next)?.0)
}

/// The timing tree `raw` with the changed playback of `shape`.
fn change_timing(
    raw: &str,
    old: &[Playback],
    (shape, kind): (u32, Kind),
    change: &MediaPlaybackChange,
    limit: usize,
) -> Plan<Vec<u8>> {
    let blank = matches!(raw, "" | "<p:timing/>" | "<p:timing></p:timing>");
    let raw = if blank { ROOT } else { raw };
    let ix = Index::read(raw.as_bytes())?;
    let was = ix.playbacks().remove(&shape).unwrap_or_default();
    let mut xml = raw.as_bytes().to_vec();
    if let Some(on) = change.auto_play.filter(|on| *on != was.auto_play) {
        // A clip that starts on a click moves to the start of the slide. One
        // that no longer starts by itself waits for a click on its picture.
        let gone: Vec<usize> = ix.starts(shape).iter().map(|start| start.0).collect();
        if !gone.is_empty() {
            let kept: Vec<Playback> = (old.iter().enumerate())
                .filter(|(at, _)| !gone.contains(at))
                .map(|(_, effect)| effect.clone())
                .collect();
            xml = ix.splice(old, &kept, &[], &kept, limit, true)?;
        }
        if on {
            let base = if xml.is_empty() {
                ROOT.as_bytes()
            } else {
                &xml
            };
            let moved = |trigger| ix.moved(ix.effects[gone[0]], trigger);
            let moved: Option<&dyn Fn(Trigger) -> Plan<String>> =
                (!gone.is_empty()).then_some(&moved);
            xml = Index::read(base)?.start(shape, (moved, ix.max_id), limit)?;
        }
    }
    let wanted =
        change.volume.is_some() || change.repeat == Some(true) || change.auto_play == Some(true);
    if wanted || (change.repeat.is_some() && was.volume.is_some()) {
        let base = if xml.is_empty() {
            ROOT.as_bytes()
        } else {
            &xml
        };
        xml = Index::read(base)?.set_node((shape, kind), (change.volume, change.repeat), limit)?;
    }
    Ok(xml)
}

/// The first start tag with the local name `name`, given with its colon, in
/// the `span` of `xml`.
fn tag(xml: &[u8], span: Range<usize>, name: &[u8]) -> Option<Range<usize>> {
    let at = memchr::memmem::find_iter(&xml[span.clone()], name)
        .map(|at| at + span.start)
        .find(|&at| {
            let prefix = xml[..at].iter().rposition(|b| !b.is_ascii_alphanumeric());
            prefix.is_some_and(|start| xml[start] == b'<')
                && xml
                    .get(at + name.len())
                    .is_some_and(|b| b.is_ascii_whitespace() || matches!(b, b'/' | b'>'))
        })?;
    let start = memchr::memrchr(b'<', &xml[..at])?;
    let mut quote = 0;
    let end = xml[at..].iter().position(|&byte| {
        if quote != 0 {
            if byte == quote {
                quote = 0;
            }
        } else if matches!(byte, b'"' | b'\'') {
            quote = byte;
        }
        byte == b'>' && quote == 0
    })?;
    Some(start..at + end + 1)
}

/// The slide `xml` with a changed trim of the media element in `span`.
fn change_trim(
    xml: &[u8],
    span: Range<usize>,
    old: &Trim,
    change: &MediaPlaybackChange,
) -> Result<Option<Vec<u8>>> {
    let changed = |new: &Option<Offset>, old: &Offset| new.clone().filter(|new| new != old);
    let sides = [
        ("st", "trimStart", changed(&change.trim_start, old.start())),
        ("end", "trimEnd", changed(&change.trim_end, old.end())),
    ];
    let Some(key) = sides
        .iter()
        .find(|side| side.2.is_some())
        .map(|side| side.1)
    else {
        return Ok(None);
    };
    let media = tag(xml, span, b":media");
    let empty = media
        .clone()
        .is_some_and(|media| xml[media].ends_with(b"/>"));
    let Some(media) = media else {
        return Err(refused(
            key,
            "the picture has no PowerPoint 2010 media element, which holds the trim",
        ));
    };
    let name = &xml[media.start + 1..];
    let name = &name[..name
        .iter()
        .position(|byte| byte.is_ascii_whitespace() || matches!(byte, b'>' | b'/'))
        .unwrap_or_default()];
    let prefix = &name[..name.len() - b"media".len()];
    let close = [b"</", name, b">"].concat();
    let trim = memchr::memmem::find(&xml[media.end..], &close)
        .filter(|_| !empty)
        .and_then(|len| tag(xml, media.end..media.end + len, b":trim"));
    if trim.clone().is_some_and(|trim| !xml[trim].ends_with(b"/>")) {
        return Err(refused(
            key,
            "the trim of the picture has content of its own",
        ));
    }
    let mut tag = match &trim {
        Some(trim) => xml[trim.clone()].to_vec(),
        None => [b"<", prefix, b"trim/>"].concat(),
    };
    for (attribute, _, value) in &sides {
        let Some(value) = value else { continue };
        let found = unqualified_attribute(&tag, attribute.as_bytes());
        tag = match found {
            Some((_, _, whole)) if value.is_zero() => spliced(&tag, with_space(&tag, whole), b""),
            Some((range, ..)) => spliced(&tag, range, value.as_str().as_bytes()),
            None if value.is_zero() => tag,
            None => {
                let end = tag.len() - 2;
                let new = [" ", attribute, "=\"", value.as_str(), "\""].concat();
                spliced(&tag, end..end, new.as_bytes())
            },
        };
    }
    let end = media.end;
    Ok(Some(match trim {
        Some(trim) if tag.contains(&b'=') => spliced(xml, trim, &tag),
        Some(trim) => {
            // A media element that only held the trim is empty again.
            if trim.start == end && xml[trim.end..].starts_with(&close) {
                spliced(xml, end - 1..trim.end + close.len(), b"/>")
            } else {
                spliced(xml, trim, b"")
            }
        },
        None if empty => spliced(xml, end - 2..end, &[b">", tag.as_slice(), &close].concat()),
        None => spliced(xml, end..end, &tag),
    }))
}

fn spliced(xml: &[u8], range: Range<usize>, new: &[u8]) -> Vec<u8> {
    [&xml[..range.start], new, &xml[range.end..]].concat()
}

impl Edit {
    /// Change how the slide plays an audio or video picture. Returns whether
    /// the slide changed; settings it already has change nothing.
    ///
    /// A clip that starts by itself starts along with the slide, before or
    /// together with the first effect. The other effects keep their order.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or picture, a picture without
    /// audio or video, a volume over 100 percent, a trim of a picture without
    /// the PowerPoint 2010 media element, a protected presentation, or a
    /// timing tree that cannot be edited. A failure leaves the edit unchanged.
    pub fn set_media_playback<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        change: &MediaPlaybackChange,
    ) -> Result<bool> {
        let selected = self.resolve_slide(slide.into())?;
        let key = shape.into();
        let shape_limits = self.semantic_limits().shape();
        let limits = self
            .semantic_limits()
            .animations()
            .constrained_by_source(self.working.read_limits());
        if change.volume.is_some_and(|volume| volume > 100_000) {
            return Err(super::super::invalid("a volume is at most 100 percent"));
        }
        let xml = self.working.get_part(&selected.part_name)?.blob();
        let scene = crate::shape::Scene::read(xml, shape_limits)?;
        if scene.is_rewritten() {
            return Err(refused(
                "set_media_playback",
                "media edits do not select markup-compatibility branches",
            ));
        }
        let picture = scene.shape(key)?;
        let Some((summary, id)) = crate::media_parts::summary(picture)?.zip(picture.id()) else {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "set_media_playback",
                "the selected shape is not an audio or video picture",
            ));
        };
        let span = picture.common().span()?.range(xml.len())?;
        let was = MediaPlayback::read(xml, id);
        let mut expected = was;
        expected.auto_play = change.auto_play.unwrap_or(was.auto_play);
        expected.repeat = change.repeat.unwrap_or(was.repeat);
        expected.volume = change.volume.or(was.volume).or_else(|| {
            let on = [change.auto_play, change.repeat].contains(&Some(true));
            on.then_some(NEW_VOLUME)
        });
        let old_trim = summary.trim.unwrap_or_default();
        let trimmed = change_trim(xml, span, &old_trim, change)?;
        let mut next = trimmed.as_deref().unwrap_or(xml).to_vec();
        if expected != was {
            self.refuse_protected()?;
            let (old, raw) = read(&next, limits)?;
            let timing = change_timing(
                &raw,
                &old,
                (id, summary.kind),
                change,
                limits.max_output_bytes,
            )
            .map_err(Issue::error)?;
            if next.len() - raw.len() + timing.len() > limits.max_output_bytes {
                return Err(unsupported());
            }
            next = replace_timing(&next, &raw, &timing)?;
            // The effects of everything else are the same, in their order.
            let others = |effects: Vec<Playback>| {
                effects
                    .into_iter()
                    .filter(|p| {
                        p.timing.shape_id != id || p.timing.effect.preset_class() != "mediacall"
                    })
                    .map(|mut p| {
                        p.timing.order = 0;
                        p
                    })
                    .collect::<Vec<_>>()
            };
            let parsed = if has_timing(&next) {
                targets(Sequence::parse_slide_xml(&next, limits)?)?
            } else {
                Vec::new()
            };
            if others(parsed) != others(old) || MediaPlayback::read(&next, id) != expected {
                return Err(unsupported());
            }
        } else if trimmed.is_none() {
            return Ok(false);
        }
        let staged = crate::shape::Scene::read(&next, shape_limits)?;
        let trim = crate::media_parts::summary(staged.shape(key)?)?
            .and_then(|summary| summary.trim)
            .unwrap_or_default();
        if staged.len() != scene.len()
            || trim.start() != change.trim_start.as_ref().unwrap_or(old_trim.start())
            || trim.end() != change.trim_end.as_ref().unwrap_or(old_trim.end())
        {
            return Err(super::super::invalid("the media edit did not round-trip"));
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.preserve_timing(&selected.part_name);
        Ok(true)
    }
}
