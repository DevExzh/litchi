//! Collect only the parts referenced by the selected Word blocks.
use std::collections::{HashMap, HashSet, VecDeque};

use super::{
    Docx, DocxOwner, Event, LIMIT, PARTS, PackURI, Props, Result, STANDARD, image_type, invalid,
};
use crate::{BatchItem, Key};
use base64::Engine;
use litchi_docx::BlockKind;
use litchi_opc::PreparedTopology;

mod moves;

/// Keep the original set of anchors if a larger import would displace it.
/// If their parts are damaged, blocks without parts can still travel together.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(crate) enum Selection {
    #[default]
    All,
    /// Include the ordinary tables too when their cell commands cannot fit.
    Tables,
    /// Include numbered paragraphs that would interrupt append groups.
    Report,
    /// Keep style-dependent tables free of the table writer's direct borders.
    Styled,
    Anchors,
    Independent,
    None,
}

impl Selection {
    pub(super) fn styled(self) -> bool {
        matches!(self, Self::Styled | Self::Report)
    }
}

#[derive(Default)]
pub(crate) struct Stories {
    moves: moves::Moves,
    pub(crate) selection: Selection,
    pub(crate) settings: Props<'static>,
    pub(crate) headers: bool,
    pub(crate) notes: [bool; 3],
    positions: VecDeque<usize>,
    placed: Vec<usize>,
    /// The source positions of `placed`, in ascending order.
    taken: Vec<usize>,
    pub(super) props: Props<'static>,
    bytes: usize,
    media: Vec<(PackURI, String, String)>,
    references: HashSet<String>,
    assigned: HashMap<String, usize>,
    resources: Vec<String>,
}

fn unit(kind: BlockKind) -> &'static str {
    match kind {
        BlockKind::Paragraph => "p",
        BlockKind::Table => "tbl",
        BlockKind::SectionProperties => "section",
        _ => "block",
    }
}

impl Stories {
    /// Only the blocks with an anchor travel with the stories. Positions
    /// count the paragraphs and tables the regular commands will create.
    pub(crate) fn read(
        doc: &Docx,
        number: &mut dyn FnMut(u32) -> i64,
        losses: &mut Losses,
        selection: Selection,
    ) -> Result<Option<Box<Self>>> {
        let mut stories = Self::collect(doc, number, losses, selection)?;
        if selection.styled()
            && let Some(stories) = &mut stories
        {
            if let Some(styles) = super::super::parts::styles(doc)? {
                stories.xml("styles".into(), styles.xml(), number)?;
            } else {
                stories.push("styles".into(), "absent".into())?;
            }
            if let Some(theme) = doc.theme_xml()? {
                stories.xml("theme".into(), &theme, number)?;
            } else {
                stories.push("theme".into(), "absent".into())?;
            }
            if super::super::parts::source_or(doc, |p| p.settings_xml(), |p| p.settings_xml())?
                .is_none()
            {
                stories.push("settings".into(), "absent".into())?;
            }
        }
        // The dump numbers the blocks later, in the same order. Everything
        // else is final, and what replay would refuse stays out before the
        // ordinary commands are written.
        if let Some(stories) = &mut stories {
            stories.preferences(doc, losses, selection)?;
            super::admission::check(
                &stories.props,
                None,
                &super::part("document.xml")?,
                None,
                false,
            )?;
        }
        Ok(stories)
    }

    fn collect(
        doc: &Docx,
        number: &mut dyn FnMut(u32) -> i64,
        losses: &mut Losses,
        selection: Selection,
    ) -> Result<Option<Box<Self>>> {
        use super::super::{nav, parts};
        let mut stories = Box::<Self>::default();
        let enabled = selection != Selection::None;
        let tables = matches!(
            selection,
            Selection::Tables | Selection::Report | Selection::Styled
        );
        let mut index = 1;
        let mut selected = Vec::new();
        let mut has_anchors = false;
        let body = nav::load_body(doc)?;
        for block in body.iter() {
            let section = block.kind() == BlockKind::SectionProperties;
            let xml = block.xml_bytes();
            let unit = unit(block.kind());
            let ordinal = block.ordinal().get() + 1;
            let before = losses.kinds[CHART.trailing_zeros() as usize].0;
            let mut flags = anchors(xml, losses, unit, ordinal);
            let chart = flags & CHART != 0;
            if chart {
                let n = losses.kinds[CHART.trailing_zeros() as usize].0 - before;
                losses.charts.push((n, unit, ordinal));
            }
            let skip = flags & OTHER != 0;
            let extra = flags & EXTRA;
            flags &= !(OTHER | EXTRA);
            if section && !stories.headers && flags & HEADER == 0 {
                flags = 0;
            }
            if enabled && flags == 0 && !section && holds_canvas(&block, skip)? {
                flags = DRAWING;
            }
            let present = flags | extra;
            let independent = present & !LOCAL == 0 && present != 0 && !section;
            losses.independent |= independent;
            let selected_block = match selection {
                // The chart writer needs the original paragraph address.
                // Do not hide it by importing an otherwise ordinary block.
                Selection::Tables | Selection::Report | Selection::Styled
                    if chart && present == 0 =>
                {
                    losses.chart_table |= selection.styled() && unit == "tbl";
                    false
                },
                Selection::All => present != 0,
                Selection::Tables | Selection::Report | Selection::Styled => {
                    present != 0
                        || block.kind() == BlockKind::Table
                        || section && selection.styled()
                        || selection == Selection::Report
                            && block.kind() == BlockKind::Paragraph
                            && memchr::memmem::find(xml, b"numPr").is_some()
                },
                Selection::Anchors => flags != 0,
                Selection::Independent => independent,
                Selection::None => false,
            } && (section
                || matches!(
                    block.kind(),
                    BlockKind::Paragraph
                        | BlockKind::Table
                        | BlockKind::ContentControl
                        | BlockKind::Unknown
                ));
            if !selected_block {
                losses.omit(present & LOCAL, unit, ordinal);
            }
            if selected_block {
                losses.additional |= flags == 0;
                has_anchors |= flags != 0;
                let layout = flags & (SECTION | HEADER) != 0;
                for (n, flag) in [FOOTNOTE, ENDNOTE, COMMENT].into_iter().enumerate() {
                    stories.notes[n] |= flags & flag != 0;
                }
                let key = if section {
                    "section".to_owned()
                } else {
                    format!("block/{index}")
                };
                stories.headers |= layout;
                // The compact alternative must carry every table and all
                // the original blocks, or the caller keeps the old plan.
                let optional = if flags == 0 && !tables { extra } else { 0 };
                selected.push((block, key, skip, optional));
            } else if !matches!(block.kind(), BlockKind::Paragraph | BlockKind::Table) {
                continue;
            }
            index += 1;
        }
        // Use the original history check when no additional block joined
        // the anchors. A separate import never includes the parts.
        stories.selection = match selection {
            Selection::All if !losses.additional => Selection::Anchors,
            Selection::All | Selection::Tables | Selection::Report | Selection::Styled
                if !has_anchors =>
            {
                Selection::Independent
            },
            Selection::Tables | Selection::Report | Selection::Styled => Selection::All,
            _ => selection,
        };
        if !selected.is_empty()
            && losses.kinds[DRAWING.trailing_zeros() as usize].0 != 0
            && over_budget(doc, &selected)
        {
            return Err(invalid());
        }
        for (block, key, skip, optional) in selected {
            let omit = |losses: &mut Losses| {
                losses.omit(optional, unit(block.kind()), block.ordinal().get() + 1);
            };
            if block.xml_bytes().len() > LIMIT - stories.bytes {
                if optional == 0 {
                    return Err(invalid());
                }
                omit(losses);
                continue;
            }
            let standalone = block.compact_xml()?;
            let mut xml = standalone.as_slice();
            let stripped;
            if skip {
                stripped = without_charts(xml)?;
                xml = &stripped;
            }
            if optional == 0 {
                stories.xml(key, xml, number)?;
            } else if !stories.extra(key, xml, number)? {
                omit(losses);
                continue;
            }
            stories.positions.push_back(block.position().get());
        }
        stories.finish_moves(losses, &body);
        if stories.props.is_empty() {
            return Ok(None);
        }
        if !stories.headers && !stories.notes.contains(&true) && stories.resources.is_empty() {
            return Ok(Some(stories));
        }
        if stories.references.len() > super::MAX_PARTS {
            return Err(invalid());
        }
        let parts_count = stories.references.len();
        let topology = match doc.owner() {
            DocxOwner::Source(p) => Some(p.document_topology()?),
            DocxOwner::Eager(_) => None,
        };
        stories.attachments(doc, topology.as_ref(), "body", None)?;
        for (index, story) in parts::stories(doc)?.iter().enumerate() {
            let entry = story.part();
            let id = entry.relationship_id();
            if !stories.references.remove(id) {
                continue;
            }
            let kind = if entry.role() == litchi_docx::header_footer::Role::Header {
                "header"
            } else {
                "footer"
            };
            let name = PackURI::new(entry.name().to_owned()).map_err(|_| invalid())?;
            let owner = stories.replay_id(id);
            let xml = parts::story_xml(doc, index)?;
            let key = format!("{kind}/{owner}");
            stories.xml(key, &xml, number)?;
            stories.attachments(doc, topology.as_ref(), &owner, Some(&name))?;
        }
        if stories.notes.contains(&true) {
            use litchi_docx::document::substitute::StoryKind as Kind;
            // Relationship storage is unordered. A fixed order also makes
            // the names assigned to shared media stable across dumps.
            let parts = parts::source_or(doc, |p| p.story_parts(), |p| p.story_parts())?;
            for (i, kind) in [Kind::Footnotes, Kind::Endnotes, Kind::Comments]
                .into_iter()
                .enumerate()
            {
                if !stories.notes[i] {
                    continue;
                }
                let mut matches = parts.iter().filter(|p| p.kind() == kind);
                let part = matches.next().ok_or_else(invalid)?;
                if matches.next().is_some() {
                    return Err(invalid());
                }
                let kind = PARTS[i + 2].0;
                let xml = parts::source_or(
                    doc,
                    |p| p.part_xml(part.name()),
                    |p| p.part_xml(part.name()),
                )?
                .ok_or_else(invalid)?;
                let key = format!("{kind}/{kind}");
                stories.xml(key, &xml, number)?;
                let name = PackURI::new(part.name().to_owned()).map_err(|_| invalid())?;
                stories.attachments(doc, topology.as_ref(), kind, Some(&name))?;
            }
        }
        if !stories.references.is_empty()
            || parts_count + stories.notes.iter().filter(|n| **n).count() + stories.media.len()
                > super::MAX_PARTS
        {
            return Err(invalid());
        }
        // Reserve every distinct payload before inflating the first one.
        // A group too large to replay must not load the skipped pictures.
        for (target, key, mut data) in std::mem::take(&mut stories.media) {
            let path = target.as_str();
            let bytes = parts::source_or(doc, |p| p.part_xml(path), |p| p.part_xml(path))?
                .ok_or_else(invalid)?;
            STANDARD.encode_string(&*bytes, &mut data);
            stories.props.push(Key::wire(key), data);
        }
        if stories.headers
            && stories.props.iter().any(|(k, v)| {
                k.as_str().starts_with("header/")
                    && v.as_text()
                        .is_some_and(|xml| xml.contains("PowerPlusWaterMarkObject"))
            })
            && let Ok(Some((props, false))) = doc.dump_watermark()
            && let Some(text) = props.get(Key::wire("text")).and_then(|p| p.as_text())
        {
            let attr = format!(r#" string="{}""#, quick_xml::escape::escape(text));
            let mut changed = false;
            stories.props.retain(&mut |key, value| {
                if key.starts_with("header/")
                    && let Some(xml) = value.as_text()
                    && xml.contains("PowerPlusWaterMarkObject")
                    && xml.matches(" string=").count() == 1
                    && xml.contains(&attr)
                {
                    *value = xml.replacen(&attr, super::LABEL, 1).into();
                    changed = true;
                }
                true
            });
            if changed {
                stories.props.push(Key::wire("text"), text.to_owned());
            }
        }
        Ok(Some(stories))
    }

    // Assign by first use in the body, independently of the original
    // spelling and of the order of relationships in the package.
    fn replay_id(&mut self, id: &str) -> String {
        let next = self.assigned.len() + 1;
        let n = self.assigned.entry(id.to_owned()).or_insert(next);
        format!("story{n}")
    }

    #[inline(never)]
    pub(super) fn push(&mut self, key: String, value: String) -> Result<()> {
        self.bytes += key.len() + value.len();
        if self.bytes > LIMIT {
            return Err(invalid());
        }
        self.props.push(Key::wire(key), value);
        Ok(())
    }

    fn attachments(
        &mut self,
        doc: &Docx,
        graph: Option<&PreparedTopology>,
        owner: &str,
        name: Option<&PackURI>,
    ) -> Result<()> {
        if self.resources.is_empty() {
            return Ok(());
        }
        let part;
        let rels = if let Some(graph) = graph {
            part = match name {
                Some(name) => graph.part(name)?,
                None => graph.main_document_part()?,
            };
            part.rels()
        } else if let DocxOwner::Eager(p) = doc.owner() {
            let opc = p.opc_package();
            match name {
                Some(name) => opc.get_part(name)?.rels(),
                None => opc.main_document_part()?.rels(),
            }
        } else {
            return Err(invalid());
        };
        let mut seen = HashSet::new();
        let resources = std::mem::take(&mut self.resources);
        for id in &resources {
            if !seen.insert(id.as_str()) {
                continue;
            }
            let rel = rels.get(id).ok_or_else(invalid)?;
            let assigned;
            let id = if owner == "body" {
                assigned = self.replay_id(id);
                assigned.as_str()
            } else {
                rel.r_id()
            };
            if rel.is_external() {
                if rel.reltype().ends_with("/hyperlink") && !rel.target_ref().is_empty() {
                    self.push(format!("link/{owner}/{id}"), rel.target_ref().to_owned())?;
                    continue;
                }
                return Err(invalid());
            }
            let kind = match rel.reltype().rsplit('/').next() {
                Some("image") => "image",
                Some("package") => "package",
                Some("oleObject") => "ole",
                _ => return Err(invalid()),
            };
            let target = rel.target_partname()?;
            let path = target.as_str();
            let key =
                if let Some((_, key, _)) = self.media.iter().find(|(uri, _, _)| *uri == target) {
                    key.clone()
                } else {
                    let ext = path
                        .rsplit('.')
                        .next()
                        .ok_or_else(invalid)?
                        .to_ascii_lowercase();
                    let dir = if kind == "image" {
                        image_type(&ext).ok_or_else(invalid)?;
                        "media"
                    } else {
                        if !super::ObjectContent::accepts_extension(&ext) {
                            return Err(invalid());
                        }
                        "embeddings"
                    };
                    let key = format!("{dir}/{}.{ext}", self.media.len() + 1);
                    if self.media.len() >= super::MAX_PARTS {
                        return Err(invalid());
                    }
                    let prepared;
                    let (ct, size) = if let Some(graph) = graph {
                        prepared = graph.part(&target)?;
                        (
                            prepared.content_type(),
                            prepared.declared_uncompressed_size()?,
                        )
                    } else if let DocxOwner::Eager(p) = doc.owner() {
                        let part = p.opc_package().get_part(&target)?;
                        (part.content_type(), part.blob().len() as u64)
                    } else {
                        return Err(invalid());
                    };
                    if size > LIMIT as u64 {
                        return Err(invalid());
                    }
                    let data = if kind == "image" {
                        if image_type(&ext) != Some(ct) {
                            return Err(invalid());
                        }
                        String::new()
                    } else {
                        if !super::ObjectContent::accepts_content_type(ct) {
                            return Err(invalid());
                        }
                        format!("data:{ct};base64,")
                    };
                    self.bytes += key.len() + data.len() + (size as usize).div_ceil(3) * 4;
                    if self.bytes > LIMIT {
                        return Err(invalid());
                    }
                    self.media.push((target, key.clone(), data));
                    key
                };
            self.push(format!("{kind}/{owner}/{id}"), key)?;
        }
        Ok(())
    }

    pub(super) fn reference(&mut self, id: &str, header: bool, main: bool) -> Option<String> {
        if header {
            self.references.insert(id.to_owned());
        } else {
            self.resources.push(id.to_owned());
        }
        main.then(|| self.replay_id(id))
    }

    /// Stage an extra block in isolation so a rejection cannot reserve
    /// list numbers, references or move IDs. Reuse the checked XML when
    /// there is nothing to resolve against the other blocks.
    fn extra(
        &mut self,
        key: String,
        xml: &[u8],
        number: &mut dyn FnMut(u32) -> i64,
    ) -> Result<bool> {
        let Ok(text) = std::str::from_utf8(xml) else {
            return Ok(false);
        };
        let mut alone = Self::default();
        let mut numbered = false;
        let Some(value) = super::admission::capture(&key, text, &mut alone, &mut |n| {
            numbered = true;
            i64::from(n)
        }) else {
            return Ok(false);
        };
        if value.len() + key.len() > LIMIT - self.bytes {
            return Ok(false);
        }
        if !numbered
            && alone.references.is_empty()
            && alone.resources.is_empty()
            && alone.moves.is_empty()
        {
            self.push(key, value)?;
        } else {
            self.xml(key, xml, number)?;
        }
        Ok(true)
    }

    fn xml(&mut self, key: String, bytes: &[u8], number: &mut dyn FnMut(u32) -> i64) -> Result<()> {
        if bytes.len() > LIMIT {
            return Err(invalid());
        }
        let xml = std::str::from_utf8(bytes).map_err(|_| invalid())?;
        let value = super::admission::capture(&key, xml, self, number).ok_or_else(invalid)?;
        self.push(key, value)
    }

    /// Count only blocks the ordinary commands actually wrote. A standalone
    /// range marker between two blocks need not have a node of its own.
    pub(crate) fn take(&mut self, position: usize, written: usize) -> bool {
        while let Some(next) = self.positions.pop_front_if(|next| *next <= position) {
            self.placed.push(written + self.placed.len() + 1);
            self.taken.push(next);
            if next == position {
                return true;
            }
        }
        false
    }

    /// Whether the block at this source position travels unchanged.
    pub(crate) fn holds(&self, position: usize) -> bool {
        self.taken.binary_search(&position).is_ok()
    }

    /// The bytes of all keys and values, with the payloads encoded.
    pub(crate) fn bytes(&self) -> usize {
        self.bytes
    }

    pub(crate) fn operations(&self) -> usize {
        1 + usize::from(!self.settings.is_empty())
    }

    pub(crate) fn related_table(&self) -> bool {
        self.props.iter().any(|(key, value)| {
            PARTS.iter().any(|p| key.as_str().starts_with(p.0))
                && value.as_text().is_some_and(|xml| xml.contains("tbl"))
        })
    }

    pub(crate) fn has_styles(&self) -> bool {
        self.props.get(Key::wire("styles")).is_some()
    }

    pub(crate) fn descriptor() -> BatchItem<'static> {
        let mut item = BatchItem::new("import");
        item.path = Some("/".into());
        item.kind = Some("wordStories".into());
        item
    }

    pub(crate) fn item(self) -> BatchItem<'static> {
        let mut item = Self::descriptor();
        let mut places = self.placed.into_iter();
        item.props = Some(
            self.props
                .into_iter()
                .map(|(mut key, value)| {
                    if key.as_str().starts_with("block/")
                        && let Some(n) = places.next()
                    {
                        key = Key::wire(format!("block/{n}"));
                    }
                    (key, value)
                })
                .collect(),
        );
        item
    }
}

const SECTION: u16 = 1;
const HEADER: u16 = 2;
const FOOTNOTE: u16 = 4;
const ENDNOTE: u16 = 8;
const COMMENT: u16 = 16;
const DRAWING: u16 = 32;
const OBJECT: u16 = 64;
const FIELD: u16 = 128;
const BOOKMARK: u16 = 256;
const CONTROL: u16 = 512;
const LINK: u16 = 1024;
const CHART: u16 = 2048;
const DIAGRAM: u16 = 4096;
const SMART_TAG: u16 = 8192;
const REVISION: u16 = 16384;
const COMPLEX_TABLE: u16 = 32768;
const EXTRA: u16 = SMART_TAG | REVISION | COMPLEX_TABLE;
const LOCAL: u16 = EXTRA | FIELD | BOOKMARK;
const OTHER: u16 = CHART | DIAGRAM;

/// Test the local names of start tags only. Ordinary paragraphs need
/// neither a second XML parse nor a lookup in the relationship graph.
fn anchors(xml: &[u8], losses: &mut Losses, unit: &'static str, index: usize) -> u16 {
    let mut flags = 0;
    let (mut columns, mut cells) = (0usize, 0usize);
    for at in memchr::memchr_iter(b'<', xml) {
        let tag = &xml[at + 1..];
        if matches!(tag.first(), Some(b'/' | b'!' | b'?')) {
            continue;
        }
        let tag = tag.strip_prefix(b"w:").unwrap_or(tag);
        let end = tag
            .iter()
            .position(|c| matches!(c, b'<' | b'>' | b'/') || c.is_ascii_whitespace())
            .unwrap_or(tag.len());
        let name = tag[..end].rsplit(|c| *c == b':').next().unwrap_or_default();
        let flag = match name {
            b"p" | b"r" | b"t" | b"pPr" | b"rPr" => 0,
            b"sectPr" => SECTION,
            b"headerReference" | b"footerReference" => HEADER,
            b"footnoteReference" => FOOTNOTE,
            b"endnoteReference" => ENDNOTE,
            b"commentRangeStart" | b"commentRangeEnd" | b"commentReference" => COMMENT,
            b"OLEObject" => OBJECT | DRAWING,
            b"txbxContent" | b"wsp" | b"shape" | b"blip" | b"imagedata" => DRAWING,
            b"fldChar" | b"fldSimple" | b"instrText" | b"ffData" => FIELD,
            b"bookmarkStart" | b"bookmarkEnd" => BOOKMARK,
            b"sdt" => CONTROL,
            b"hyperlink" => LINK,
            b"chart" => CHART,
            b"relIds" => DIAGRAM,
            b"smartTag" => SMART_TAG,
            b"tbl" if unit == "tbl" && at != 0 => COMPLEX_TABLE,
            b"gridCol" => {
                columns += 1;
                continue;
            },
            b"tr" => {
                cells = 0;
                continue;
            },
            b"tc" => {
                cells += 1;
                continue;
            },
            // A span on or past the last grid column has no following
            // column to cover. Keep the ordinary cell commands there.
            b"gridSpan" if unit == "tbl" && cells < columns => COMPLEX_TABLE,
            b"ins"
            | b"del"
            | b"delText"
            | b"delInstrText"
            | b"moveFrom"
            | b"moveTo"
            | b"moveFromRangeStart"
            | b"moveFromRangeEnd"
            | b"moveToRangeStart"
            | b"moveToRangeEnd"
            | b"rPrChange"
            | b"pPrChange"
            | b"sectPrChange"
            | b"tblPrChange"
            | b"tblPrExChange"
            | b"tblGridChange"
            | b"trPrChange"
            | b"tcPrChange"
            | b"cellIns"
            | b"cellDel"
            | b"cellMerge"
            | b"numberingChange" => REVISION,
            _ => 0,
        };
        let repeated = flag & EXTRA != 0 && flags & flag != 0;
        flags |= flag;
        if flag != 0
            && !repeated
            && !matches!(
                name,
                b"commentRangeStart"
                    | b"commentRangeEnd"
                    | b"bookmarkEnd"
                    | b"instrText"
                    | b"ffData"
                    | b"sectPr"
            )
            // A complex field is one from its beginning to its end.
            && (name != b"fldChar" || begins(&xml[at..]))
        {
            let kind = if flag & OBJECT != 0 { OBJECT } else { flag };
            count(
                &mut losses.kinds[kind.trailing_zeros() as usize],
                unit,
                index,
            );
        }
    }
    flags
}

/// Whether the `w:fldChar` at the start of `xml` begins a field.
fn begins(xml: &[u8]) -> bool {
    const KIND: &[u8] = b" w:fldCharType=\"";
    let end = memchr::memchr(b'>', xml).unwrap_or(xml.len());
    if let Some(at) = memchr::memmem::find(&xml[..end], KIND) {
        let value = &xml[at + KIND.len()..];
        if let Some(end) = memchr::memchr2(b'"', b'&', value)
            && value[end] == b'"'
        {
            return &value[..end] == b"begin";
        }
    }
    // Another spelling of the attribute, or a reference in its value.
    let mut reader = quick_xml::Reader::from_reader(xml);
    let Ok(Event::Start(tag) | Event::Empty(tag)) = reader.read_event() else {
        return false;
    };
    tag.attributes().flatten().any(|attribute| {
        attribute.key.local_name().as_ref() == b"fldCharType"
            && std::str::from_utf8(&attribute.value).is_ok_and(|kind| {
                quick_xml::escape::unescape(kind).is_ok_and(|kind| kind == "begin")
            })
    })
}

/// Whether the block has a drawing canvas and can travel with the stories
/// because of it. The ordinary commands would take more of the replay limits
/// than the block itself. One that the stories do not admit must not keep the
/// others from travelling.
fn holds_canvas(block: &litchi_docx::document::IndexedBlock, skip: bool) -> Result<bool> {
    if !super::canvas::may_hold(block.xml_bytes()) {
        return Ok(false);
    }
    let mut xml = std::borrow::Cow::Borrowed(&*block.compact_xml()?);
    if skip {
        xml = without_charts(&xml)?.into();
    }
    if super::canvas::find(&xml).is_none_or(|(n, _)| n == 0) {
        return Ok(false);
    }
    // The import also needs literal namespace declarations.
    let source = super::part("document.xml")?;
    if litchi_opc::validate_source_xml_bytes(&source, &xml, Default::default()).is_err() {
        return Ok(false);
    }
    let mut alone = Stories::default();
    let admitted = std::str::from_utf8(&xml).is_ok_and(|xml| {
        super::admission::capture("block/1", xml, &mut alone, &mut |n| n.into()).is_some()
    });
    Ok(admitted && alone.resources.is_empty() && alone.references.is_empty())
}

// Counts refer to source paths, independent of body insertions and of
// whether an individual relationship or payload can be read.
#[derive(Default)]
pub(crate) struct Losses {
    pub(super) mode: bool,
    chart_table: bool,
    pub(crate) charts: Vec<(usize, &'static str, usize)>,
    kinds: [(usize, &'static str, usize); 16],
    pub(crate) additional: bool,
    pub(crate) independent: bool,
    omitted: [(usize, &'static str, usize); 16],
}

fn count(row: &mut (usize, &'static str, usize), unit: &'static str, index: usize) {
    if row.0 == 0 {
        row.1 = unit;
        row.2 = index;
    }
    row.0 += 1;
}

impl Losses {
    fn omit(&mut self, mut flags: u16, unit: &'static str, index: usize) {
        while flags != 0 {
            count(
                &mut self.omitted[flags.trailing_zeros() as usize],
                unit,
                index,
            );
            flags &= flags - 1;
        }
    }

    /// Whether references to footnotes and endnotes were counted.
    pub(crate) fn notes(&self) -> [bool; 2] {
        [FOOTNOTE, ENDNOTE].map(|flag| self.kinds[flag.trailing_zeros() as usize].0 != 0)
    }

    pub(crate) fn report(
        &mut self,
        doc: &Docx,
        kept: Option<&Stories>,
        warn: &mut dyn FnMut(String),
    ) {
        if self.chart_table {
            warn("dump used ordinary table commands to keep DOCX charts. Direct borders may override table style borders".into());
        }
        if self.mode {
            warn("dump skipped an unsupported Word compatibility mode".into());
        }
        for (flag, name) in [
            (HEADER, "headers and footers"),
            (FOOTNOTE, "footnotes"),
            (ENDNOTE, "endnotes"),
            (COMMENT, "comments"),
            (OBJECT, "embedded objects"),
            (DRAWING, "pictures and drawings"),
            (CONTROL, "inline content controls"),
            (BOOKMARK, "bookmarks"),
            (LINK, "hyperlinks"),
            (FIELD, "fields"),
            (DIAGRAM, "SmartArt diagrams"),
            (SMART_TAG, "blocks with smart tags"),
            (REVISION, "blocks with tracked changes"),
            (COMPLEX_TABLE, "tables with nested tables or column spans"),
        ] {
            let bit = flag.trailing_zeros() as usize;
            let (n, unit, index) = match kept {
                Some(_) if flag & LOCAL != 0 => self.omitted[bit],
                Some(s) if s.selection != Selection::Independent && flag & OTHER == 0 => continue,
                _ => self.kinds[bit],
            };
            if n != 0 {
                warn(format!(
                    "dump skipped {n} DOCX {name} starting at /body/{unit}[{index}]"
                ));
            }
        }
        // Word stores a drawing canvas as an alternative, mostly beside VML
        // that takes its place, and the blocks hold only what was chosen. So
        // the file is compared with what the stories take along in the end.
        if let Ok(xml) = main_xml(doc) {
            let taken = kept.map_or(Some(0), |kept| {
                let blocks = kept.props.iter();
                blocks
                    .filter(|(key, _)| key.as_str().starts_with("block/"))
                    .filter_map(|(_, xml)| xml.as_text())
                    .map(|xml| Some(super::canvas::find(xml.as_bytes())?.0))
                    .sum::<Option<usize>>()
            });
            match (super::canvas::find(&xml), taken) {
                (Some((n, place)), Some(taken)) if n > taken => {
                    // Which one is missing would need a comparison of its own.
                    let start = place.filter(|_| taken == 0);
                    let start = start.map_or_else(String::new, |(unit, index)| {
                        format!(" starting at /body/{unit}[{index}]")
                    });
                    let n = n - taken;
                    warn(format!("dump skipped {n} DOCX drawing canvases{start}"));
                },
                (Some(_), Some(_)) => {},
                _ => warn("dump may have skipped DOCX drawing canvases in damaged markup".into()),
            }
        }
        use super::super::parts;
        use litchi_docx::document::substitute::StoryKind;
        if let Ok(parts) = parts::source_or(doc, |p| p.story_parts(), |p| p.story_parts()) {
            for part in parts {
                let i = match part.kind() {
                    StoryKind::Footnotes => 0,
                    StoryKind::Endnotes => 1,
                    _ => continue,
                };
                if kept.is_some_and(|s| s.notes[i]) {
                    continue;
                }
                let path = part.name();
                if let Ok(Some(xml)) =
                    parts::source_or(doc, |p| p.part_xml(path), |p| p.part_xml(path))
                {
                    let n = memchr::memmem::find_iter(&xml, b"continuationNotice").count();
                    if n != 0 {
                        let kind = PARTS[i + 2].0;
                        warn(format!(
                            "dump skipped {n} DOCX continuation notices at /{kind}"
                        ));
                    }
                }
            }
        }
    }
}

fn main_xml(doc: &Docx) -> Result<std::sync::Arc<Vec<u8>>> {
    match doc.owner() {
        DocxOwner::Source(p) => {
            let graph = p.document_topology()?;
            let main = graph.main_document_part()?;
            let name = main.partname();
            p.part_xml(name.as_str())?.ok_or_else(invalid)
        },
        DocxOwner::Eager(p) => Ok(p.opc_package().main_document_part()?.blob_arc()),
    }
}

/// Charts and SmartArt have their own related graphs. Omit the drawing
/// alone so neighbouring text, bookmarks and notes still have an owner.
fn without_charts(xml: &[u8]) -> Result<Vec<u8>> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut copied = 0;
    let mut kept = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(|_| invalid())? {
            Event::Start(tag) if tag.local_name().as_ref() == b"drawing" => {
                reader.read_to_end(tag.name()).map_err(|_| invalid())?;
                let end = reader.buffer_position() as usize;
                if anchors(&xml[start..end], &mut Losses::default(), "p", 0) & OTHER != 0 {
                    kept.extend_from_slice(&xml[copied..start]);
                    copied = end;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    kept.extend_from_slice(&xml[copied..]);
    Ok(kept)
}

// A large photo album can exceed the encoded budget on media alone.
// Use the retained directory and distinct targets before constructing
// standalone XML or preparing a package edit. Other spellings and story
// attachments still go through the exact budget in attachments().
fn over_budget(
    doc: &Docx,
    selected: &[(litchi_docx::document::IndexedBlock, String, bool, u16)],
) -> bool {
    let DocxOwner::Source(package) = doc.owner() else {
        return false;
    };
    let Ok(source) = package.source_backed_package() else {
        return false;
    };
    let Ok(main) = source.main_document_part() else {
        return false;
    };
    let mut targets = HashSet::new();
    let mut bytes = 0;
    for (block, _, _, _) in selected {
        let xml = block.xml_bytes();
        for at in memchr::memmem::find_iter(xml, b" r:embed=\"") {
            let value = &xml[at + 10..];
            let Some(end) = memchr::memchr(b'"', value) else {
                continue;
            };
            let Ok(id) = std::str::from_utf8(&value[..end]) else {
                continue;
            };
            let Some(rel) = main.rels().get(id) else {
                continue;
            };
            if let Ok(target) = rel.target_partname()
                && targets.insert(target.clone())
                && let Ok(size) = source
                    .part(&target)
                    .and_then(|p| p.declared_uncompressed_size())
            {
                bytes += size.div_ceil(3) * 4;
                if bytes > LIMIT as u64 {
                    return true;
                }
            }
        }
    }
    false
}
