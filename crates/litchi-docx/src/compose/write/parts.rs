//! The WordprocessingML parts of a package.

use litchi_opc::constants::{content_type as ct, relationship_type as rt};

use super::body::StoryWriter;
use super::props::{self, Context};
use super::xml::{STORY_NAMESPACES, Xml};
use super::{Rels, Writer};
use crate::Result;
use crate::compose::model::{
    Block, BuiltinStyle, DocumentGrid, HeaderFooterSet, LevelAlignment, LevelSuffix, LevelText,
    LineNumberRestart, ListKind, Paragraph, Protection, Section, SectionStart,
    SectionVerticalAlign, StyleKind,
};
use crate::compose::notice::{Aspect, Cause, Place, StoryKind};
use crate::compose::vocab;
use crate::header_footer::Kind;

const W_NAMESPACE: (&str, &str) = (
    "xmlns:w",
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
);

impl Writer<'_, '_> {
    pub(super) fn write_parts(&mut self) -> Result<()> {
        let mut rels = Rels::default();
        rels.add(rt::STYLES, "styles.xml", false);
        rels.add(rt::SETTINGS, "settings.xml", false);
        let styles = self.styles_xml()?;
        self.add_part(
            "/word/styles.xml".into(),
            ct::WML_STYLES,
            styles,
            Rels::default(),
        );
        if !self.resources.font_faces.is_empty() {
            rels.add(rt::FONT_TABLE, "fontTable.xml", false);
            self.add_part(
                "/word/fontTable.xml".into(),
                ct::WML_FONT_TABLE,
                self.resources.font_faces.xml(
                    crate::font::Conformance::Transitional,
                    &crate::font::Limits::default(),
                )?,
                Rels::default(),
            );
        }
        let settings = self.settings_xml();
        self.add_part(
            "/word/settings.xml".into(),
            ct::WML_SETTINGS,
            settings,
            Rels::default(),
        );
        if !self.model.numbering.definitions.is_empty() {
            rels.add(rt::NUMBERING, "numbering.xml", false);
            let numbering = self.numbering_xml()?;
            self.add_part(
                "/word/numbering.xml".into(),
                ct::WML_NUMBERING,
                numbering,
                Rels::default(),
            );
        }
        if !self.model.footnotes.is_empty() {
            rels.add(rt::FOOTNOTES, "footnotes.xml", false);
            self.notes_part(true)?;
        }
        if !self.model.endnotes.is_empty() {
            rels.add(rt::ENDNOTES, "endnotes.xml", false);
            self.notes_part(false)?;
        }
        if !self.model.comments.is_empty() {
            rels.add(rt::COMMENTS, "comments.xml", false);
            self.comments_part()?;
        }
        let sections: Vec<String> = self
            .model
            .sections
            .iter()
            .enumerate()
            .map(|(index, section)| self.section_xml(index, section, &mut rels))
            .collect::<Result<_>>()?;
        let mut xml = Xml::document();
        xml.open("w:document", STORY_NAMESPACES);
        xml.open("w:body", &[]);
        let body = &self.model.body;
        // The section that ends after each block, other than the last.
        let last = self.model.sections.len().saturating_sub(1);
        let ends: Vec<(usize, usize)> = self
            .model
            .sections
            .iter()
            .enumerate()
            .take(last)
            .map(|(index, section)| (section.end, index))
            .collect();
        let mut empty_sections = Vec::new();
        for (end, index) in &ends {
            if *end == 0 || (*end > body.len()) {
                empty_sections.push(*index);
            }
        }
        {
            let mut story = StoryWriter {
                writer: &mut *self,
                rels: &mut rels,
                story: StoryKind::Main,
                paragraphs: 0,
            };
            for index in &empty_sections {
                if ends.iter().any(|(end, i)| i == index && *end == 0) {
                    story.paragraph(&mut xml, &Paragraph::default(), Some(&sections[*index]))?;
                }
            }
            let section_after = |block: usize| {
                ends.iter()
                    .filter(|(end, _)| *end == block + 1)
                    .map(|(_, index)| sections[*index].clone())
                    .reduce(|mut first, other| {
                        // Several sections ending at one block cannot all
                        // be stated; keep the last.
                        first.clone_from(&other);
                        first
                    })
            };
            story.blocks(&mut xml, body, &section_after)?;
            for index in &empty_sections {
                if ends.iter().any(|(end, i)| i == index && *end > body.len()) {
                    story.paragraph(&mut xml, &Paragraph::default(), Some(&sections[*index]))?;
                }
            }
        }
        if let Some(last_section) = sections.last() {
            xml.raw(last_section);
        }
        xml.close("w:body");
        xml.close("w:document");
        self.add_part(
            "/word/document.xml".into(),
            ct::WML_DOCUMENT_MAIN,
            xml.into_bytes(),
            rels,
        );
        Ok(())
    }

    fn styles_xml(&mut self) -> Result<Vec<u8>> {
        let mut xml = Xml::document();
        xml.open("w:styles", &[W_NAMESPACE]);
        xml.open("w:docDefaults", &[]);
        let model = self.model;
        let mut context = Context {
            styles: &model.styles,
            recorder: &mut *self.recorder,
            location: Place::Document,
        };
        xml.open("w:rPrDefault", &[]);
        props::run(&mut xml, &model.defaults.run, &mut context)?;
        xml.close("w:rPrDefault");
        xml.open("w:pPrDefault", &[]);
        props::paragraph(
            &mut xml,
            &model.defaults.paragraph,
            &Default::default(),
            None,
            None,
            &mut context,
        )?;
        xml.close("w:pPrDefault");
        xml.close("w:docDefaults");
        if let Some(styles) = &self.resources.latent_styles {
            let attrs = |p: crate::compose::LatentProperties, defaults: bool| {
                let mut pairs = Vec::new();
                for (name, def, v) in [
                    ("w:locked", "w:defLockedState", p.locked),
                    ("w:semiHidden", "w:defSemiHidden", p.semi_hidden),
                    (
                        "w:unhideWhenUsed",
                        "w:defUnhideWhenUsed",
                        p.unhide_when_used,
                    ),
                    ("w:qFormat", "w:defQFormat", p.quick_format),
                ] {
                    if let Some(v) = v {
                        pairs.push((if defaults { def } else { name }, u8::from(v).to_string()));
                    }
                }
                if let Some(v) = p.priority {
                    pairs.push((
                        if defaults {
                            "w:defUIPriority"
                        } else {
                            "w:uiPriority"
                        },
                        v.to_string(),
                    ));
                }
                pairs
            };
            let mut defaults = attrs(styles.defaults, true);
            defaults.push(("w:count", styles.count.to_string()));
            xml.open(
                "w:latentStyles",
                &defaults
                    .iter()
                    .map(|(k, v)| (*k, v.as_str()))
                    .collect::<Vec<_>>(),
            );
            for (name, props) in &styles.exceptions {
                let properties = attrs(*props, false);
                let mut pairs = vec![("w:name", name.as_str())];
                pairs.extend(properties.iter().map(|(k, v)| (*k, v.as_str())));
                xml.empty("w:lsdException", &pairs);
            }
            xml.close("w:latentStyles");
        }
        let mut defaults_seen = [false; 4];
        for style in &model.styles {
            let kind = match style.kind {
                StyleKind::Paragraph => "paragraph",
                StyleKind::Character => "character",
                StyleKind::Table => "table",
                StyleKind::Numbering => "numbering",
            };
            let slot = style.kind as usize;
            let mut attributes = vec![("w:type", kind), ("w:styleId", style.id.as_str())];
            if style.is_default && !defaults_seen[slot] {
                defaults_seen[slot] = true;
                attributes.push(("w:default", "1"));
            }
            if style.builtin.is_none() {
                attributes.push(("w:customStyle", "1"));
            }
            xml.open("w:style", &attributes);
            let name = match style.builtin {
                Some(BuiltinStyle::Heading(level)) => format!("heading {level}"),
                Some(BuiltinStyle::Normal) => "Normal".to_owned(),
                _ => style.name.clone(),
            };
            xml.val("w:name", &name);
            for (element, reference) in [
                ("w:basedOn", style.based_on),
                ("w:next", style.next),
                ("w:link", style.linked),
            ] {
                if let Some(other) = reference.and_then(|index| model.styles.get(index)) {
                    xml.val(element, &other.id);
                }
            }
            if style.hidden {
                xml.empty("w:hidden", &[]);
            }
            if let Some(priority) = style.priority.filter(|priority| *priority > 0) {
                xml.val("w:uiPriority", &priority.min(99).to_string());
            }
            if style.semi_hidden {
                xml.empty("w:semiHidden", &[]);
            }
            if style.unhide_when_used {
                xml.empty("w:unhideWhenUsed", &[]);
            }
            if style.quick_format {
                xml.empty("w:qFormat", &[]);
            }
            if style.locked {
                xml.empty("w:locked", &[]);
            }
            if matches!(style.kind, StyleKind::Paragraph | StyleKind::Table) {
                xml.optional("w:pPr", |xml| {
                    props::paragraph_values(xml, &style.paragraph, &mut context)
                })?;
            }
            if style.kind != StyleKind::Numbering {
                props::run(&mut xml, &style.run, &mut context)?;
            }
            if let Some(table) = &style.table {
                xml.open("w:tblPr", &[]);
                props::table_values(&mut xml, table, &mut context)?;
                xml.close("w:tblPr");
            }
            xml.close("w:style");
        }
        xml.close("w:styles");
        Ok(xml.into_bytes())
    }

    fn settings_xml(&self) -> Vec<u8> {
        let settings = &self.model.settings;
        let mut xml = Xml::document();
        xml.open("w:settings", &[W_NAMESPACE]);
        if settings.track_revisions {
            xml.empty("w:trackRevisions", &[]);
        }
        if let Some(protection) = settings.protection {
            let edit = match protection {
                Protection::ReadOnly => "readOnly",
                Protection::Comments => "comments",
                Protection::TrackedChanges => "trackedChanges",
                Protection::Forms => "forms",
            };
            xml.empty(
                "w:documentProtection",
                &[("w:edit", edit), ("w:enforcement", "1")],
            );
        }
        if let Some(stop) = settings.default_tab_stop {
            xml.val("w:defaultTabStop", &stop.to_string());
        }
        if settings.even_and_odd_headers {
            xml.empty("w:evenAndOddHeaders", &[]);
        }
        if !self.model.footnotes.is_empty() {
            xml.open("w:footnotePr", &[]);
            xml.empty("w:footnote", &[("w:id", "-1")]);
            xml.empty("w:footnote", &[("w:id", "0")]);
            xml.close("w:footnotePr");
        }
        if !self.model.endnotes.is_empty() {
            xml.open("w:endnotePr", &[]);
            xml.empty("w:endnote", &[("w:id", "-1")]);
            xml.empty("w:endnote", &[("w:id", "0")]);
            xml.close("w:endnotePr");
        }
        xml.close("w:settings");
        xml.into_bytes()
    }

    fn numbering_xml(&mut self) -> Result<Vec<u8>> {
        let model = self.model;
        let mut xml = Xml::document();
        xml.open("w:numbering", &[W_NAMESPACE]);
        for (index, definition) in model.numbering.definitions.iter().enumerate() {
            xml.open("w:abstractNum", &[("w:abstractNumId", &index.to_string())]);
            xml.val("w:nsid", &format!("{:08X}", definition.id));
            xml.val(
                "w:multiLevelType",
                match definition.kind {
                    ListKind::Single => "singleLevel",
                    ListKind::Multi => "multilevel",
                    ListKind::HybridMulti => "hybridMultilevel",
                },
            );
            if let Some(template) = definition.template {
                xml.val("w:tmpl", &format!("{template:08X}"));
            }
            if let Some(name) = &definition.name {
                xml.val("w:name", name);
            }
            for (level_index, level) in definition.levels.iter().enumerate().take(9) {
                xml.open("w:lvl", &[("w:ilvl", &level_index.to_string())]);
                xml.val("w:start", &level.start.to_string());
                let (format, exact) = vocab::number_format(level.format);
                if !exact {
                    self.recorder.degraded(
                        Aspect::Numbering,
                        Place::Document,
                        Cause::Approximated,
                    )?;
                }
                xml.val("w:numFmt", format);
                if let Some(restart) = level.restart_after {
                    xml.val("w:lvlRestart", &restart.to_string());
                }
                if let Some(style) = level.style.and_then(|style| model.styles.get(style)) {
                    xml.val("w:pStyle", &style.id);
                }
                if level.legal {
                    xml.empty("w:isLgl", &[]);
                }
                xml.val(
                    "w:suff",
                    match level.suffix {
                        LevelSuffix::Tab => "tab",
                        LevelSuffix::Space => "space",
                        LevelSuffix::Nothing => "nothing",
                    },
                );
                let mut text = String::new();
                for part in &level.text {
                    match part {
                        LevelText::Literal(literal) => text.push_str(literal),
                        LevelText::Level(number) => {
                            text.push('%');
                            text.push_str(&(u32::from(*number) + 1).to_string());
                        },
                    }
                }
                xml.val("w:lvlText", &text);
                xml.val(
                    "w:lvlJc",
                    match level.alignment {
                        LevelAlignment::Left => "left",
                        LevelAlignment::Center => "center",
                        LevelAlignment::Right => "right",
                    },
                );
                let mut context = Context {
                    styles: &model.styles,
                    recorder: &mut *self.recorder,
                    location: Place::Document,
                };
                let mut paragraph = level.paragraph.clone();
                paragraph.numbering = None;
                paragraph.style = None;
                props::paragraph(
                    &mut xml,
                    &paragraph,
                    &Default::default(),
                    None,
                    None,
                    &mut context,
                )?;
                let mut run = level.run.clone();
                run.style = None;
                props::run(&mut xml, &run, &mut context)?;
                xml.close("w:lvl");
            }
            xml.close("w:abstractNum");
        }
        for (index, instance) in model.numbering.instances.iter().enumerate() {
            xml.open("w:num", &[("w:numId", &(index + 1).to_string())]);
            xml.val("w:abstractNumId", &instance.definition.to_string());
            for (level, start) in &instance.start_overrides {
                xml.open("w:lvlOverride", &[("w:ilvl", &level.to_string())]);
                xml.val("w:startOverride", &start.to_string());
                xml.close("w:lvlOverride");
            }
            xml.close("w:num");
        }
        xml.close("w:numbering");
        Ok(xml.into_bytes())
    }

    fn notes_part(&mut self, footnotes: bool) -> Result<()> {
        let model = self.model;
        let (root, element, notes, story, name, content_type) = if footnotes {
            (
                "w:footnotes",
                "w:footnote",
                &model.footnotes,
                StoryKind::Footnote,
                "/word/footnotes.xml",
                ct::WML_FOOTNOTES,
            )
        } else {
            (
                "w:endnotes",
                "w:endnote",
                &model.endnotes,
                StoryKind::Endnote,
                "/word/endnotes.xml",
                ct::WML_ENDNOTES,
            )
        };
        let mut rels = Rels::default();
        let mut xml = Xml::document();
        xml.open(root, STORY_NAMESPACES);
        for (id, kind, mark) in [
            ("-1", "separator", "w:separator"),
            ("0", "continuationSeparator", "w:continuationSeparator"),
        ] {
            xml.open(element, &[("w:type", kind), ("w:id", id)]);
            xml.open("w:p", &[]);
            xml.open("w:pPr", &[]);
            xml.empty(
                "w:spacing",
                &[("w:after", "0"), ("w:line", "240"), ("w:lineRule", "auto")],
            );
            xml.close("w:pPr");
            xml.open("w:r", &[]);
            xml.empty(mark, &[]);
            xml.close("w:r");
            xml.close("w:p");
            xml.close(element);
        }
        let mut writer = StoryWriter {
            writer: &mut *self,
            rels: &mut rels,
            story,
            paragraphs: 0,
        };
        for (index, note) in notes.iter().enumerate() {
            xml.open(element, &[("w:id", &(index + 1).to_string())]);
            writer.story(&mut xml, &note.blocks)?;
            xml.close(element);
        }
        xml.close(root);
        self.add_part(name.into(), content_type, xml.into_bytes(), rels);
        Ok(())
    }

    fn comments_part(&mut self) -> Result<()> {
        let model = self.model;
        let mut rels = Rels::default();
        let mut xml = Xml::document();
        xml.open("w:comments", STORY_NAMESPACES);
        let mut writer = StoryWriter {
            writer: &mut *self,
            rels: &mut rels,
            story: StoryKind::Comment,
            paragraphs: 0,
        };
        for (index, comment) in model.comments.iter().enumerate() {
            let id = index.to_string();
            let date = comment.date.map(iso_date);
            let author = if comment.author.is_empty() {
                "Unknown"
            } else {
                comment.author.as_str()
            };
            let mut attributes = vec![("w:id", id.as_str()), ("w:author", author)];
            if let Some(date) = &date {
                attributes.push(("w:date", date.as_str()));
            }
            if !comment.initials.is_empty() {
                attributes.push(("w:initials", comment.initials.as_str()));
            }
            xml.open("w:comment", &attributes);
            writer.story(&mut xml, &comment.blocks)?;
            xml.close("w:comment");
        }
        xml.close("w:comments");
        self.add_part(
            "/word/comments.xml".into(),
            ct::WML_COMMENTS,
            xml.into_bytes(),
            rels,
        );
        Ok(())
    }

    /// Writes one header or footer part and returns its target.
    fn header_footer_part(
        &mut self,
        header: bool,
        blocks: &[Block],
        section: usize,
        kind: Kind,
    ) -> Result<String> {
        let (root, story, content_type, number) = if header {
            self.headers += 1;
            ("w:hdr", StoryKind::Header, ct::WML_HEADER, self.headers)
        } else {
            self.footers += 1;
            ("w:ftr", StoryKind::Footer, ct::WML_FOOTER, self.footers)
        };
        let target = format!("{}{number}.xml", if header { "header" } else { "footer" });
        let mut rels = Rels::default();
        let mut xml = Xml::document();
        xml.open(root, STORY_NAMESPACES);
        let mut writer = StoryWriter {
            writer: &mut *self,
            rels: &mut rels,
            story,
            paragraphs: 0,
        };
        writer.story(&mut xml, blocks)?;
        xml.close(root);
        let mut bytes = xml.into_bytes();
        if header && let Some(mark) = self.resources.watermark(section, kind) {
            let id = if let Some(index) = mark.image {
                self.media(index, Place::Image { index })?
                    .map(|path| rels.add(rt::IMAGE, &path, false))
            } else {
                None
            };
            if mark.shape.text.is_some() || id.is_some() {
                bytes = mark
                    .shape
                    .compose_header(&bytes, number, id.as_deref())
                    .map_err(|e| crate::Error::InvalidFormat(e.to_string()))?;
            }
        }
        self.add_part(format!("/word/{target}"), content_type, bytes, rels);
        Ok(target)
    }

    fn header_footer_references(
        &mut self,
        xml: &mut Xml,
        section: usize,
        set: &HeaderFooterSet,
        header: bool,
        rels: &mut Rels,
    ) -> Result<()> {
        let (element, reltype) = if header {
            ("w:headerReference", rt::HEADER)
        } else {
            ("w:footerReference", rt::FOOTER)
        };
        for (kind, blocks) in [
            (Kind::Primary, &set.default),
            (Kind::FirstPage, &set.first),
            (Kind::EvenPage, &set.even),
        ] {
            if let Some(blocks) = blocks {
                let target = self.header_footer_part(header, blocks, section, kind)?;
                let id = rels.add(reltype, &target, false);
                xml.empty(element, &[("w:type", kind.to_xml()), ("r:id", &id)]);
            }
        }
        Ok(())
    }

    /// The `w:sectPr` of section `index`.
    fn section_xml(&mut self, index: usize, section: &Section, rels: &mut Rels) -> Result<String> {
        let props = &section.props;
        let mut xml = Xml::fragment();
        xml.open("w:sectPr", &[]);
        self.header_footer_references(&mut xml, index, &section.headers, true, rels)?;
        self.header_footer_references(&mut xml, index, &section.footers, false, rels)?;
        let start = match props.start {
            SectionStart::Continuous => "continuous",
            SectionStart::NewColumn => "nextColumn",
            SectionStart::NewPage => "nextPage",
            SectionStart::EvenPage => "evenPage",
            SectionStart::OddPage => "oddPage",
        };
        if index > 0 || props.start != SectionStart::NewPage {
            xml.val("w:type", start);
        }
        let width = props.page_width.to_string();
        let height = props.page_height.to_string();
        let mut size = vec![("w:w", width.as_str()), ("w:h", height.as_str())];
        if props.landscape {
            size.push(("w:orient", "landscape"));
        }
        xml.empty("w:pgSz", &size);
        xml.empty(
            "w:pgMar",
            &[
                ("w:top", &props.margin_top.to_string()),
                ("w:right", &props.margin_right.to_string()),
                ("w:bottom", &props.margin_bottom.to_string()),
                ("w:left", &props.margin_left.to_string()),
                ("w:header", &props.header_distance.to_string()),
                ("w:footer", &props.footer_distance.to_string()),
                ("w:gutter", &props.gutter.to_string()),
            ],
        );
        if let Some(numbering) = props.line_numbering {
            xml.empty(
                "w:lnNumType",
                &[
                    ("w:countBy", &numbering.count_by.to_string()),
                    ("w:start", &numbering.start.saturating_sub(1).to_string()),
                    ("w:distance", &numbering.distance.to_string()),
                    (
                        "w:restart",
                        match numbering.restart {
                            LineNumberRestart::EachPage => "newPage",
                            LineNumberRestart::EachSection => "newSection",
                            LineNumberRestart::Continuous => "continuous",
                        },
                    ),
                ],
            );
        }
        if props.page_number_start.is_some() || props.page_number_format.is_some() {
            let mut attributes = Vec::new();
            let format = props.page_number_format.map(vocab::number_format);
            if let Some((format, _)) = format {
                attributes.push(("w:fmt", format));
            }
            let start = props.page_number_start.map(|start| start.to_string());
            if let Some(start) = &start {
                attributes.push(("w:start", start.as_str()));
            }
            xml.empty("w:pgNumType", &attributes);
        }
        let columns = &props.columns;
        if columns.count > 1 || columns.separator {
            let count = columns.count.to_string();
            let space = columns.space.to_string();
            let mut attributes = vec![("w:num", count.as_str()), ("w:space", space.as_str())];
            if columns.separator {
                attributes.push(("w:sep", "1"));
            }
            if columns.explicit.is_empty() {
                xml.empty("w:cols", &attributes);
            } else {
                attributes.push(("w:equalWidth", "0"));
                xml.open("w:cols", &attributes);
                for (width, space) in &columns.explicit {
                    xml.empty(
                        "w:col",
                        &[("w:w", &width.to_string()), ("w:space", &space.to_string())],
                    );
                }
                xml.close("w:cols");
            }
        } else {
            xml.empty("w:cols", &[("w:space", &columns.space.to_string())]);
        }
        match props.vertical_align {
            SectionVerticalAlign::Top => {},
            SectionVerticalAlign::Center => xml.val("w:vAlign", "center"),
            SectionVerticalAlign::Justify => xml.val("w:vAlign", "both"),
            SectionVerticalAlign::Bottom => xml.val("w:vAlign", "bottom"),
        }
        if props.title_page {
            xml.empty("w:titlePg", &[]);
        }
        if let Some(direction) = props.text_direction {
            xml.val("w:textDirection", props::text_direction(direction));
        }
        if props.right_to_left {
            xml.empty("w:bidi", &[]);
        }
        let grid_type = match props.document_grid {
            DocumentGrid::None => None,
            DocumentGrid::Lines => Some("lines"),
            DocumentGrid::LinesAndCharacters => Some("linesAndChars"),
            DocumentGrid::SnapToCharacters => Some("snapToChars"),
        };
        let pitch = props.line_pitch.map(|pitch| pitch.to_string());
        let mut grid = Vec::new();
        if let Some(grid_type) = grid_type {
            grid.push(("w:type", grid_type));
        }
        if let Some(pitch) = &pitch {
            grid.push(("w:linePitch", pitch.as_str()));
        }
        if !grid.is_empty() {
            xml.empty("w:docGrid", &grid);
        }
        xml.close("w:sectPr");
        Ok(xml.into_string())
    }
}

/// An `xsd:dateTime` for a minute-precision date.
pub(super) fn iso_date(date: crate::compose::model::CommentDate) -> String {
    format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:00Z",
        date.year,
        date.month.clamp(1, 12),
        date.day.clamp(1, 31),
        date.hour.min(23),
        date.minute.min(59)
    )
}
