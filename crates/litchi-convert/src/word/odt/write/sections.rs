//! Page layouts, master pages and section transitions.

use super::body::Flow;
use super::lists::number_format;
use super::*;
use crate::shared::odf::units::twips_to_cm;

#[derive(Default)]
pub(super) struct Transition<'a> {
    pub master: Option<&'a str>,
    pub before: Option<&'static str>,
    pub page: Option<u32>,
}

impl Transition<'_> {
    pub(super) fn attrs(&self) -> (String, String) {
        let mut a = String::new();
        let mut p = String::new();
        if let Some(name) = self.master {
            attr(&mut a, "style:master-page-name", name);
        }
        if let Some(before) = self.before {
            attr(&mut p, "fo:break-before", before);
        }
        if let Some(page) = self.page {
            attr(&mut p, "style:page-number", &page.to_string());
        }
        (a, p)
    }
}

#[derive(Clone, Copy, Default)]
struct Regions<'a> {
    default: Option<&'a [Block]>,
    even: Option<&'a [Block]>,
    first: Option<&'a [Block]>,
}

impl<'a> Regions<'a> {
    fn inherit(&mut self, next: &'a HeaderFooterSet) {
        self.default = next.default.as_deref().or(self.default);
        self.even = next.even.as_deref().or(self.even);
        self.first = next.first.as_deref().or(self.first);
    }

    fn any(&self) -> bool {
        self.default.is_some() || self.even.is_some() || self.first.is_some()
    }
}

impl Writer<'_, '_, '_> {
    pub(super) fn master_pages(&mut self, shell: &mut StylesXml) -> Result<()> {
        let mut headers = Regions::default();
        let mut footers = Regions::default();
        let numbering = self
            .doc
            .sections
            .iter()
            .find_map(|s| s.props.line_numbering);
        if let Some(n) = numbering {
            let mut a = String::new();
            attr(&mut a, "text:increment", &n.count_by.max(1).to_string());
            attr_string(&mut a, "text:offset", twips_to_cm(n.distance.into()));
            attr(
                &mut a,
                "text:restart-on-page",
                if n.restart == LineNumberRestart::EachPage {
                    "true"
                } else {
                    "false"
                },
            );
            shell
                .styles
                .push_str(&element("text:linenumbering-configuration", &a, ""));
        }
        for (i, s) in self.doc.sections.iter().enumerate() {
            headers.inherit(&s.headers);
            footers.inherit(&s.footers);
            let p = &s.props;
            let loc = Location::Section { index: i };
            let layout = self.names.automatic("Page");
            let mut a = String::new();
            for (key, v) in [
                ("fo:page-width", i64::from(p.page_width)),
                ("fo:page-height", p.page_height.into()),
                (
                    "fo:margin-left",
                    i64::from(p.margin_left) + i64::from(p.gutter),
                ),
                ("fo:margin-right", p.margin_right.into()),
                (
                    "fo:margin-top",
                    if headers.any() {
                        i64::from(p.header_distance).min(i64::from(p.margin_top).abs())
                    } else {
                        i64::from(p.margin_top).abs()
                    },
                ),
                (
                    "fo:margin-bottom",
                    if footers.any() {
                        i64::from(p.footer_distance).min(i64::from(p.margin_bottom).abs())
                    } else {
                        i64::from(p.margin_bottom).abs()
                    },
                ),
            ] {
                attr_string(&mut a, key, twips_to_cm(v));
            }
            attr(
                &mut a,
                "style:print-orientation",
                if p.landscape { "landscape" } else { "portrait" },
            );
            attr(
                &mut a,
                "style:writing-mode",
                if p.right_to_left { "rl-tb" } else { "lr-tb" },
            );
            if let Some(n) = p.page_number_format {
                if let Some(f) = number_format(n) {
                    attr(&mut a, "style:num-format", f);
                } else {
                    self.lost.note(Category::Sections, "page number format");
                }
            }
            // Word keeps the line pitch of a section without a grid; only a
            // line grid snaps lines to it. ODF has no character-only grid,
            // and the character pitch is not in the model.
            match (p.document_grid, p.line_pitch) {
                (DocumentGrid::None, _) => {},
                (DocumentGrid::Lines | DocumentGrid::LinesAndCharacters, Some(v)) => {
                    attr_string(
                        &mut a,
                        "style:layout-grid-base-height",
                        twips_to_cm(v.into()),
                    );
                    attr(&mut a, "style:layout-grid-mode", "line");
                    if p.document_grid == DocumentGrid::LinesAndCharacters {
                        self.lost.note(Category::Sections, "document grid");
                    }
                },
                (DocumentGrid::Lines | DocumentGrid::LinesAndCharacters, None)
                | (DocumentGrid::SnapToCharacters, _) => {
                    self.lost.note(Category::Sections, "document grid");
                },
            }
            let mut children = element("style:page-layout-properties", &a, "");
            for (tag, active, margin, distance) in [
                (
                    "style:header-style",
                    headers.any(),
                    p.margin_top,
                    p.header_distance,
                ),
                (
                    "style:footer-style",
                    footers.any(),
                    p.margin_bottom,
                    p.footer_distance,
                ),
            ] {
                if active {
                    let height =
                        twips_to_cm(i64::from(margin.unsigned_abs().saturating_sub(distance)));
                    children.push_str(&element(
                        tag,
                        "",
                        &element(
                            "style:header-footer-properties",
                            &format!(" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" fo:min-height=\"{height}\""),
                            "",
                        ),
                    ));
                }
            }
            let _ = write!(
                shell.automatic_styles,
                "<style:page-layout style:name=\"{layout}\">{children}</style:page-layout>"
            );
            let name = &self.masters[i];
            let _ = write!(
                shell.master_styles,
                "<style:master-page style:name=\"{name}\" style:page-layout-name=\"{layout}\">"
            );
            for (regions, story, prefix) in [
                (headers, Story::Header, "style:header"),
                (footers, Story::Footer, "style:footer"),
            ] {
                for (blocks, suffix, enabled) in [
                    (regions.default, "", true),
                    (
                        regions.even,
                        "-left",
                        self.doc.settings.even_and_odd_headers,
                    ),
                    (regions.first, "-first", p.title_page),
                ] {
                    // A distinct but missing first/even region is blank in Word.
                    if !enabled {
                        if blocks.is_some() {
                            self.loss(Category::HeadersFooters, loc)?;
                        }
                        continue;
                    }
                    if !regions.any() {
                        continue;
                    }
                    let tag = format!("{prefix}{suffix}");
                    let _ = write!(shell.master_styles, "<{tag}>");
                    let mut content = String::new();
                    self.blocks(blocks.unwrap_or_default(), story, &mut content)?;
                    self.prepend_changes(&mut content, false);
                    shell.master_styles.push_str(&content);
                    let _ = write!(shell.master_styles, "</{tag}>");
                }
            }
            shell.master_styles.push_str("</style:master-page>");
            self.check_part_size(shell.master_styles.len() + shell.automatic_styles.len())?;
            self.lost.note_all(
                Category::Sections,
                &[
                    (p.gutter > 0, "page gutter"),
                    (
                        p.vertical_align != SectionVerticalAlign::Top,
                        "vertical page alignment",
                    ),
                    (p.text_direction.is_some(), "section text direction"),
                    (
                        p.margin_top < 0 || p.margin_bottom < 0,
                        "exact page margins",
                    ),
                    (
                        p.line_numbering != numbering
                            || p.line_numbering.is_some_and(|n| {
                                n.start > 1 || n.restart == LineNumberRestart::EachSection
                            }),
                        "line numbering",
                    ),
                ],
            );
        }
        Ok(())
    }

    /// The section style of columns `c`. Word balances a section's columns
    /// only when a continuous section break ends it.
    fn section_columns(&mut self, c: &Columns, balance: bool) -> String {
        if c.count <= 1 && c.explicit.is_empty() {
            return String::new();
        }
        let mut a = String::new();
        attr(&mut a, "fo:column-count", &c.count.max(1).to_string());
        if c.explicit.is_empty() {
            attr_string(&mut a, "fo:column-gap", twips_to_cm(c.space.into()));
        }
        let mut children = String::new();
        if c.separator {
            children.push_str("<style:column-sep style:width=\"0.5pt\" style:height=\"100%\"/>");
        }
        let mut preceding = 0;
        for &(width, space) in &c.explicit {
            let left = preceding / 2;
            let right = space / 2;
            let total = u64::from(width) + u64::from(left) + u64::from(right);
            let _ = write!(
                children,
                "<style:column style:rel-width=\"{}*\" fo:start-indent=\"{}\" fo:end-indent=\"{}\"/>",
                total.max(1),
                twips_to_cm(left.into()),
                twips_to_cm(right.into())
            );
            preceding = space;
        }
        let props = element(
            "style:section-properties",
            if balance {
                ""
            } else {
                " text:dont-balance-text-columns=\"true\""
            },
            &element("style:columns", &a, &children),
        );
        self.optional_style("section", None, String::new(), props)
    }

    pub(super) fn main_story(&mut self, out: &mut String) -> Result<()> {
        let mut start = 0;
        let mut flow = Flow::default();
        for (i, section) in self.doc.sections.iter().enumerate() {
            let end = section.end.clamp(start, self.doc.body.len());
            let p = &section.props;
            let loc = Location::Section { index: i };
            let balance = self
                .doc
                .sections
                .get(i + 1)
                .is_some_and(|next| next.props.start == SectionStart::Continuous);
            let style = self.section_columns(&p.columns, balance);
            styled(out, "text:section", "text:style-name", &style);
            attr_format(out, "text:name", format_args!("Section{}", i + 1));
            out.push('>');
            let mut master = Some(self.masters[i].clone());
            let before = match (i, p.start) {
                (0, _) => None,
                (_, SectionStart::Continuous | SectionStart::NewColumn) => {
                    // A continuous change to just the columns fits in an ODF text:section.
                    let prev = &self.doc.sections[i - 1].props;
                    if prev.page_width == p.page_width
                        && prev.page_height == p.page_height
                        && prev.margin_left == p.margin_left
                        && prev.margin_right == p.margin_right
                        && prev.margin_top == p.margin_top
                        && prev.margin_bottom == p.margin_bottom
                        && prev.landscape == p.landscape
                        && prev.gutter == p.gutter
                        && prev.title_page == p.title_page
                        && prev.header_distance == p.header_distance
                        && prev.footer_distance == p.footer_distance
                        && prev.right_to_left == p.right_to_left
                        && prev.page_number_format == p.page_number_format
                        && prev.line_pitch == p.line_pitch
                        && prev.document_grid == p.document_grid
                        && section.headers.is_empty()
                        && section.footers.is_empty()
                    {
                        master = None;
                    } else {
                        self.loss(Category::Sections, loc)?;
                    }
                    (p.start == SectionStart::NewColumn).then_some("column")
                },
                (_, SectionStart::EvenPage | SectionStart::OddPage) => {
                    self.loss(Category::Sections, loc)?;
                    Some("page")
                },
                (_, SectionStart::NewPage) => Some("page"),
            };
            let transition = Transition {
                master: master.as_deref(),
                before,
                page: p.page_number_start,
            };
            let blocks = &self.doc.body[start..end];
            if blocks.is_empty() {
                self.paragraph(
                    &Paragraph::default(),
                    &transition,
                    Story::Main,
                    &mut flow,
                    out,
                )?;
            } else {
                self.block_range(blocks, Story::Main, &transition, &mut flow, out)?;
            }
            flow.close_lists(out);
            out.push_str("</text:section>");
            start = end;
        }
        self.block_range(
            &self.doc.body[start..],
            Story::Main,
            &Transition::default(),
            &mut flow,
            out,
        )?;
        flow.finish(self, out, Location::Document)
    }
}
