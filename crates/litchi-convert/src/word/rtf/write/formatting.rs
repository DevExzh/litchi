//! Character and paragraph formatting as RTF controls.

use super::{Writer, background, io_error, packed_date};
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::highlight;
use crate::word::model::*;
use std::io::Write;

macro_rules! clear {
    ($p:expr,$($key:ident),+)=>{$($p.$key=Default::default();)+}
}

impl Writer<'_, '_, '_> {
    pub(super) fn run_props(&mut self, p: &RunProps) -> Result<()> {
        for (key, v) in [
            ("b", p.bold),
            ("i", p.italic),
            ("strike", p.strike),
            ("striked", p.double_strike),
            ("caps", p.caps),
            ("scaps", p.small_caps),
            ("v", p.hidden),
            ("outl", p.outline),
            ("shad", p.shadow),
            ("embo", p.emboss),
            ("impr", p.imprint),
            ("noproof", p.no_proof),
        ] {
            if let Some(v) = v {
                put!(self, "\\{key}{}", u8::from(v));
            }
        }
        if let Some(style) = p.style {
            put!(self, "\\cs{}", style + 1);
        }
        if let Some(font) = p
            .fonts
            .ascii
            .as_ref()
            .or(p.fonts.high_ansi.as_ref())
            .and_then(|n| self.res.fonts.get(n))
        {
            put!(self, "\\f{font}");
        }
        if let Some(size) = p.size {
            if size == 0 {
                self.rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
            put!(self, "\\fs{}", size.max(1));
        }
        if let Some(v) = p.color {
            put!(self, "\\cf{}", v.map_or(0, |c| self.res.color_id(c)));
        }
        if let Some(c) = p.underline_color {
            put!(self, "\\ulc{}", self.res.color_id(c));
        }
        if let Some(s) = p.shading {
            put!(
                self,
                "\\chcbpat{}",
                background(s).map_or(0, |c| self.res.color_id(c))
            );
        }
        if let Some(c) = p.highlight {
            put!(
                self,
                "\\highlight{}",
                highlight::color(c).map_or(0, |c| self.res.color_id(c))
            );
        }
        if let Some(v) = p.underline {
            self.raw(match v {
                Underline::None => "\\ulnone",
                Underline::Single => "\\ul",
                Underline::Words => "\\ulw",
                Underline::Double => "\\uldb",
                Underline::Dotted => "\\uld",
                Underline::Thick => "\\ulth",
                Underline::Dash => "\\uldash",
                Underline::DotDash => "\\uldashd",
                Underline::DotDotDash => "\\uldashdd",
                Underline::Wave => "\\ulwave",
                Underline::DottedHeavy => "\\ulthd",
                Underline::DashedHeavy => "\\ulthdash",
                Underline::DashDotHeavy => "\\ulthdashd",
                Underline::DashDotDotHeavy => "\\ulthdashdd",
                Underline::WavyHeavy => "\\ulhwave",
                Underline::DashLong => "\\ulldash",
                Underline::WavyDouble => "\\ululdbwave",
                Underline::DashLongHeavy => "\\ulthldash",
            })?;
        }
        if let Some(v) = p.vertical {
            self.raw(match v {
                VerticalAlign::Baseline => "\\nosupersub",
                VerticalAlign::Superscript => "\\super",
                VerticalAlign::Subscript => "\\sub",
            })?;
        }
        if let Some(v) = p.position {
            if v < 0 {
                put!(self, "\\dn{}", v.unsigned_abs());
            } else {
                put!(self, "\\up{v}");
            }
        }
        if let Some(v) = p.spacing {
            put!(self, "\\expndtw{v}");
        }
        if let Some(v) = p.kerning {
            put!(self, "\\kerning{v}");
        }
        if let Some(v) = p.scale {
            put!(self, "\\charscalex{v}");
        }
        if let Some(v) = p.language.latin {
            put!(self, "\\lang{v}");
        }
        if let Some(v) = p.language.east_asia {
            put!(self, "\\langfe{v}");
        }
        if let Some(v) = p.right_to_left {
            self.raw(if v { "\\rtlch" } else { "\\ltrch" })?;
        }
        if let Some(r) = &p.revision {
            self.raw(match r.kind {
                RevisionKind::Inserted => "\\revised",
                RevisionKind::Deleted => "\\deleted",
            })?;
            let author = self.res.authors.get(&r.author).copied().unwrap_or(0);
            let (author_key, date_key) = match r.kind {
                RevisionKind::Inserted => ("revauth", "revdttm"),
                RevisionKind::Deleted => ("revauthdel", "revdttmdel"),
            };
            put!(self, "\\{author_key}{author}");
            if let Some(d) = r.date {
                put!(self, "\\{date_key}{}", packed_date(d));
            }
        }
        let mut rest = p.clone();
        clear!(
            rest,
            style,
            bold,
            italic,
            strike,
            double_strike,
            caps,
            small_caps,
            hidden,
            outline,
            shadow,
            emboss,
            imprint,
            no_proof,
            size,
            color,
            underline_color,
            highlight,
            underline,
            vertical,
            position,
            spacing,
            kerning,
            scale,
            right_to_left,
            revision
        );
        if p.fonts.ascii.is_none()
            || p.fonts.high_ansi.is_none()
            || p.fonts.ascii == p.fonts.high_ansi
        {
            rest.fonts.high_ansi = None;
        }
        rest.fonts.ascii = None;
        rest.language.latin = None;
        rest.language.east_asia = None;
        if p.shading
            .is_some_and(|s| s.pattern == ShadingPattern(0) && s.color.is_none())
        {
            rest.shading = None;
        }
        if rest != RunProps::default() {
            self.loss(Category::CharacterFormatting)?;
        }
        Ok(())
    }

    pub(super) fn para_props(&mut self, p: &ParaProps) -> Result<()> {
        if let Some(v) = p.style {
            put!(self, "\\s{}", v + 1);
        }
        if let Some(v) = p.alignment {
            let align = match v {
                Alignment::Left => "\\ql",
                Alignment::Right => "\\qr",
                Alignment::Center => "\\qc",
                Alignment::Justify => "\\qj",
                _ => {
                    self.loss(Category::ParagraphFormatting)?;
                    "\\qj"
                },
            };
            self.raw(align)?;
        }
        for (key, v) in [
            ("li", p.indent_left),
            ("ri", p.indent_right),
            ("fi", p.indent_first_line),
            ("sb", p.space_before.map(i32::from)),
            ("sa", p.space_after.map(i32::from)),
        ] {
            if let Some(v) = v {
                put!(self, "\\{key}{v}");
            }
        }
        for (key, v) in [
            ("keep", p.keep_lines),
            ("keepn", p.keep_next),
            ("pagebb", p.page_break_before),
            ("noline", p.suppress_line_numbers),
        ] {
            if let Some(true) = v {
                put!(self, "\\{key}");
            }
        }
        if let Some(v) = p.widow_control {
            self.raw(if v { "\\widctlpar" } else { "\\nowidctlpar" })?;
        }
        if let Some(v) = p.outline_level {
            put!(self, "\\outlinelevel{v}");
        }
        if let Some(v) = p.bidi {
            self.raw(if v { "\\rtlpar" } else { "\\ltrpar" })?;
        }
        if let Some(n) = p.numbering {
            put!(
                self,
                "\\ls{}\\ilvl{}",
                n.instance.map_or(0, |v| v + 1),
                n.level
            );
        }
        if let Some(v) = p.line_spacing {
            let (n, m) = match v {
                LineSpacing::Auto(v) => (i32::from(v), 1),
                LineSpacing::AtLeast(v) => (i32::from(v), 0),
                LineSpacing::Exact(v) => (-i32::from(v), 0),
            };
            put!(self, "\\sl{n}\\slmult{m}");
        }
        for t in &p.tabs {
            self.raw(match t.alignment {
                TabAlignment::Right => "\\tqr",
                TabAlignment::Center => "\\tqc",
                TabAlignment::Decimal => "\\tqdec",
                TabAlignment::Bar => "\\tb",
                TabAlignment::Left => "",
                TabAlignment::Clear => {
                    self.loss(Category::ParagraphFormatting)?;
                    continue;
                },
            })?;
            self.raw(match t.leader {
                TabLeader::None => "",
                TabLeader::Dot => "\\tldot",
                TabLeader::MiddleDot => "\\tlmdot",
                TabLeader::Hyphen => "\\tlhyph",
                TabLeader::Underscore => "\\tlul",
                TabLeader::Heavy => "\\tlth",
            })?;
            put!(self, "\\tx{}", t.position);
        }
        let mut rest = p.clone();
        clear!(
            rest,
            style,
            alignment,
            indent_left,
            indent_right,
            indent_first_line,
            space_before,
            space_after,
            keep_lines,
            keep_next,
            page_break_before,
            suppress_line_numbers,
            widow_control,
            outline_level,
            bidi,
            numbering,
            line_spacing,
            tabs
        );
        if let Some(shading) = p.shading {
            put!(
                self,
                "\\cbpat{}",
                background(shading).map_or(0, |color| self.res.color_id(color))
            );
            if shading.pattern == ShadingPattern(0) && shading.color.is_none() {
                rest.shading = None;
            }
        }
        if rest != ParaProps::default() {
            self.loss(Category::ParagraphFormatting)?;
        }
        Ok(())
    }
}
