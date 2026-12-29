//! The WordprocessingML style hierarchy (ECMA-376 §17.7.2).
//! Unspecified properties stay absent. A list level's run properties
//! format the number itself, not the text that follows it.

pub(crate) mod table;
mod theme;
use super::{Catalog, Type};
use crate::document::settings_xml;
use crate::numbering::catalog::Catalog as Numbering;
use crate::properties::{self, Paragraph, Run};
use crate::styles::Defaults;
use std::{
    collections::HashMap,
    sync::{Arc, OnceLock},
};
pub use table::Cell;
use theme::Theme;

/// The layer that supplied a resolved value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Source<'a> {
    /// Document defaults.
    Defaults,
    /// A table, paragraph or character style, by identifier.
    Style(&'a str),
    /// Abstract numbering definition identifier and zero-based level.
    Level(u32, u8),
    /// The addressed paragraph or run.
    Direct,
}

/// Selected text and paragraph properties with their writing layers.
/// Only properties stated in the document have a source.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Resolved<'a> {
    /// Font size in half-points.
    pub size: Option<(properties::HalfPoints, Source<'a>)>,
    /// ASCII, East Asian, high ANSI and complex-script typefaces.
    pub fonts: [Option<(&'a str, Source<'a>)>; 4],
    /// Bold.
    pub bold: Option<(bool, Source<'a>)>,
    /// Italic.
    pub italic: Option<(bool, Source<'a>)>,
    pub(crate) bold_cs: Option<(bool, Source<'a>)>,
    pub(crate) italic_cs: Option<(bool, Source<'a>)>,
    pub(crate) size_cs: Option<properties::HalfPoints>,
    /// Single strikethrough.
    pub strike: Option<(bool, Source<'a>)>,
    /// All capitals.
    pub caps: Option<(bool, Source<'a>)>,
    /// Text colour including automatic colour.
    pub color: Option<(properties::HexColor, Source<'a>)>,
    /// Underline pattern.
    pub underline: Option<(crate::RunUnderline, Source<'a>)>,
    /// Right-to-left run.
    pub rtl: Option<(bool, Source<'a>)>,
    /// Text highlight.
    pub highlight: Option<(properties::Highlight, Source<'a>)>,
    /// Horizontal alignment.
    pub alignment: Option<(properties::Justification, Source<'a>)>,
    /// Right-to-left paragraph.
    pub bidi: Option<(bool, Source<'a>)>,
    /// Space before in twips.
    pub before: Option<(u64, Source<'a>)>,
    /// Space after in twips.
    pub after: Option<(u64, Source<'a>)>,
    /// Line height in twips or 240ths of a line, according to the line rule.
    pub line: Option<(i32, Source<'a>)>,
    /// Interpretation of the line height.
    pub rule: Option<crate::paragraph::LineSpacingRule>,
}

impl<'a> Resolved<'a> {
    fn paragraph(&mut self, p: &Paragraph, src: Source<'a>) {
        if let Some(v) = p.justification {
            self.alignment = Some((v, src));
        }
        if let Some(v) = p.bidi {
            self.bidi = Some((v, src));
        }
        if let Some(s) = p.spacing {
            if let Some(v) = s.before {
                self.before = Some((v, src));
            }
            if let Some(v) = s.after {
                self.after = Some((v, src));
            }
            if let Some(v) = s.line {
                self.line = Some((v, src));
            }
            self.rule = s.line_rule.or(self.rule);
        }
    }

    // A style toggles only what differs from the document defaults.
    // The whole basedOn chain (including table regions) forms one layer.
    fn toggles(&self, defaults: &Run) -> [bool; 6] {
        [
            (self.bold, defaults.bold),
            (self.italic, defaults.italic),
            (self.bold_cs, defaults.bold_complex_script),
            (self.italic_cs, defaults.italic_complex_script),
            (self.caps, defaults.caps),
            (self.strike, defaults.strike),
        ]
        .map(|(v, default)| v.is_some_and(|(on, _)| on) ^ default.unwrap_or(false))
    }

    fn run(&mut self, r: &'a Run, src: Source<'a>, theme: &'a Theme, base: [bool; 6]) {
        if let Some(v) = r.size {
            self.size = Some((v, src));
        }
        self.size_cs = r.size_complex_script.or(self.size_cs);
        if let Some(v) = r.color {
            self.color = Some((theme.color(v), src));
        }
        if let Some(v) = r.underline {
            self.underline = Some((v, src));
        }
        if let Some(v) = r.right_to_left {
            self.rtl = Some((v, src));
        }
        if let Some(v) = r.highlight {
            self.highlight = Some((v, src));
        }
        for ((slot, value), previous) in [
            (&mut self.bold, r.bold),
            (&mut self.italic, r.italic),
            (&mut self.bold_cs, r.bold_complex_script),
            (&mut self.italic_cs, r.italic_complex_script),
            (&mut self.caps, r.caps),
            (&mut self.strike, r.strike),
        ]
        .into_iter()
        .zip(base)
        {
            let Some(on) = value else { continue };
            *slot = Some((previous ^ on, src));
        }
        if let Some(f) = &r.fonts {
            for (out, (key, literal)) in self.fonts.iter_mut().zip([
                (f.ascii_theme, &f.ascii),
                (f.east_asia_theme, &f.east_asia),
                (f.h_ansi_theme, &f.h_ansi),
                (f.complex_script_theme, &f.complex_script),
            ]) {
                if key.is_some() || literal.is_some() {
                    *out = key
                        .and_then(|key| theme.fonts.font(key.as_str()))
                        .or(literal.as_deref())
                        .map(|v| (v, src));
                }
            }
        }
    }
}

/// Formatting for one document. Each referenced style and its bounded
/// inheritance chain are decoded at most once.
pub struct Resolver {
    catalog: Option<Arc<Catalog>>,
    defaults: Defaults,
    theme: Theme,
    override_table_size: bool,
    ids: HashMap<Box<str>, usize>,
    styles: Vec<Style>,
    default: [Option<usize>; 4],
}
#[derive(Default)]
struct Style {
    chain: OnceLock<Option<Vec<usize>>>,
    props: OnceLock<Box<Defaults>>,
    table: OnceLock<Box<table::Regions>>,
}

impl Resolver {
    /// Index a styles part and resolve theme slots using the theme and settings parts.
    #[must_use]
    pub fn new(
        catalog: Option<Arc<Catalog>>,
        theme: Option<&[u8]>,
        settings: Option<&[u8]>,
    ) -> Self {
        let mut ids = HashMap::new();
        let mut default = [None; 4];
        let mut styles = Vec::new();
        if let Some(c) = catalog.as_ref() {
            for (i, e) in c.entries().iter().enumerate() {
                ids.entry(Box::from(e.id())).or_insert(i);
                if e.is_default() {
                    default[e.kind().unwrap_or_default() as usize - 1] = Some(i);
                }
                styles.push(Style::default());
            }
        }
        let defaults = catalog
            .as_ref()
            .and_then(|c| c.document_defaults().ok())
            .unwrap_or_default();
        let preferences = settings.and_then(|xml| settings_xml::scan(xml).ok());
        let override_table_size = preferences.as_ref().is_some_and(|tree| {
            let Some(compat) = tree.child(0, b"compat") else {
                return false;
            };
            let mut modern = false;
            for i in tree.children(compat) {
                let attr = |k: &[u8]| settings_xml::attribute(tree, i, k).map(|(_, v)| v);
                if !tree.elements[i].is(b"compatSetting")
                    || attr(b"uri") != Some(crate::settings::COMPATIBILITY_SETTING_URI)
                {
                    continue;
                }
                match attr(b"name") {
                    Some("overrideTableStyleFontSizeAndJustification") => {
                        return matches!(attr(b"val"), Some("true" | "1" | "on"));
                    },
                    // In compatibility mode 15 Word applies the default
                    // size even when the explicit switch is absent.
                    Some("compatibilityMode") => modern = attr(b"val") == Some("15"),
                    _ => {},
                }
            }
            modern
        });
        Self {
            catalog,
            defaults,
            override_table_size,
            theme: Theme::new(theme, preferences.as_ref()),
            ids,
            default,
            styles,
        }
    }

    fn chain(&self, id: Option<&str>, kind: Type) -> Option<&[usize]> {
        let Some(c) = self.catalog.as_ref() else {
            return Some(&[]);
        };
        let start = id
            .and_then(|s| self.ids.get(s).copied())
            .filter(|&i| c.entries[i].kind().unwrap_or_default() == kind)
            .or(self.default[kind as usize - 1]);
        let Some(first) = start else { return Some(&[]) };
        self.styles[first]
            .chain
            .get_or_init(|| {
                let mut chain = Vec::new();
                let mut at = start;
                while let Some(i) = at {
                    let entry = &c.entries[i];
                    if chain.contains(&i) || entry.kind().unwrap_or_default() != kind {
                        break;
                    }
                    // An unseen ancestor may override any fallback, including defaults.
                    if chain.len() == 64 {
                        return None;
                    }
                    chain.push(i);
                    at = entry.based_on().and_then(|s| self.ids.get(s).copied());
                }
                chain.reverse();
                Some(chain)
            })
            .as_deref()
    }

    fn layer(&self, c: &Catalog, i: usize) -> &Defaults {
        self.styles[i].props.get_or_init(|| {
            let e = &c.entries[i];
            // Word discards run properties on the built-in Normal Table
            // by name. A custom default table style keeps its formatting.
            let normal_table = e.kind() == Some(Type::Table)
                && e.name()
                    .is_some_and(|n| n.eq_ignore_ascii_case("Normal Table"));
            Box::new(Defaults {
                paragraph: c.paragraph_properties(e).unwrap_or_default(),
                run: if normal_table {
                    properties::Run::default()
                } else {
                    c.run_properties_xml(e)
                        .and_then(|(xml, bindings)| {
                            properties::parse_style_run(&xml, &bindings).ok()
                        })
                        .unwrap_or_default()
                },
            })
        })
    }

    fn apply<'a>(&'a self, out: &mut Resolved<'a>, chain: &[usize], numbers: Option<&Numbering>) {
        let Some(c) = self.catalog.as_ref() else {
            return;
        };
        let base = out.toggles(&self.defaults.run);
        let prior_size = out.size;
        for (at, &i) in chain.iter().enumerate() {
            let layer = self.layer(c, i);
            // Word overlays level pPr where the style first names that
            // list, before applying the style's own paragraph properties.
            if let Some(num) = layer.paragraph.numbering {
                self.numbering(out, &chain[..at], num, numbers);
            }
            let src = Source::Style(c.entries[i].id());
            out.paragraph(&layer.paragraph, src);
            out.run(&layer.run, src, &self.theme, base);
            // Without the modern override Word preserves the table size
            // against a 12 pt default paragraph style, including in a
            // basedOn chain. An explicit 11 pt default still wins.
            if !self.override_table_size
                && self.default[Type::Paragraph as usize - 1] == Some(i)
                && matches!(prior_size, Some((_, Source::Style(_))))
                && matches!(layer.run.size, Some(properties::HalfPoints(24)))
            {
                out.size = prior_size;
            }
        }
    }

    /// Resolve the named style itself, without direct formatting. Unknown styles
    /// and chains exceeding 64 styles have no result.
    #[must_use]
    pub fn style(&self, id: &str, numbers: Option<&Numbering>) -> Option<Resolved<'_>> {
        let e = &self.catalog.as_ref()?.entries[*self.ids.get(id)?];
        let mut out = self.base();
        let chain = self.chain(Some(id), e.kind().unwrap_or_default())?;
        if e.kind() == Some(Type::Character)
            && let Some(link) = e.link().and_then(|id| self.ids.get(id))
            && let Some(catalog) = &self.catalog
            && catalog.entries[*link].kind() == Some(Type::Paragraph)
        {
            for &i in self.chain(e.link(), Type::Paragraph)? {
                out.paragraph(
                    &self.layer(catalog, i).paragraph,
                    Source::Style(catalog.entries[i].id()),
                );
            }
        }
        self.apply(&mut out, chain, numbers);
        Some(out)
    }

    fn base(&self) -> Resolved<'_> {
        let mut out = Resolved::default();
        out.paragraph(&self.defaults.paragraph, Source::Defaults);
        out.run(
            &self.defaults.run,
            Source::Defaults,
            &self.theme,
            [false; 6],
        );
        out
    }

    /// Resolve one run in its paragraph. For an empty paragraph pass the
    /// paragraph mark as the run. Table positions are zero based. If a chain
    /// exceeds 64 styles, the result is empty.
    #[must_use]
    pub fn resolve<'a>(
        &'a self,
        p: &Paragraph,
        r: Option<&'a Run>,
        cell: Option<Cell<'_>>,
        numbers: Option<&Numbering>,
    ) -> Resolved<'a> {
        let mut out = self.base();
        if let Some(cell) = cell
            && self.table(&mut out, cell).is_none()
        {
            return Resolved::default();
        }
        let Some(chain) = self.text_layers(
            &mut out,
            p.style.as_deref(),
            r.and_then(|r| r.style.as_deref()),
            numbers,
        ) else {
            return Resolved::default();
        };
        // An explicitly applied list overrides the paragraph style's spacing
        // and alignment. Direct paragraph properties still win.
        if let Some(num) = p.numbering {
            self.numbering(&mut out, chain, num, numbers);
        }
        out.paragraph(p, Source::Direct);
        if let Some(r) = r {
            out.run(r, Source::Direct, &self.theme, [false; 6]);
        }
        out
    }

    fn text_layers<'a>(
        &'a self,
        out: &mut Resolved<'a>,
        paragraph: Option<&str>,
        character: Option<&str>,
        numbers: Option<&Numbering>,
    ) -> Option<&'a [usize]> {
        let chain = self.chain(paragraph, Type::Paragraph)?;
        self.apply(out, chain, numbers);
        self.apply(out, self.chain(character, Type::Character)?, None);
        Some(chain)
    }

    fn numbering(
        &self,
        out: &mut Resolved<'_>,
        chain: &[usize],
        direct: properties::Numbering,
        numbers: Option<&Numbering>,
    ) {
        let Some(numbers) = numbers else { return };
        let inherited = || {
            self.catalog.as_ref().and_then(|c| {
                chain
                    .iter()
                    .rev()
                    .find_map(|&i| self.layer(c, i).paragraph.numbering)
            })
        };
        let id = direct.id.or_else(|| inherited()?.id);
        let level = direct.level.or_else(|| inherited()?.level).unwrap_or(0);
        if let Some(id) = id.filter(|id| *id != 0)
            && let Some(def) = numbers.num(id).and_then(|n| n.abstract_num_id())
            && let Some(lvl) = numbers.level_of(id, level)
            && let Ok(props) = numbers.level_paragraph_properties(lvl)
        {
            out.paragraph(&props, Source::Level(def, level));
        }
    }
}
