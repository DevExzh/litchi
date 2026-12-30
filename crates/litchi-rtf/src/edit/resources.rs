//! Append-only font and color selections for one source-bound edit.

mod lists;
use super::{Commit, Edit, Error, Package, RunFormatPatch, header, slot};
use crate::color::Value;
pub use lists::ListEntry;
use std::collections::HashMap;
use std::io::Write as _;
use std::num::NonZeroU16;

/// Resource additions shared by the run patches of a single RTF transaction.
pub struct RunTables {
    pub(super) source: Package,
    lists: Option<Box<lists::Lists>>,
    layout: Option<header::InfoLayout>,
    existing_only: bool,
    themes: Option<[Option<NonZeroU16>; 8]>,
    fonts: HashMap<String, Option<NonZeroU16>>,
    colors: HashMap<Value, NonZeroU16>,
    names: Vec<u8>,
    palette: Vec<u8>,
    note_styles: [Option<(u16, u16)>; 2],
    pub(super) styles: Vec<u8>,
}

fn index(n: usize) -> Result<NonZeroU16, Error> {
    u16::try_from(n)
        .ok()
        .and_then(slot)
        .ok_or(Error::unsupported_source(
            "the RTF resource table has no free index",
        ))
}

impl RunTables {
    /// Start with the existing indices of the source document.
    pub fn new(source: &Package) -> Self {
        Self {
            source: source.clone(),
            lists: None,
            layout: None,
            existing_only: false,
            themes: None,
            fonts: HashMap::new(),
            colors: HashMap::new(),
            names: Vec::new(),
            palette: Vec::new(),
            note_styles: [None; 2],
            styles: Vec::new(),
        }
    }

    /// Select only existing slots, as required for style edits.
    pub fn existing(source: &Package) -> Self {
        Self {
            existing_only: true,
            ..Self::new(source)
        }
    }

    pub(super) fn layout(&mut self) -> Result<&mut header::InfoLayout, Error> {
        if self.layout.is_none() {
            let bytes = self
                .source
                .source_bytes()
                .ok_or(Error::unsupported_source("missing RTF source"))?;
            self.layout = Some(header::layout(bytes)?);
        }
        self.layout
            .as_mut()
            .ok_or(Error::Internal("missing RTF header"))
    }

    /// Reuse Word's named styles, allocating the missing definitions once
    /// for the batch. IDs in the source include unresolved references.
    pub(in crate::edit) fn note_styles(&mut self, footnote: bool) -> Result<(u16, u16), Error> {
        let [end, foot] = self.note_styles;
        if let Some(ids) = if footnote { foot } else { end } {
            return Ok(ids);
        }
        let (text, reference) = if footnote {
            ("Footnote Text", "Footnote Reference")
        } else {
            ("Endnote Text", "Endnote Reference")
        };
        let mut slot = |name: &str, kind, word: &str, format: &str| {
            if let Some(style) = self
                .source
                .styles()
                .iter()
                .find(|s| s.style_type == kind && s.name.eq_ignore_ascii_case(name))
            {
                return Ok(style.id);
            }
            let layout = self.layout()?;
            let id = u16::try_from(layout.next_style)
                .map_err(|_| Error::unsupported_source("no free RTF note style"))?;
            layout.next_style += 1;
            let _ = write!(self.styles, "{{{word}{id}{format} {name};}}");
            Ok::<_, Error>(id)
        };
        let body = slot(text, crate::StyleType::Paragraph, r"\s", r"\fs20")?;
        let mark = slot(
            reference,
            crate::StyleType::Character,
            r"\*\cs",
            r"\additive\super",
        )?;
        let [end, foot] = &mut self.note_styles;
        *if footnote { foot } else { end } = Some((body, mark));
        Ok((body, mark))
    }

    /// Bytes of new font and color definitions staged for this document.
    pub fn staged_bytes(&self) -> usize {
        self.names
            .len()
            .saturating_add(self.palette.len())
            .saturating_add(self.styles.len())
            .saturating_add(self.lists.as_ref().map_or(0, |l| l.staged_bytes()))
    }

    /// Whether any new entries are needed.
    pub fn is_empty(&self) -> bool {
        self.names.is_empty()
            && self.palette.is_empty()
            && self.lists.is_none()
            && self.styles.is_empty()
    }

    /// Whether a name can be written as the primary name of a new RTF font.
    pub fn can_append_font(name: &str) -> bool {
        !name.is_empty()
            && name.trim() == name
            && name.len() <= 4096
            && !name.contains(';')
            && !name.chars().any(char::is_control)
    }

    /// Select a unique existing font or append a Unicode font definition.
    ///
    /// # Errors
    /// Refuses ambiguous, unrepresentable or out-of-range selections.
    pub fn font(&mut self, mut patch: RunFormatPatch, name: &str) -> Result<RunFormatPatch, Error> {
        // Index definitions once for the entire edit, including sparse and
        // ambiguous entries. None denotes a name that cannot select one slot.
        if self.fonts.is_empty() {
            let catalog = self.source.model().font_table();
            for (id, font) in catalog.fonts().iter().enumerate() {
                if let Ok(id) = u16::try_from(id)
                    && catalog.is_defined(id)
                {
                    self.fonts
                        .entry(font.name.to_string())
                        .and_modify(|v| *v = None)
                        .or_insert(slot(id));
                }
            }
        }
        if let Some(&Some(id)) = self.fonts.get(name) {
            patch.font = Some(id);
            return Ok(patch);
        }
        if self.existing_only {
            return Err(Error::unsupported_source(
                "use a unique primary font name from the RTF font table",
            ));
        }
        if self.fonts.contains_key(name) || !Self::can_append_font(name) {
            return Err(Error::unsupported_source(
                "expected an unambiguous RTF font name without semicolons or control characters",
            ));
        }
        let layout = self.layout()?;
        let number = layout.next_font;
        let id = index(number)?;
        layout.next_font += 1;
        let _ = write!(self.names, "{{\\f{number}\\fnil");
        if name.is_ascii() {
            self.names.extend_from_slice(br"\uc1 ");
        }
        super::Writer::new(&mut self.names)
            .shared()
            .write_table_name(name)
            .map_err(|error| Error::Write(error.to_string()))?;
        self.names.extend_from_slice(b";}");
        self.fonts.insert(name.to_owned(), Some(id));
        patch.font = Some(id);
        Ok(patch)
    }

    /// Select an existing theme font without changing its fallback name or charset.
    ///
    /// # Errors
    /// Refuses a missing or ambiguous base font for a theme role.
    pub fn theme_font(
        &mut self,
        mut patch: RunFormatPatch,
        key: crate::style::Property,
        theme: crate::font::Theme,
    ) -> Result<RunFormatPatch, Error> {
        let roles = self.themes.get_or_insert_with(|| {
            let mut roles = [None; 8];
            // Word repeats each role for different code pages. Prefer
            // the ANSI base entry, then the document's default charset.
            let mut ranks = [0; 8];
            let model = self.source.model();
            let fonts = model.font_table();
            let default = model
                .default_formatting()
                .fonts
                .primary
                .and_then(|id| fonts.get(id)?.charset);
            for (i, font) in fonts.fonts().iter().enumerate() {
                let (Some(theme), Ok(id)) = (font.theme, u16::try_from(i)) else {
                    continue;
                };
                if !fonts.is_defined(id) {
                    continue;
                }
                use crate::FontCharset::{Ansi, Default};
                let rank = match font.charset {
                    None | Some(Ansi) => 3,
                    Some(Default) => 2,
                    charset if charset == default => 2,
                    _ => 1,
                };
                if let Some((best, role)) = ranks
                    .get_mut(theme as usize)
                    .zip(roles.get_mut(theme as usize))
                    && rank >= *best
                {
                    *role = if rank > *best { slot(id) } else { None };
                    *best = rank;
                }
            }
            roles
        });
        let id = roles
            .get(theme as usize)
            .copied()
            .flatten()
            .ok_or(Error::unsupported_source(
                "expected an unambiguous base theme font in the RTF font table",
            ))?;
        let i = super::scripts::key_index(key)
            .filter(|i| *i < 4)
            .ok_or(Error::unsupported_source("expected an RTF script font"))?;
        patch.scripts.themes |= 1 << i;
        patch.scripts.set(i, id.get() - 1);
        Ok(patch)
    }

    /// Select an existing or newly staged paragraph color.
    ///
    /// # Errors
    /// Refuses an exhausted palette or an invalid color table.
    pub fn color_index(&mut self, paint: Value) -> Result<u16, Error> {
        Ok(self.color(paint)?.get() - 1)
    }

    fn color(&mut self, paint: Value) -> Result<NonZeroU16, Error> {
        if self.colors.is_empty() {
            for (i, value) in self
                .source
                .colors()
                .iter()
                .take(usize::from(u16::MAX))
                .enumerate()
            {
                self.colors.entry(value).or_insert(index(i)?);
            }
        }
        if let Some(&id) = self.colors.get(&paint) {
            return Ok(id);
        }
        if self.existing_only {
            return Err(Error::unsupported_source(
                "use a color from the RTF color table",
            ));
        }
        if self.palette.is_empty() {
            let n = self.source.colors().len();
            let next = self.layout()?.next_color.max(n);
            self.layout()?.next_color = next;
            // An omitted definition denotes the consumer's automatic color.
            // Terminate a lenient trailing RGB entry before adding empty ones.
            if self.source.model().color_table().has_unterminated_entry() {
                self.palette.push(b';');
            }
            for slot in n..next {
                self.automatic(slot);
            }
            if next > n {
                self.colors.entry(Value::Automatic).or_insert(index(n)?);
            }
        }
        if let Some(&id) = self.colors.get(&paint) {
            return Ok(id);
        }
        let layout = self.layout()?;
        let id = index(layout.next_color)?;
        layout.next_color += 1;
        if let Value::Rgb(color) = paint {
            let [r, g, b] = color.rgb();
            let _ = write!(self.palette, "\\red{r}\\green{g}\\blue{b};");
        } else {
            self.automatic(usize::from(id.get() - 1));
        }
        self.colors.insert(paint, id);
        Ok(id)
    }

    // Writer reads a span of adjacent semicolons as one definition. Separate
    // empty entries with a color-neutral control scoped to the table group.
    fn automatic(&mut self, slot: usize) {
        if slot != 0 {
            self.palette.extend_from_slice(br"\uc1");
        }
        self.palette.push(b';');
    }

    /// Select a foreground, adding the color if necessary.
    ///
    /// # Errors
    /// Refuses a full palette.
    pub fn foreground(
        &mut self,
        mut patch: RunFormatPatch,
        paint: Value,
    ) -> Result<RunFormatPatch, Error> {
        patch.color = Some(self.color(paint)?);
        Ok(patch)
    }

    /// Select a highlight, adding the color if necessary.
    ///
    /// # Errors
    /// Refuses a full palette.
    pub fn highlight(
        &mut self,
        mut patch: RunFormatPatch,
        paint: Value,
    ) -> Result<RunFormatPatch, Error> {
        patch.highlight = Some(self.color(paint)?);
        Ok(patch)
    }

    /// Select an underline color.
    ///
    /// # Errors
    /// Refuses a full palette.
    pub fn underline(
        &mut self,
        mut patch: RunFormatPatch,
        paint: Value,
    ) -> Result<RunFormatPatch, Error> {
        patch.underline_color = Some(self.color(paint)?);
        Ok(patch)
    }

    /// Select a character shading background.
    ///
    /// # Errors
    /// Refuses a full palette.
    pub fn fill(
        &mut self,
        mut patch: RunFormatPatch,
        paint: Value,
    ) -> Result<RunFormatPatch, Error> {
        patch.fill = Some(self.color(paint)?);
        Ok(patch)
    }

    /// Try one assignment group. If the caller declines it or returns an
    /// error, keep only the entries requested by previous groups.
    ///
    /// # Errors
    /// Propagates the caller's admission error.
    pub fn try_stage<T, E>(
        &mut self,
        assign: impl FnOnce(&mut Self) -> Result<Option<T>, E>,
    ) -> Result<Option<T>, E> {
        let (names, palette) = (self.names.len(), self.palette.len());
        let next = self.layout.as_ref().map(|h| (h.next_font, h.next_color));
        let styles = (
            self.styles.len(),
            self.note_styles,
            self.layout.as_ref().map(|l| l.next_style),
        );
        let result = assign(self);
        if !matches!(result, Ok(Some(_)))
            && let Some(layout) = &mut self.layout
        {
            self.styles.truncate(styles.0);
            self.note_styles = styles.1;
            if let Some(next) = styles.2 {
                layout.next_style = next;
            }
            if names != self.names.len() {
                self.names.truncate(names);
                if let Some((font, _)) = next {
                    self.fonts
                        .retain(|_, id| id.is_none_or(|id| usize::from(id.get()) <= font));
                    layout.next_font = font;
                } else {
                    self.fonts.clear();
                }
            }
            if palette != self.palette.len() {
                self.palette.truncate(palette);
                if let Some((_, color)) = next {
                    let count = if palette == 0 {
                        self.source.colors().len()
                    } else {
                        color
                    };
                    self.colors.retain(|_, id| usize::from(id.get()) <= count);
                    layout.next_color = color;
                } else {
                    self.colors.clear();
                }
            }
            if next.is_none() {
                self.layout = None;
            }
        }
        result
    }

    /// The source with the new fonts and colors in its tables.
    ///
    /// # Errors
    /// Refuses a source whose tables cannot be extended.
    pub fn extend(self) -> Result<Package, Error> {
        self.splice(Vec::new())
    }

    // Place the header before body controls even when the first run starts
    // exactly where a new table is inserted. Stable sorting keeps that order.
    pub(super) fn splice(
        mut self,
        changes: Vec<(std::ops::Range<usize>, Vec<u8>)>,
    ) -> Result<Package, Error> {
        self.layout()?;
        let layout = self.layout.ok_or(Error::Internal("missing RTF header"))?;
        let mut inserts = Vec::new();
        for (end, at, word, mut entries) in [
            (
                layout.font_end,
                layout.font_at,
                br"{\fonttbl".as_slice(),
                self.names,
            ),
            (
                layout.color_end,
                layout.color_at,
                br"{\colortbl".as_slice(),
                self.palette,
            ),
            (
                layout.style_end,
                layout.color_end.map_or(layout.color_at, |end| end + 1),
                br"{\stylesheet".as_slice(),
                self.styles,
            ),
        ] {
            if entries.is_empty() {
                continue;
            }
            let offset = end.unwrap_or(at);
            if end.is_none() {
                entries.splice(..0, word.iter().copied());
                entries.push(b'}');
            }
            inserts.push((offset..offset, entries));
        }
        if let Some(lists) = self.lists {
            lists.splice(&layout, &mut inserts)?;
        }
        let tables_only = changes.is_empty();
        inserts.extend(changes);
        inserts.sort_by_key(|(range, _)| range.start);
        let source = &self.source;
        let bytes = source
            .source_bytes()
            .ok_or(Error::unsupported_source("missing RTF source"))?;
        let output = super::splice_body_ranges(bytes, &inserts, source.limits())?;
        let next = Package::from_bytes_with_options(&output, source.options())?;
        if (tables_only && !super::same_source_runs(source, &next))
            || !same_resources(source, &next)
            || !self.fonts.iter().all(|(name, id)| {
                id.is_none_or(|id| {
                    next.fonts()
                        .resolve(id.get() - 1)
                        .is_some_and(|f| f.name() == name)
                })
            })
            || !self
                .colors
                .iter()
                .all(|(color, id)| next.colors().resolve(id.get() - 1) == Some(*color))
        {
            return Err(Error::unsupported_source(
                "RTF resource additions failed readback",
            ));
        }
        Ok(next)
    }

    /// Publish run formatting and table additions in the same source splice.
    /// Other edits retain their own publication and validation rules.
    ///
    /// # Errors
    /// Returns the native refusal for invalid resources, limits or readback.
    pub fn commit_runs(self, mut edit: Edit) -> Result<Commit, Error> {
        if self.is_empty()
            || !edit.marks.is_empty()
            || edit.operations.is_empty()
            || !edit.operations.iter().all(|op| {
                matches!(
                    op,
                    super::Operation::RunFormat {
                        text_after: None,
                        text_before: None,
                        ..
                    }
                )
            })
        {
            return self.commit(edit, Edit::commit);
        }
        if !edit.source.same_snapshot(&self.source) {
            return Err(Error::PatchConflict);
        }
        edit.ensure_operation_room_for(0)?;
        edit.charge_replacement(self.staged_bytes())?;
        let count = edit.operations.len();
        super::commit_body_run_formats(edit, count, Some(self))
    }

    /// Publish a run or formatted paragraph edit with its table additions.
    ///
    /// # Errors
    /// Refuses a different source, invalid entries or a failed native edit.
    pub fn commit(
        self,
        edit: Edit,
        publish: impl FnOnce(Edit) -> Result<Commit, Error>,
    ) -> Result<Commit, Error> {
        let mut publish = Some(publish);
        self.publish(edit, &mut |edit| {
            let publish = publish
                .take()
                .ok_or(Error::Internal("RTF publication repeated"))?;
            publish(edit)
        })
    }

    // Share the source and endpoint checks across run and paragraph edits.
    #[inline(never)]
    fn publish(
        self,
        mut edit: Edit,
        publish: &mut dyn FnMut(Edit) -> Result<Commit, Error>,
    ) -> Result<Commit, Error> {
        if !edit.source.same_snapshot(&self.source) {
            return Err(Error::PatchConflict);
        }
        if self.is_empty() {
            return publish(edit);
        }
        edit.charge_replacement(self.staged_bytes())?;
        let before = self.source.clone();
        edit.source = self.extend()?;
        let expanded = edit.source.clone();
        let mut result = publish(edit)?;
        if !result.patch.before.same_snapshot(&expanded) || !result.diagnostics.changed {
            return Err(Error::unsupported_source(
                "no matching RTF edit for resource additions",
            ));
        }
        result.patch.before = before;
        Ok(result)
    }
}

// Raw run equality alone cannot detect a previously dangling reference
// resolving to a new font or RGB color. Missing colors are automatic.
fn same_resources(before: &Package, after: &Package) -> bool {
    for run in before.body().runs() {
        let raw = run.format().raw();
        for id in [Some(raw.font_ref), raw.associated.font_ref]
            .into_iter()
            .flatten()
            .chain(raw.script_fonts.into_iter().flatten().map(|n| n.get() - 1))
        {
            if before.fonts().resolve(id).map(|f| f.name())
                != after.fonts().resolve(id).map(|f| f.name())
            {
                return false;
            }
        }
        for id in [
            Some(raw.color_ref),
            raw.background_color,
            raw.highlight_color,
            raw.underline_color,
            raw.associated.color_ref,
            raw.character_border.map(|b| b.color_ref),
            raw.character_shading.and_then(|s| s.foreground_color),
            raw.character_shading.and_then(|s| s.background_color),
        ]
        .into_iter()
        .flatten()
        {
            if before.colors().resolve(id).and_then(Value::color)
                != after.colors().resolve(id).and_then(Value::color)
            {
                return false;
            }
        }
    }
    true
}
