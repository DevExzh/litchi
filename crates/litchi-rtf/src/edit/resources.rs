//! Append-only font and color selections for one source-bound edit.

use super::{Commit, Edit, Error, Package, RunFormatPatch, header, slot};
use crate::color::Value;
use std::collections::HashMap;
use std::io::Write as _;
use std::num::NonZeroU16;

/// Resource additions shared by the run patches of a single RTF transaction.
pub struct RunTables {
    pub(super) source: Package,
    layout: Option<header::InfoLayout>,
    fonts: HashMap<String, NonZeroU16>,
    colors: HashMap<Value, NonZeroU16>,
    names: Vec<u8>,
    palette: Vec<u8>,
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
            layout: None,
            fonts: HashMap::new(),
            colors: HashMap::new(),
            names: Vec::new(),
            palette: Vec::new(),
        }
    }

    fn layout(&mut self) -> Result<&header::InfoLayout, Error> {
        if self.layout.is_none() {
            let bytes = self
                .source
                .source_bytes()
                .ok_or(Error::unsupported_source("missing RTF source"))?;
            self.layout = Some(header::layout(bytes)?);
        }
        self.layout
            .as_ref()
            .ok_or(Error::Internal("missing RTF header"))
    }

    /// Bytes of new font and color definitions staged for this document.
    pub fn staged_bytes(&self) -> usize {
        self.names.len().saturating_add(self.palette.len())
    }

    /// Whether any new entries are needed.
    pub fn is_empty(&self) -> bool {
        self.names.is_empty() && self.palette.is_empty()
    }

    /// Whether a name can be written as the primary name of a new RTF font.
    pub fn can_append_font(name: &str) -> bool {
        name.trim() == name
            && name.len() <= 4096
            && !name.contains(';')
            && !name.chars().any(char::is_control)
    }

    /// Select a unique existing font or append a Unicode font definition.
    ///
    /// # Errors
    /// Refuses ambiguous, unrepresentable or out-of-range selections.
    pub fn font(&mut self, mut patch: RunFormatPatch, name: &str) -> Result<RunFormatPatch, Error> {
        if let Some(existing) = patch.with_font(&self.source, name) {
            return Ok(existing);
        }
        if let Some(&id) = self.fonts.get(name) {
            patch.font = Some(id);
            return Ok(patch);
        }
        if !matches!(self.source.fonts().find(name), Ok(None)) || !Self::can_append_font(name) {
            return Err(Error::unsupported_source(
                "expected an unambiguous RTF font name without semicolons or control characters",
            ));
        }
        let number = self.layout()?.next_font + self.fonts.len();
        let id = index(number)?;
        let _ = write!(self.names, "{{\\f{number}\\fnil\\uc1 ");
        super::Writer::new(&mut self.names)
            .write_text(name)
            .map_err(|error| Error::Write(error.to_string()))?;
        self.names.extend_from_slice(b";}");
        self.fonts.insert(name.to_owned(), id);
        patch.font = Some(id);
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
        if let Some(id) = RunFormatPatch::color_slot(&self.source, paint) {
            return Ok(id);
        }
        let n = self.source.colors().len();
        if self.palette.is_empty() {
            if n == 0 {
                // Preserve the implicit foreground of every unedited run.
                self.palette.push(b';');
                self.colors.insert(Value::Automatic, index(0)?);
            } else if self.source.model().color_table().has_unterminated_entry() {
                self.palette.push(b';');
            }
        }
        if let Some(&id) = self.colors.get(&paint) {
            return Ok(id);
        }
        let id = index(n + self.colors.len())?;
        if let Value::Rgb(color) = paint {
            let [r, g, b] = color.rgb();
            let _ = write!(self.palette, "\\red{r}\\green{g}\\blue{b}");
        }
        self.palette.push(b';');
        self.colors.insert(paint, id);
        Ok(id)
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

    pub(super) fn extend(mut self) -> Result<Package, Error> {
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
        inserts.sort_by_key(|(range, _)| range.start);
        let source = &self.source;
        let bytes = source
            .source_bytes()
            .ok_or(Error::unsupported_source("missing RTF source"))?;
        let output = super::splice_body_ranges(bytes, &inserts, source.limits())?;
        let next = Package::from_bytes_with_options(&output, source.options())?;
        if !super::same_source_runs(source, &next)
            || !self.fonts.iter().all(|(name, id)| {
                next.fonts()
                    .resolve(id.get() - 1)
                    .is_some_and(|f| f.name() == name)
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

    /// Publish a run or formatted paragraph edit with its table additions.
    ///
    /// # Errors
    /// Refuses a different source, invalid entries or a failed native edit.
    pub fn commit(
        self,
        mut edit: Edit,
        publish: impl FnOnce(Edit) -> Result<Commit, Error>,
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
