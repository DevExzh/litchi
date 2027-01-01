//! Retained composition storage, including heap payloads outside the records.
use super::model::*;
use crate::{Error, FileFormat, Result};
use litchi_core::Metadata;

pub(super) struct Budget {
    pub(super) used: usize,
    format: FileFormat,
    #[cfg(feature = "rtf")]
    render_pixels: u64,
    #[cfg(feature = "rtf")]
    render_bytes: usize,
}

impl Budget {
    pub(super) fn new(format: FileFormat) -> Self {
        Self {
            used: 0,
            format,
            // About forty photographs of twelve megapixels.
            #[cfg(feature = "rtf")]
            render_pixels: 1024 * 1024 * 1024,
            #[cfg(feature = "rtf")]
            render_bytes: 64 * 1024 * 1024,
        }
    }

    /// Take the pixels of a picture that is drawn again. Small files can
    /// hold many huge pictures, so all of them share one allowance.
    #[cfg(feature = "rtf")]
    pub(super) fn render(&mut self, pixels: u64) -> bool {
        let left = self.render_pixels.checked_sub(pixels);
        self.render_pixels = left.unwrap_or(self.render_pixels);
        left.is_some()
    }

    /// Take the bytes by which drawn pictures exceed their sources.
    #[cfg(feature = "rtf")]
    pub(super) fn grow(&mut self, bytes: usize) -> bool {
        let left = self.render_bytes.checked_sub(bytes);
        self.render_bytes = left.unwrap_or(self.render_bytes);
        left.is_some()
    }

    pub(super) fn charge(&mut self, bytes: usize) -> Result<()> {
        let observed = self.used.saturating_add(bytes);
        self.check(observed)?;
        self.used = observed;
        Ok(())
    }

    fn check(&self, observed: usize) -> Result<()> {
        match self.format {
            #[cfg(feature = "odt")]
            FileFormat::Odt => litchi_odf_common::SemanticLimits::DEFAULT
                .check_usize(litchi_odf_common::SemanticLimitKind::ContentBytes, observed)
                .map_err(|e| Error::read(self.format, e))?,
            #[cfg(feature = "rtf")]
            FileFormat::Rtf => {
                let limit = litchi_rtf::read::SourceLimits::DEFAULT_MAX_DECOMPRESSED_BYTES;
                if observed > limit {
                    return Err(Error::read(
                        self.format,
                        litchi_rtf::Error::LimitExceeded {
                            resource: "Word composition bytes",
                            observed,
                            limit,
                        },
                    ));
                }
            },
            _ => unreachable!("Word interchange reader"),
        }
        Ok(())
    }

    // A one-run paragraph needs only one slot, including in each copied cell.
    // Grow subsequent buffers geometrically, charging their spare capacity.
    pub(super) fn reserve<T>(&mut self, vec: &mut Vec<T>, extra: usize) -> Result<()> {
        let needed = vec.len().saturating_add(extra);
        if needed > vec.capacity() {
            let capacity = self.growth(vec.capacity(), needed, size_of::<T>())?;
            vec.try_reserve_exact(capacity - vec.len())
                .map_err(|source| {
                    Error::read(
                        self.format,
                        litchi_core::Error::Allocation {
                            resource: "Word composition records",
                            source,
                        },
                    )
                })?;
            self.charge((vec.capacity() - capacity).saturating_mul(size_of::<T>()))?;
        }
        Ok(())
    }

    pub(super) fn insert<K: Eq + std::hash::Hash, V>(
        &mut self,
        map: &mut std::collections::HashMap<K, V>,
        key: K,
        value: V,
    ) -> Result<Option<V>> {
        if map.len() == map.capacity() && !map.contains_key(&key) {
            // Include empty buckets and control bytes in the table footprint.
            // HashMap reports usable capacity, with at least one empty bucket.
            let storage = |capacity: usize| {
                if capacity == 0 {
                    return 0;
                }
                let buckets = capacity
                    .saturating_add(1)
                    .checked_next_power_of_two()
                    .unwrap_or(usize::MAX);
                buckets
                    .saturating_mul(size_of::<(K, V)>().saturating_add(1))
                    .saturating_add(32 + align_of::<(K, V)>())
            };
            let old = storage(map.capacity());
            let next = map.capacity().saturating_mul(2).max(3);
            self.check(self.used.saturating_add(storage(next).saturating_sub(old)))?;
            map.try_reserve(1).map_err(|source| {
                Error::read(
                    self.format,
                    litchi_core::Error::Allocation {
                        resource: "Word story index",
                        source,
                    },
                )
            })?;
            self.charge(storage(map.capacity()).saturating_sub(old))?;
        }
        Ok(map.insert(key, value))
    }

    /// Keep font table classifications even for faces used only by a style.
    pub(super) fn font(
        &mut self,
        table: &mut litchi_docx::font::Table,
        face: litchi_docx::font::Font,
        rec: &mut crate::report::Recorder<'_>,
    ) -> Result<()> {
        use crate::report::{Category, Location, Reason};
        use litchi_docx::font::{Font, Limits};
        if let Ok(Some(first)) = table.get(face.name()) {
            if *first != face {
                rec.degraded(Category::Fonts, Location::Document, Reason::Approximated)?;
            }
            return Ok(());
        }
        if table.len() >= Limits::DEFAULT.fonts() {
            return rec.dropped(
                Category::Fonts,
                Location::Document,
                Reason::NotRepresentable,
            );
        }
        let old = table.capacity();
        self.charge(face.name().len() + face.alt().map_or(0, str::len))?;
        if old == table.len() {
            self.check(self.used.saturating_add(old.max(4) * size_of::<Font>()))?;
        }
        if table.add(face).is_err() {
            return rec.dropped(
                Category::Fonts,
                Location::Document,
                Reason::NotRepresentable,
            );
        }
        self.charge((table.capacity() - old) * size_of::<Font>())
    }

    pub(super) fn reserve_text(&mut self, text: &mut String, extra: usize) -> Result<()> {
        let needed = text.len().saturating_add(extra);
        if needed > text.capacity() {
            let capacity = self.growth(text.capacity(), needed, 1)?;
            text.try_reserve_exact(capacity - text.len())
                .map_err(|source| {
                    Error::read(
                        self.format,
                        litchi_core::Error::Allocation {
                            resource: "Word composition text",
                            source,
                        },
                    )
                })?;
            self.charge(text.capacity() - capacity)?;
        }
        Ok(())
    }

    fn growth(&mut self, old: usize, needed: usize, width: usize) -> Result<usize> {
        let target = old.saturating_mul(2).max(needed);
        if target > needed && self.charge((target - old).saturating_mul(width)).is_ok() {
            return Ok(target);
        }
        self.charge((needed - old).saturating_mul(width))?;
        Ok(needed)
    }

    pub(super) fn push_inline(&mut self, out: &mut Vec<Inline>, item: Inline) -> Result<()> {
        self.reserve(out, 1)?;
        self.charge(inline_heap(&item))?;
        out.push(item);
        Ok(())
    }

    pub(super) fn text(&mut self, out: &mut Vec<Inline>, s: &str, p: &RunProps) -> Result<()> {
        self.append(out, s.len(), p, |text| text.push_str(s))
    }

    #[cfg(feature = "odt")]
    pub(super) fn spaces(
        &mut self,
        out: &mut Vec<Inline>,
        count: usize,
        p: &RunProps,
    ) -> Result<()> {
        self.append(out, count, p, |text| {
            text.extend(std::iter::repeat_n(' ', count))
        })
    }

    fn append(
        &mut self,
        out: &mut Vec<Inline>,
        len: usize,
        p: &RunProps,
        fill: impl FnOnce(&mut String),
    ) -> Result<()> {
        if len == 0 {
            return Ok(());
        }
        if let Some(Inline::Text { text, props }) = out.last_mut()
            && props == p
        {
            self.reserve_text(text, len)?;
            fill(text);
        } else {
            self.reserve(out, 1)?;
            self.charge(run_heap(p))?;
            let mut text = String::new();
            self.reserve_text(&mut text, len)?;
            fill(&mut text);
            out.push(Inline::Text {
                text,
                props: p.clone(),
            });
        }
        Ok(())
    }
}

pub(super) fn run_heap(p: &RunProps) -> usize {
    [
        &p.fonts.ascii,
        &p.fonts.high_ansi,
        &p.fonts.east_asia,
        &p.fonts.complex_script,
    ]
    .into_iter()
    .flatten()
    .map(String::capacity)
    .sum::<usize>()
    .saturating_add(p.revision.as_ref().map_or(0, |r| r.author.capacity()))
}

pub(super) fn para_heap(p: &ParaProps) -> usize {
    p.tabs.capacity().saturating_mul(size_of::<TabStop>())
}

pub(super) fn inline_heap(i: &Inline) -> usize {
    let payload = match i {
        Inline::Text { text, .. } | Inline::TextBox { text, .. } => text.capacity(),
        Inline::FieldCode { code, .. } => code.capacity(),
        Inline::Symbol { font, .. } => font.capacity(),
        Inline::Equation { latex, .. } => latex.capacity(),
        Inline::BookmarkStart { name, .. } => name.capacity(),
        Inline::Picture(p) => p.description.as_ref().map_or(0, String::capacity),
        Inline::Tab(_)
        | Inline::Break { .. }
        | Inline::NoBreakHyphen(_)
        | Inline::SoftHyphen(_)
        | Inline::FieldBegin(_)
        | Inline::FieldSeparator(_)
        | Inline::FieldEnd(_)
        | Inline::BookmarkEnd { .. }
        | Inline::NoteReference { .. }
        | Inline::NoteMark { .. }
        | Inline::CommentStart { .. }
        | Inline::CommentEnd { .. }
        | Inline::CommentReference { .. } => 0,
    };
    payload.saturating_add(super::inline_props(i).map_or(0, run_heap))
}

pub(super) fn style_bytes(s: &Style) -> usize {
    size_of::<Style>()
        + s.id.capacity()
        + s.name.capacity()
        + run_heap(&s.run)
        + para_heap(&s.paragraph)
}

pub(super) fn level_bytes(l: &ListLevel) -> usize {
    size_of::<ListLevel>()
        + run_heap(&l.run)
        + para_heap(&l.paragraph)
        + l.text.capacity() * size_of::<LevelText>()
        + l.text
            .iter()
            .map(|v| match v {
                LevelText::Literal(s) => s.capacity(),
                LevelText::Level(_) => 0,
            })
            .sum::<usize>()
}

pub(super) fn metadata_bytes(m: &Metadata) -> usize {
    [
        &m.title,
        &m.subject,
        &m.author,
        &m.description,
        &m.identifier,
        &m.language,
        &m.template,
        &m.last_modified_by,
        &m.revision,
        &m.application,
        &m.category,
        &m.company,
        &m.manager,
        &m.content_status,
        &m.content_type,
        &m.version,
        &m.hyperlink_base,
    ]
    .into_iter()
    .flatten()
    .map(String::capacity)
    .sum::<usize>()
        + m.keywords.capacity() * size_of::<String>()
        + m.keywords.iter().map(String::capacity).sum::<usize>()
}
