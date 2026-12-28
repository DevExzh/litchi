use super::{
    Error, RecordType, Refusal, Result, TextRuns, drawing_payload, find_ppt_record, local_ruler,
    outline_owners, outline_reference, paragraphs, record_type, rewrite_textbox,
};

/// The ruler belongs to the shape's ClientTextbox even when the
/// corresponding text and formatting live in the slide-list outline.
pub(crate) fn rewrite_ruler(
    slide: &[u8],
    shape_id: u32,
    body: &TextRuns,
    defaults: &crate::slide_order::effective::Defaults<'_>,
    paragraph: Option<&std::ops::Range<usize>>,
    offsets: (Option<i16>, Option<i16>),
    tabs: Option<&[crate::TextTabStop]>,
) -> Result<Option<Vec<u8>>> {
    let (margin, indent) = offsets;
    if let Some(index) = outline_reference(slide, shape_id)? {
        let drawing = find_ppt_record(slide, RecordType::PPDrawing as u16, 0)?
            .ok_or(Error::Refused(Refusal::ShapeNotFound))?;
        if outline_owners(drawing_payload(drawing)?, index, 0)? != 1 {
            return Err(Error::Refused(Refusal::AmbiguousTextbox));
        }
    }
    if body.unknown_levels {
        return Err(Error::Refused(Refusal::UnsupportedDependency));
    }
    let styles = defaults.text(body.text_type);
    let mut selected = 0u8;
    let mut others = 0u8;
    for (index, (_, range)) in paragraphs(body.text()).enumerate() {
        let para = body.paragraph_style_at(range.start);
        let level = para.map_or(0, |(l, _)| l);
        if level > 4 {
            return Err(Error::Refused(Refusal::DependencyClosure));
        }
        if paragraph.is_none_or(|r| r.contains(&index)) {
            // Some producers place master-only offsets in a TextPFRun.
            // A ruler must not compete with those local overrides.
            if para.is_some_and(|(_, pf)| {
                pf.left_margin().is_some()
                    || pf.indent().is_some()
                    || (tabs.is_some() && pf.tab_stops().is_some())
            }) {
                return Err(Error::Refused(Refusal::UnsupportedDependency));
            }
            selected |= 1 << level;
        } else {
            others |= 1 << level;
        }
    }
    if selected == 0 || selected & others != 0 || tabs.is_some() && others != 0 {
        return Err(Error::Refused(Refusal::DependencyClosure));
    }
    rewrite_textbox(slide, shape_id, &|records| {
        let original = local_ruler(records)?;
        let mut ruler = match original.as_ref() {
            Some(r) => r.clone(),
            None => crate::TextRuler::parse(&[0; 4])?,
        };
        if let Some(stops) = tabs {
            // [MS-PPT] TextPFRun forbids the tabStops mask. The single
            // TextRulerAtom belongs to all levels of this ClientTextbox.
            ruler.tab_stops_present = true;
            ruler.mask |= 4;
            ruler.tab_stops = stops.to_vec();
        }
        for (i, entry) in ruler.levels.iter_mut().enumerate() {
            if selected & (1 << i) == 0 || (margin.is_none() && indent.is_none()) {
                continue;
            }
            let (left, first) = styles.offsets(i as u16);
            let old = entry.left_margin.unwrap_or(left);
            let old_first = entry.indent.unwrap_or(first);
            let new = margin.unwrap_or(old);
            let relative = indent.map_or(i32::from(old_first) - i32::from(old), i32::from);
            let first = i16::try_from(i32::from(new) + relative)
                .ok()
                .filter(|&v| v >= 0)
                .ok_or(Error::Refused(Refusal::UnsupportedDependency))?;
            if old != new {
                entry.left_margin = Some(new);
            }
            if first != old_first {
                entry.indent = Some(first);
            }
        }
        let encoded = ruler.encode_record()?;
        let mut out = Vec::new();
        for record in records {
            if record_type(record)? == RecordType::TextRulerAtom as u16 {
                if original
                    .as_ref()
                    .ok_or(Error::Refused(Refusal::DependencyClosure))?
                    .encode_record()?
                    != *record
                {
                    return Err(Error::Refused(Refusal::DependencyClosure));
                }
                out.extend_from_slice(&encoded);
            } else {
                out.extend_from_slice(record);
            }
        }
        if original.is_none() {
            if encoded.len() == 12 {
                return Ok(None);
            }
            out.extend_from_slice(&encoded);
        }
        Ok(Some(out))
    })
}

impl TextRuns {
    /// Explicit tab stops shared by all paragraphs of this text body.
    #[must_use]
    pub fn tab_stops(&self) -> Option<&[crate::TextTabStop]> {
        let ruler = self.ruler.as_ref()?;
        ruler.tab_stops_present.then_some(&ruler.tab_stops)
    }
}
