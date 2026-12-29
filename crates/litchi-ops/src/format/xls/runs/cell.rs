//! The cell-level array uses the same admissions as individual run nodes.

use super::super::{
    Xls,
    feature_write::native,
    node::{CellState, styles},
    write::{self, WriteCommit},
};
use super::{K, PROPS, TABLE, admit, font_value};
use crate::node::Value;
use crate::registry::{Access, Operation};
use crate::transaction::SemanticLimits;
use crate::value::Color;
use crate::{Code, Error, Props, Result};
use litchi_core::sheet::CellValue;
use litchi_xls::sheet_features::edit::{CellAppearance, FontChange, RichCell};

#[derive(Clone, Debug)]
pub(in crate::format::xls) struct Runs {
    pub key: String,
    pub format: Option<Box<CellAppearance>>,
    pub spans: Vec<(String, FontChange)>,
}

fn unsupported(key: &str, index: usize, reason: &str) -> Error {
    Error::new(
        Code::UnsupportedProperty,
        format!(
            "the cell text was not set because run {} is unsupported ({reason})",
            index + 1
        ),
    )
    .with_property_wire(key)
}

impl Runs {
    pub(in crate::format::xls) fn parse(
        key: &str,
        raw: &str,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        let invalid = || {
            Error::new(
                Code::InvalidValue,
                "runs must be a nonempty JSON array of objects with text",
            )
            .with_property_wire(key)
        };
        let list: Vec<Props<'_>> = serde_json::from_str(raw).map_err(|_| invalid())?;
        if list.is_empty() {
            return Err(invalid());
        }
        let mut spans = Vec::with_capacity(list.len());
        let mut units = 0;
        for (i, props) in list.into_iter().enumerate() {
            let (text, font) = admit(&props, Operation::Add, limits).map_err(|e| {
                if e.code() == Code::UnsupportedProperty {
                    unsupported(key, i, e.message())
                } else {
                    e.with_property_wire(key)
                }
            })?;
            let text = text.filter(|s| !s.is_empty()).ok_or_else(invalid)?;
            units += text.encode_utf16().count();
            if units > 32767 {
                return Err(Error::new(
                    Code::InvalidValue,
                    "XLS cell text exceeds 32767 UTF-16 units",
                )
                .with_property_wire(key));
            }
            spans.push((text, font));
        }
        Ok(Self {
            key: key.to_owned(),
            format: None,
            spans,
        })
    }

    pub(in crate::format::xls) fn bytes(&self) -> usize {
        self.spans
            .iter()
            .map(|(s, f)| {
                size_of::<(String, FontChange)>() + s.len() + f.name.as_ref().map_or(0, String::len)
            })
            .sum()
    }
}

pub(in crate::format::xls) fn publish(
    file: &Xls,
    commit: litchi_xls::Commit,
    cells: &[RichCell<'_>],
    format: Option<&CellAppearance>,
    key: &str,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let bytes = commit.patch().retained_bytes();
    if bytes > limits.max_snapshot_bytes() {
        return Err(write::snapshot_limit(bytes, limits.max_snapshot_bytes()));
    }
    let result = commit.with_text_runs(cells, format).map_err(|e| {
        let e = native(e);
        let palette_error = e.message().contains("font color is outside");
        if palette_error
            && let [cell] = cells
            && let Ok(styles) = styles(file)
            && let Some(i) = cell.runs.iter().position(|(_, font)| {
                font.color
                    .is_some_and(|c| !styles.palette.palette_colors().contains(&c))
            })
        {
            return unsupported(key, i, e.message());
        }
        if matches!(
            e.code(),
            Code::UnsupportedCapability | Code::DocumentProtected
        ) || palette_error
        {
            Error::new(Code::UnsupportedProperty, e.message().to_owned()).with_property_wire(key)
        } else {
            e.with_property_wire(key)
        }
    })?;
    let mut changes = write::table_cells::Changes::default();
    for c in cells {
        changes.track(file, c.sheet, c.cell)?;
    }
    changes.finish(file.publish_features(result, limits)?, Some(key), limits)
}

/// Run font properties are relative to the current XF. The font budget
/// is shared by the whole workbook, including fonts used by ordinary XFs.
#[derive(Default)]
pub(crate) struct ReplayFonts {
    pub(crate) properties: Vec<Vec<u8>>,
    reserved: Vec<bool>,
    used: usize,
}

impl ReplayFonts {
    fn admit(&mut self, index: usize, styles: &super::super::style::Styles<'_>) -> bool {
        // A fresh workbook has four FONT records and no logical index 4.
        const LIMIT: usize = litchi_xls::writer::book::MAX_FONTS - 4;
        if styles.fonts.len() <= LIMIT {
            return true;
        }
        if self.reserved.is_empty() {
            self.reserved
                .resize(litchi_xls::writer::book::MAX_FONTS + 1, false);
            for xf in styles.formatting.extended_formats() {
                if let Some(slot) = self.reserved.get_mut(usize::from(xf.font_index()))
                    && !std::mem::replace(slot, true)
                {
                    self.used += 1;
                }
            }
        }
        if !self.reserved[index] {
            if self.used >= LIMIT {
                return false;
            }
            self.reserved[index] = true;
            self.used += 1;
        }
        true
    }
}

pub(in crate::format::xls) fn json(
    file: &Xls,
    state: CellState<'_>,
    mut cache: Option<&mut ReplayFonts>,
) -> Option<String> {
    let CellState::Stored(cell) = state else {
        return None;
    };
    let CellValue::String(text) = cell.value else {
        return None;
    };
    let spans = super::cell_spans(file, cell, text).ok()?;
    if spans.is_empty() {
        return None;
    }
    let styles = styles(file).ok()?;
    let base = styles
        .formatting
        .effective_extended_format(cell.xf)
        .and_then(|xf| styles.font(xf.font_index()));
    let mut json = Vec::with_capacity(text.len() + 20 * spans.len());
    json.push(b'[');
    for (part, id) in spans {
        if cache.is_some() && write::validate_cell_text(part).is_err() {
            return None;
        }
        if json.len() > 1 {
            json.push(b',');
        }
        json.extend_from_slice(br#"{"text":"#);
        serde_json::to_writer(&mut json, part).ok()?;
        // A run inherits its cell font. Only emit overrides so the array
        // does not repeat an entire font for every short text span.
        if base.is_some_and(|font| font.index() == id) {
            json.push(b'}');
            continue;
        }
        let start = json.len();
        if let Some(cache) = cache.as_deref_mut() {
            let index = usize::from(id);
            if index > litchi_xls::writer::book::MAX_FONTS || !cache.admit(index, &styles) {
                return None;
            }
            let fonts = &mut cache.properties;
            if fonts.len() <= index {
                fonts.resize_with(index + 1, Vec::new);
            }
            if !fonts[index].is_empty() {
                json.extend_from_slice(&fonts[index]);
                continue;
            }
        }
        let font = styles.font(id)?;
        let color = font
            .color(styles.palette)
            .map(|c| Color::rgb(c.red(), c.green(), c.blue()));
        if cache.is_some()
            && (!FontChange::is_valid_name(font.name())
                || !(20..=8191).contains(&font.height_twips())
                || color.is_some_and(|c| !super::super::default_palette_color(c)))
        {
            return None;
        }
        for (i, prop) in PROPS.iter().enumerate().skip(1) {
            let Some(Access::SetAndAdd(key)) = TABLE.access(i) else {
                continue;
            };
            if base.is_some_and(|parent| match key {
                K::Font => font.name() == parent.name(),
                K::Size => font.height_twips() == parent.height_twips(),
                K::Color => font.color_index() == parent.color_index(),
                _ => false,
            }) {
                continue;
            }
            let Some(value) = font_value(font, color, key).or_else(|| {
                let base = base?;
                match key {
                    K::Bold if base.is_bold() => Some(Value::Bool(false)),
                    K::Italic if base.is_italic() => Some(Value::Bool(false)),
                    K::Strike if base.is_struck_out() => Some(Value::Bool(false)),
                    K::Underline if base.underline() != litchi_xls::FontUnderline::None => {
                        Some(Value::Token("none"))
                    },
                    K::Superscript
                        if font.escapement() == litchi_xls::FontEscapement::Normal
                            && base.escapement() != font.escapement() =>
                    {
                        Some(Value::Bool(false))
                    },
                    _ => None,
                }
            }) else {
                continue;
            };
            json.extend_from_slice(b",\"");
            json.extend_from_slice(prop.name.as_bytes());
            json.extend_from_slice(b"\":");
            value
                .serialize_typed(Some(prop.ty), &mut serde_json::Serializer::new(&mut json))
                .ok()?;
        }
        json.push(b'}');
        if let Some(fonts) = cache.as_deref_mut() {
            fonts.properties[usize::from(id)].extend_from_slice(&json[start..]);
        }
    }
    json.push(b']');
    String::from_utf8(json).ok()
}
