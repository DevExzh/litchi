//! Reserve BIFF8 palette entries before changing any XF or font.

use super::{CellAppearance, Color, Globals, Result, Styles, stream, u16_at};
use crate::chart::wire::{
    AREA_FORMAT, CHART, CHART_FORMAT, DATA_FORMAT, LINE_FORMAT, MARKER_FORMAT, SERIES, TEXT, TICK,
};

/// The reserved entries, then the series and the most points of the current chart.
#[derive(Default)]
struct Used(u64, u16, u16);

impl Used {
    fn reserve(&mut self, index: u16) {
        self.0 |= 1u64.checked_shl(index.into()).unwrap_or(0);
    }

    // Excel paints automatic series with the entries from 24 and draws their
    // lines with the entries from 32. Both continue at entry 8 after the last.
    fn automatic(&mut self, series: u16) {
        for first in [16, 24] {
            self.reserve(8 + (first + series % 56) % 56);
        }
    }

    fn number_format(&mut self, code: &str) {
        for field in code.split('[').skip(1) {
            if let Some((field, _)) = field.split_once(']')
                && field
                    .get(..5)
                    .is_some_and(|s| s.eq_ignore_ascii_case("color"))
                && let Ok(n @ 1..=56) = field[5..].trim().parse::<u16>()
            {
                self.reserve(n + 7);
            }
        }
    }

    fn extended(&mut self, props: &crate::XfProperties) {
        use crate::XfProperty as P;
        for prop in props.properties() {
            let color = match prop {
                P::ForegroundColor(c) | P::BackgroundColor(c) | P::TextColor(c) => *c,
                P::GradientStop(stop) => stop.color(),
                P::LeftBorder(b)
                | P::RightBorder(b)
                | P::TopBorder(b)
                | P::BottomBorder(b)
                | P::DiagonalBorder(b)
                | P::HorizontalBorder(b)
                | P::VerticalBorder(b) => b.color(),
                _ => continue,
            };
            if let crate::XfColorSource::Indexed(index) = color.source() {
                self.reserve(index.into());
            }
        }
    }

    // Opaque differential formats may pack adjacent 7-bit fill and border colors.
    fn packed(&mut self, data: &[u8]) {
        for w in data.windows(2) {
            let bits = u16_at(w, 0);
            for shift in [0, 6, 7] {
                self.reserve((bits >> shift) & 0x7f);
            }
        }
    }

    fn record(&mut self, kind: u16, data: &[u8]) {
        match kind {
            stream::CF | stream::CF12 | stream::CF_EX => {
                // Only the DXFN contains packed color indices. Its adjacent
                // formula tokens can contain any byte sequence.
                let block = if kind == stream::CF {
                    data.get(6..)
                } else {
                    let at = if kind == stream::CF12 {
                        18
                    } else if data.get(25) == Some(&1) {
                        26
                    } else {
                        return;
                    };
                    let size = stream::u32_at(data, at) as usize;
                    if size == 0 {
                        if matches!(data.get(12), Some(3 | 4)) {
                            for color in data.windows(16) {
                                if stream::u32_at(color, 0) == 1 {
                                    self.reserve(u16_at(color, 4));
                                }
                            }
                        }
                        return;
                    }
                    data.get(at + 4..).and_then(|p| p.get(..size))
                };
                let Some((style, len)) =
                    block.and_then(|p| crate::conditional_format::parse_style(p).ok())
                else {
                    self.0 = u64::MAX;
                    return;
                };
                if kind != stream::CF
                    && let Some(extra) = block.and_then(|p| p.get(len..))
                {
                    for color in extra.windows(16) {
                        if u16_at(color, 0) == 1 {
                            self.reserve(u16_at(color, 4));
                        }
                    }
                }
                if let Some(crate::conditional_format::ConditionalNumberFormat::Custom(code)) =
                    style.number_format()
                {
                    self.number_format(code);
                }
                if let Some(font) = style.font() {
                    self.reserve(font.color_index() as u16);
                }
                if let Some(pattern) = style.pattern() {
                    self.reserve(pattern.foreground_color_index().into());
                    self.reserve(pattern.background_color_index().into());
                }
                if let Some(border) = style.border() {
                    for &color in border.color_indexes() {
                        self.reserve(color.into());
                    }
                }
            },
            crate::style_ext::STYLE_EXT_RECORD_TYPE => match crate::StyleExt::parse(data) {
                Ok(style) => self.extended(style.properties()),
                Err(_) => self.0 = u64::MAX,
            },
            crate::sheet_ext::SHEET_EXT_RECORD_TYPE => {
                for i in [16, 20] {
                    if let Some(index) = data.get(i) {
                        self.reserve(u16::from(index & 0x7f));
                    }
                }
            },
            0x023e if data.len() >= 8 => self.reserve(u16_at(data, 6)), // Window2 grid lines
            LINE_FORMAT | MARKER_FORMAT | AREA_FORMAT | TICK | TEXT => {
                let fields = match kind {
                    LINE_FORMAT => 10..12,
                    MARKER_FORMAT | AREA_FORMAT => 12..16,
                    _ => 26..28,
                };
                if let Some(indices) = data.get(fields) {
                    for index in indices.chunks_exact(2) {
                        self.reserve(u16_at(index, 0));
                    }
                }
            },
            CHART => {
                (self.1, self.2) = (0, 0);
                // Automatic plot areas and their borders.
                self.reserve(22);
                self.reserve(23);
            },
            SERIES if data.len() >= 8 => {
                self.automatic(self.1);
                self.1 = self.1.saturating_add(1);
                self.2 = self.2.max(u16_at(data, 6));
            },
            DATA_FORMAT if data.len() >= 6 => self.automatic(u16_at(data, 4)),
            // The points of a chart group can have a color each.
            CHART_FORMAT if data.get(16).is_some_and(|flags| flags & 1 != 0) => {
                for point in 0..self.2.min(56) {
                    self.automatic(point);
                }
            },
            // OfficeArtCOLORREF carries the index in its low byte. Excel marks
            // it with fPaletteIndex or, in its own files, with fSchemeIndex.
            stream::MSO_DRAWING
            | stream::MSO_DRAWING_GROUP
            | stream::CONTINUE
            | stream::OBJ
            | 0x1066 => {
                for color in data.windows(4) {
                    if matches!(color[1..], [0, 0, 1 | 8]) {
                        self.reserve(color[0].into());
                    }
                }
            },
            stream::AUTO_FILTER12 if matches!(stream::u32_at(data, 18), 1 | 2) => {
                self.packed(data.get(60..).unwrap_or_default());
            },
            crate::list_object::FEATURE11_RECORD_TYPE
            | crate::list_object::FEATURE12_RECORD_TYPE => {
                if !crate::list_object::visit_column_formats(data, kind, &mut |format| {
                    self.packed(format)
                }) {
                    self.packed(data);
                }
            },
            _ => {},
        }
    }
}

impl Styles {
    fn used(&self, bytes: &[u8], globals: &Globals) -> Result<Used> {
        let mut used = Used::default();
        for font in &self.fonts {
            used.reserve(u16_at(font, 4));
        }
        for xf in self.formatting.extended_formats() {
            used.reserve(xf.fill().foreground_color_index());
            used.reserve(xf.fill().background_color_index());
            let b = xf.borders();
            for side in [b.left(), b.right(), b.top(), b.bottom(), b.diagonal()] {
                used.reserve(side.color_index());
            }
        }
        for ext in self.formatting.xf_extensions() {
            use crate::ExtProp as P;
            for prop in ext.properties() {
                let color = match prop {
                    P::FillForegroundColor(c)
                    | P::FillBackgroundColor(c)
                    | P::TextColor(c)
                    | P::BorderLeftColor(c)
                    | P::BorderRightColor(c)
                    | P::BorderTopColor(c)
                    | P::BorderBottomColor(c)
                    | P::BorderDiagonalColor(c) => c,
                    P::FillGradient { stops, .. } => {
                        for stop in stops {
                            if let crate::XfColorSource::Indexed(index) = stop.color().source() {
                                used.reserve(index.into());
                            }
                        }
                        continue;
                    },
                    _ => continue,
                };
                if color.color_type() == crate::FullColorType::Indexed {
                    used.reserve(color.value() as u16);
                }
            }
        }
        for dxf in self.formatting.differential_formats() {
            used.extended(dxf.properties());
        }
        for format in self.formatting.number_formats() {
            used.number_format(format.code());
        }
        for r in &globals.records {
            used.record(r.kind, r.payload(bytes));
        }
        for tab in &globals.bounds {
            stream::visit_substream(bytes, tab.position, |r| {
                // The sheet walker presents an embedded chart as one BOF.
                if r.kind == stream::BOF && r.payload(bytes).len() > 16 {
                    let Ok(records) = litchi_biff::Records::new(r.bytes(bytes), Default::default())
                    else {
                        used.0 = u64::MAX;
                        return;
                    };
                    for rec in records {
                        let Ok(rec) = rec else {
                            used.0 = u64::MAX;
                            break;
                        };
                        used.record(rec.kind().get(), rec.payload());
                    }
                } else {
                    used.record(r.kind, r.payload(bytes));
                }
            })?;
        }
        Ok(used)
    }

    pub(super) fn allocate(
        &mut self,
        bytes: &[u8],
        globals: &Globals,
        change: &mut CellAppearance,
        approximations: &mut Vec<(Color, Color)>,
    ) -> Result<bool> {
        let mut allocated = false;
        let mut used = self.used(bytes, globals)?;
        let colors = [
            change.font.color,
            change.format.fill_foreground,
            change.format.fill_background,
        ];
        if let Some(code) = &change.number_format {
            used.number_format(code);
        }
        for color in colors
            .into_iter()
            .flatten()
            .chain(change.format.border_color.flatten())
            .chain(change.format.border_colors.into_iter().flatten().flatten())
        {
            if let Some(i) = self
                .palette
                .palette_colors()
                .iter()
                .position(|c| *c == color)
            {
                used.reserve(i as u16 + 8);
            }
        }
        for color in [
            &mut change.font.color,
            &mut change.format.fill_foreground,
            &mut change.format.fill_background,
        ]
        .into_iter()
        .flatten()
        {
            if self.palette.palette_colors().contains(color) {
                continue;
            }
            let free = (8..64).rev().find(|i| used.0 & (1u64 << i) == 0);
            if let Some(i) = free {
                used.reserve(i);
                self.palette.replace(i, *color);
                allocated = true;
            } else {
                let nearest = self.palette.nearest(*color).1;
                approximations.push((*color, nearest));
                *color = nearest;
            }
        }
        Ok(allocated)
    }
}

pub(super) fn publish(bytes: &mut Vec<u8>, palette: &crate::Palette) -> Result<()> {
    let globals = Globals::parse(bytes)?;
    let entries = if let Some(i) = globals.first(stream::PALETTE) {
        let r = globals.records[i];
        r.start + 6..r.end
    } else {
        let at = globals.bounds[0].record.start;
        let mut payload = [0; 2 + 4 * 56];
        payload[0] = 56;
        stream::splice(bytes, at, at, &stream::record(stream::PALETTE, &payload)?)?;
        at + 6..at + 4 + payload.len()
    };
    // Retain each RGB quad's unused high byte.
    for (rgb, c) in bytes[entries]
        .chunks_exact_mut(4)
        .zip(palette.palette_colors())
    {
        rgb[..3].copy_from_slice(&[c.red(), c.green(), c.blue()]);
    }
    Ok(())
}
