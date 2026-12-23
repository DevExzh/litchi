//! The width of a column without a `ColInfo` record.

use super::{BOF, EOF, MAX_COLUMN_WIDTH, Records, Result, binary};

/// `DxGCol`, the default column width in 1/256 character ([MS-XLS] 2.4.98).
/// Excel calls it the standard width.
pub(crate) const STANDARD_WIDTH: u16 = 0x0099;

/// The width in 1/256 character that a column has while no `ColInfo` covers
/// it, so that writing one for another property does not resize the column.
///
/// `standard` is the `DxGCol` width, which replaces the `characters` of
/// `DefColWidth`. That record counts whole characters without the cell
/// padding, and Excel shows them in the next multiple of eight pixels: eight
/// characters of a 10 or 11 point font take 64 pixels, stored as 2,340.
/// `font_height` is the height of the workbook's first font in twips.
pub(crate) fn default_column_width(
    characters: u16,
    standard: Option<u16>,
    font_height: u16,
) -> u16 {
    if let Some(width) = standard {
        return width.min(MAX_COLUMN_WIDTH);
    }
    // A digit of the usual default fonts is about half as wide as the font is
    // high, which is 1/15 pixel for each twip.
    let digit = (u32::from(font_height.clamp(20, 8_180)) * 507 / 15 + 500) / 1_000;
    let digit = digit.max(1);
    let pixels = (u32::from(characters.min(255)) * digit + 5).div_ceil(8) * 8;
    u16::try_from(pixels * 256 / digit).map_or(MAX_COLUMN_WIDTH, |w| w.min(MAX_COLUMN_WIDTH))
}

/// The first two bytes of the first record of each kind in a substream. The
/// records of an embedded chart are not the sheet's own.
pub(super) fn first_values(stream: &[u8], kinds: [u16; 2]) -> Result<[Option<u16>; 2]> {
    let mut found = [None; 2];
    let mut depth = 0_usize;
    for item in Records::new(stream, litchi_biff::Limits::default())? {
        let record = item?;
        let kind = record.kind().get();
        match kind {
            BOF => depth += 1,
            EOF if depth <= 1 => break,
            EOF => depth -= 1,
            _ if depth > 1 || record.payload().len() < 2 => {},
            _ => {
                for (slot, wanted) in found.iter_mut().zip(kinds) {
                    if slot.is_none() && kind == wanted {
                        *slot = Some(binary::read_u16_le_at(record.payload(), 0)?);
                    }
                }
                if found.iter().all(Option::is_some) {
                    break;
                }
            },
        }
    }
    Ok(found)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_embedded_chart_does_not_hide_the_standard_width() {
        let mut stream = Vec::new();
        for (kind, value) in [
            (BOF, 0x0600_u16),
            (0x0055, 8),
            (BOF, 0x0600),
            (STANDARD_WIDTH, 1),
            (EOF, 0),
            (STANDARD_WIDTH, 5_120),
            (EOF, 0),
            (0x0031, 200),
        ] {
            stream.extend(kind.to_le_bytes());
            stream.extend(2_u16.to_le_bytes());
            stream.extend(value.to_le_bytes());
        }
        let found = first_values(&stream, [0x0055, STANDARD_WIDTH]).unwrap();
        assert_eq!(found, [Some(8), Some(5_120)]);
        assert_eq!(first_values(&stream, [0x0031, 0x0031]).unwrap(), [None; 2]);
    }

    #[test]
    fn eight_characters_take_the_width_excel_stores() {
        assert_eq!(default_column_width(8, None, 200), 2_340);
        assert_eq!(default_column_width(8, None, 220), 2_340);
        assert_eq!(default_column_width(8, None, 240), 2_304);
    }

    #[test]
    fn the_standard_width_wins_and_widths_stay_in_range() {
        assert_eq!(default_column_width(8, Some(5_120), 200), 5_120);
        assert_eq!(default_column_width(8, Some(u16::MAX), 200), 65_280);
        for (characters, height) in [(u16::MAX, u16::MAX), (u16::MAX, 0), (0, 0)] {
            assert!(default_column_width(characters, None, height) <= 65_280);
        }
    }
}
