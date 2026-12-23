//! The width of a column without a `ColInfo` record.

use super::MAX_COLUMN_WIDTH;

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

#[cfg(test)]
mod tests {
    use super::*;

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
