//! Paragraph borders, shading and custom tab stops ([MS-DOC] 2.6.2).

use super::super::table::compatibility::{border80, nearest};
use super::{Error, ParagraphProperties, ParagraphValue as V, Refusal, Result};
use crate::parts::pap::{Border, BorderStyle, Shading, TabAlignment, TabLeader, TabStop};
use crate::sprm_operations as op;
use crate::writer::{append_paragraph_border, append_tab_changes, tap::append_shading};

const INVALID: Error = Error::Refused(Refusal::InvalidProperty);

// Word 97 reads Brc80. Later readers take the Brc following it. The
// obsolete BRC10 is removed from the same edge only.
pub(super) static BORDERS: [[u16; 3]; 6] = [
    [
        op::SPRM_P_BRC_TOP80,
        op::SPRM_P_BRC_TOP,
        op::SPRM_P_BRC_TOP10,
    ],
    [
        op::SPRM_P_BRC_LEFT80,
        op::SPRM_P_BRC_LEFT,
        op::SPRM_P_BRC_LEFT10,
    ],
    [
        op::SPRM_P_BRC_BOTTOM80,
        op::SPRM_P_BRC_BOTTOM,
        op::SPRM_P_BRC_BOTTOM10,
    ],
    [
        op::SPRM_P_BRC_RIGHT80,
        op::SPRM_P_BRC_RIGHT,
        op::SPRM_P_BRC_RIGHT10,
    ],
    [
        op::SPRM_P_BRC_BETWEEN80,
        op::SPRM_P_BRC_BETWEEN,
        op::SPRM_P_BRC_BETWEEN10,
    ],
    [
        op::SPRM_P_BRC_BAR80,
        op::SPRM_P_BRC_BAR,
        op::SPRM_P_BRC_BAR10,
    ],
];

pub(super) fn border(out: &mut Vec<u8>, side: u8, line: Border) -> Result<()> {
    let &[old, current, _] = BORDERS.get(usize::from(side)).ok_or(INVALID)?;
    if line.style != BorderStyle::None && !(2..=96).contains(&line.width) {
        return Err(INVALID);
    }
    border_pair(out, old, current, line)
}

pub(in crate::body_text) fn border_pair(
    out: &mut Vec<u8>,
    old: u16,
    current: u16,
    line: Border,
) -> Result<()> {
    if line.spacing > 31 {
        return Err(INVALID);
    }
    out.extend(old.to_le_bytes());
    let at = out.len();
    out.extend([0; 4]);
    append_paragraph_border(out, current, line);
    let bytes = border80(&out[at + 7..]).map_err(|_error| INVALID)?;
    out[at..at + 4].copy_from_slice(&bytes);
    Ok(())
}

pub(super) fn normalized(mut tab: TabStop) -> TabStop {
    if tab.leader == TabLeader::DefaultLeader {
        tab.leader = TabLeader::None;
    }
    tab
}

pub(super) fn border_matches(p: &ParagraphProperties, side: u8, wanted: Border) -> bool {
    let b = &p.borders;
    let Some(&actual) = [b.top, b.left, b.bottom, b.right, b.between, b.bar].get(usize::from(side))
    else {
        return false;
    };
    // The wire form has no shadow or frame fields.
    match actual {
        None => wanted.style == BorderStyle::None,
        Some(line) => {
            Border {
                shadow: false,
                frame: false,
                ..line
            } == wanted
        },
    }
}

fn shading80(shade: Shading) -> [u8; 2] {
    let ico =
        |color: Option<(u8, u8, u8)>| color.map_or(0, |(r, g, b)| u16::from(nearest([r, g, b])));
    let old = ico(shade.foreground_color)
        | (ico(shade.background_color) << 5)
        | ((shade.pattern as u16) << 10);
    old.to_le_bytes()
}

pub(in crate::body_text) fn shading_pair(
    out: &mut Vec<u8>,
    old: u16,
    current: u16,
    shade: Shading,
) {
    out.extend(old.to_le_bytes());
    out.extend(shading80(shade));
    out.extend(current.to_le_bytes());
    out.push(10);
    append_shading(out, Some(shade), false);
}

impl V {
    pub(super) fn compound(self) -> bool {
        matches!(
            self,
            Self::Shading(_)
                | Self::Pattern(_)
                | Self::Background(_)
                | Self::Foreground(_)
                | Self::Tab(_)
        )
    }
}

// Both shading channels share one operand. Apply all requested fields to
// the resolved style before checking for a no-op, regardless of key order.
pub(super) fn encode(
    values: &[V],
    properties: &ParagraphProperties,
    inherited: impl FnOnce() -> Result<Vec<TabStop>>,
    out: &mut Vec<u8>,
    remove: &mut Vec<u16>,
) -> Result<()> {
    let mut shade = properties.shading.unwrap_or_default();
    let mut mask = 0;
    let mut tabs = Vec::new();
    let mut clear = false;
    for &value in values {
        let field = match value {
            V::Shading(v) => {
                shade = v;
                7
            },
            V::Background(v) => {
                shade.background_color = v;
                1
            },
            V::Foreground(v) => {
                shade.foreground_color = v;
                2
            },
            V::Pattern(v) => {
                shade.pattern = v;
                4
            },
            V::Fill(_) => 8,
            V::Tab(None) if !clear => {
                clear = true;
                continue;
            },
            V::Tab(Some(tab))
                if tabs.len() < 64
                    && (-31680..=31680).contains(&tab.position)
                    && (tab.alignment != TabAlignment::Bar || tab.leader == TabLeader::None) =>
            {
                tabs.push(normalized(tab));
                continue;
            },
            V::Tab(_) => return Err(INVALID),
            _ => continue,
        };
        if mask & field != 0 {
            return Err(INVALID);
        }
        mask |= field;
    }
    if mask > 8 || (clear && !tabs.is_empty()) {
        return Err(INVALID);
    }
    // Even a clear automatic shade pins the paragraph against a later style change.
    if mask & 7 != 0 && Some(shade) != properties.shading {
        shading_pair(out, op::SPRM_P_SHD80, op::SPRM_P_SHD, shade);
        remove.extend([op::SPRM_P_SHD80, op::SPRM_P_SHD]);
    }
    if clear || !tabs.is_empty() {
        tabs.sort_unstable_by_key(|t| t.position);
        if tabs.windows(2).any(|p| p[0].position == p[1].position) {
            return Err(INVALID);
        }
        if !tabs
            .iter()
            .copied()
            .eq(properties.tab_stops.iter().copied().map(normalized))
        {
            remove.extend([op::SPRM_P_CHG_TABS_PAPX, op::SPRM_P_CHG_TABS]);
            let deletes = inherited()?
                .iter()
                .map(|tab| tab.position)
                .collect::<Vec<_>>();
            append_tab_changes(out, &deletes, &tabs);
        }
    }
    Ok(())
}

// [MS-DOC] 2.6.2. A later full-colour record can hide a stale Word 97
// operand. Word can choose a different palette entry (including auto)
// for the same RGB. Repair only the pattern or line geometry.
pub(super) fn reconcile(
    direct: &mut [u8],
    records: &[crate::sprm::Sprm],
    values: &[V],
    p: &ParagraphProperties,
) -> bool {
    let mut changed = false;
    for &value in values {
        let (old, current) = match value {
            V::Border(side, _) => {
                let [a, b, _] = BORDERS[usize::from(side)];
                (a, b)
            },
            V::Shading(_) | V::Foreground(_) | V::Background(_) | V::Pattern(_) | V::Fill(_) => {
                (op::SPRM_P_SHD80, op::SPRM_P_SHD)
            },
            _ => continue,
        };
        let last = |code| records.iter().rev().find(|r| r.opcode == code);
        let (Some(legacy), Some(full)) = (last(old), last(current)) else {
            continue;
        };
        if legacy.offset > full.offset {
            continue;
        }
        let dest = &mut direct[legacy.offset + 2..legacy.offset + legacy.size];
        if old == op::SPRM_P_SHD80 {
            if let Some(shade) = p.shading {
                let pattern = (shade.pattern as u8) << 2;
                if dest[1] & !3 != pattern {
                    dest[1] = dest[1] & 3 | pattern;
                    changed = true;
                }
            }
        } else if let [_, _, _, _, width, style, flags, _] = *full.operand.as_slice() {
            // Word uses simpler lines for outset and inset in Brc80.
            let fallback = match style {
                0x1a => 0x12,
                0x1b => 0x11,
                _ => style,
            };
            let spacing = dest[3] & !31 | flags & 31;
            if dest[0] != width || ![style, fallback].contains(&dest[1]) || dest[3] != spacing {
                dest[0] = width;
                dest[1] = fallback;
                dest[3] = spacing;
                changed = true;
            }
        }
    }
    changed
}
