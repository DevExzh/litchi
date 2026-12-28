//! Stage current STD records without rewriting the surrounding STSH.

use super::{IDENTIFIED, StyleDefinition, StylePost2000, StyleSheet, codec};
use crate::package::Result;

fn set_link(style: &mut StyleDefinition, target: Option<u16>) {
    if let Some(post) = style.post_2000.as_mut() {
        post.linked_style = target;
        let flags = style.raw_std[11] & 0xf0;
        style.raw_std[10..12].copy_from_slice(&target.unwrap_or(0).to_le_bytes());
        style.raw_std[11] |= flags;
    }
}

impl StyleSheet {
    #[inline(never)]
    fn can_extend(&self) -> bool {
        (self.styles.iter().flatten()).all(|s| s.raw_std.len() <= 32759)
    }

    // All Stdf prefixes within a sheet have the same length. A first
    // link or priority in a Word 97 sheet extends each occupied slot exactly once.
    fn extend_prefixes(&mut self) {
        for s in self.styles.iter_mut().flatten() {
            let size = (s.raw_std.len() + 8) as u16;
            s.raw_std[6..8].copy_from_slice(&size.to_le_bytes());
            let tail = s.raw_std.split_off(10);
            s.raw_std.extend_from_slice(&[0; 8]);
            s.raw_std.extend_from_slice(&tail);
            s.post_2000 = Some(StylePost2000 {
                linked_style: None,
                has_original_style: false,
                revision_id: 0,
                html_font_category: 0,
                priority: 0,
            });
        }
        self.header.stdf_size = 18;
    }

    pub(crate) fn stage_record(
        &mut self,
        index: u16,
        mut record: Vec<u8>,
        linked: Option<u16>,
        priority: Option<u16>,
    ) -> Result<()> {
        let len = record.len();
        let extend =
            self.header.stdf_size == 10 && (priority.is_some() || linked.is_some_and(|i| i != 0));
        if len > 32767 || (extend && (len > 32759 || !self.can_extend())) {
            return Err(codec::corrupted("style exceeds the signed LPStd length"));
        }
        record[6..8].copy_from_slice(&(len as u16).to_le_bytes());
        let mut replacement = codec::parse_style(
            &record,
            index,
            len as u16,
            self.header.stdf_size,
            &mut crate::ToleranceReport::default(),
        )?;
        let old = self.get(index);
        replacement.outer_padding = old.and_then(|s| s.outer_padding);
        let previous = old.and_then(|s| s.post_2000.as_ref()?.linked_style);
        if index == self.header.style_count {
            self.header.style_count += 1;
            self.styles.push(None);
        }
        self.styles[usize::from(index)] = Some(replacement);
        if extend {
            self.extend_prefixes();
        }
        if let Some(n) = priority
            && let Some(style) = self.styles[usize::from(index)].as_mut()
            && let Some(post) = style.post_2000.as_mut()
        {
            // StdfPost2000.iPriority shares its word with iftcHtml.
            post.priority = n;
            let bits = (n << 4) | u16::from(style.raw_std[16] & 15);
            style.raw_std[16..18].copy_from_slice(&bits.to_le_bytes());
        }
        if let Some(other) = linked {
            if let Some(old) = previous.and_then(|i| self.styles[usize::from(i)].as_mut())
                && old.post_2000.as_ref().and_then(|p| p.linked_style) == Some(index)
            {
                set_link(old, None);
            }
            if let Some(target) = self.styles[usize::from(index)].as_mut() {
                set_link(target, (other != 0).then_some(other));
            }
            if other != 0
                && let Some(partner) = self.styles[usize::from(other)].as_mut()
            {
                set_link(partner, Some(index));
            }
        }
        Ok(())
    }

    /// Record that the alias of a new style is the id it was created with.
    /// A sheet too large for the newer prefixes goes without the record.
    pub(crate) fn mark_identified(&mut self, index: u16) {
        if self.header.stdf_size == 10 {
            if !self.can_extend() {
                return;
            }
            self.extend_prefixes();
        }
        if let Some(style) = self.styles[usize::from(index)].as_mut()
            && let Some(post) = style.post_2000.as_mut()
        {
            post.revision_id = IDENTIFIED;
            style.raw_std[12..16].copy_from_slice(&IDENTIFIED.to_le_bytes());
        }
    }

    pub(crate) fn clear_slot(&mut self, index: u16) {
        self.styles[usize::from(index)] = None;
    }

    pub(crate) fn encode_records(&self, source: &[u8]) -> Vec<u8> {
        let mut data = source[..20].to_vec();
        data.extend_from_slice(&self.stshi_tail);
        data[..2].copy_from_slice(&(18 + self.stshi_tail.len() as u16).to_le_bytes());
        data[14..16].copy_from_slice(&self.header.ascii_font.to_le_bytes());
        data[16..18].copy_from_slice(&self.header.east_asian_font.to_le_bytes());
        data[18..20].copy_from_slice(&self.header.other_font.to_le_bytes());
        data[2..4].copy_from_slice(&self.header.style_count.to_le_bytes());
        data[4..6].copy_from_slice(&self.header.stdf_size.to_le_bytes());
        for slot in &self.styles {
            if let Some(s) = slot {
                data.extend_from_slice(&s.raw_std[6..8]);
                data.extend_from_slice(&s.raw_std);
                if s.raw_std.len() % 2 != 0 {
                    data.push(s.outer_padding.unwrap_or(0));
                }
            } else {
                data.extend([0, 0]);
            }
        }
        data
    }
}

// Word repeats some of the default faces in the character group following
// the latent styles. Keep every other modifier and all latent styles intact.
impl StyleSheet {
    /// Default ASCII, East Asian, high ANSI and complex-script font indices.
    #[must_use]
    pub fn default_fonts(&self) -> [Option<u16>; 4] {
        let h = &self.header;
        [
            u16::try_from(h.ascii_font).ok(),
            u16::try_from(h.east_asian_font).ok(),
            u16::try_from(h.other_font).ok(),
            self.stshi_tail
                .first_chunk()
                .copied()
                .map(u16::from_le_bytes)
                .or_else(|| u16::try_from(h.ascii_font).ok()),
        ]
    }

    pub(crate) fn set_default_fonts(&mut self, faces: [Option<u16>; 4]) -> bool {
        use crate::sprm_operations as op;
        let mut changed = false;
        for (i, slot) in [
            &mut self.header.ascii_font,
            &mut self.header.east_asian_font,
            &mut self.header.other_font,
        ]
        .into_iter()
        .enumerate()
        {
            if let Some(n) = faces[i] {
                changed |= *slot != n as i16;
                *slot = n as i16;
            }
        }
        let tail = &mut self.stshi_tail;
        if let Some(n) = faces[3] {
            if tail.is_empty() {
                tail.extend(n.to_le_bytes());
                changed = true;
            } else if let Some(slot) = tail.first_chunk_mut::<2>() {
                changed |= *slot != n.to_le_bytes();
                *slot = n.to_le_bytes();
            }
        }
        if let Some(width) = tail
            .get(2..4)
            .and_then(|b| b.try_into().ok())
            .map(u16::from_le_bytes)
        {
            let at = 4 + usize::from(width) * usize::from(self.header.max_builtin_style);
            if let Some(rest) = tail.get_mut(at..)
                && let Some((size, data)) = rest.split_first_chunk_mut::<4>()
                && let Some(group) = data.get_mut(..u32::from_le_bytes(*size) as usize)
                && let Some(items) = super::modifiers(group)
            {
                let ops = [
                    op::SPRM_C_RG_FTC0,
                    op::SPRM_C_RG_FTC1,
                    op::SPRM_C_RG_FTC2,
                    op::SPRM_C_FTC_BI,
                ];
                let mut patches = Vec::new();
                for s in items {
                    if let Some(i) = ops.iter().position(|&code| code == s.opcode)
                        && let Some(n) = faces[i]
                        && s.operand_word() != Some(n)
                    {
                        patches.push((s.offset + 2, n));
                    }
                }
                for (at, n) in patches {
                    group[at..at + 2].copy_from_slice(&n.to_le_bytes());
                    changed = true;
                }
            }
        }
        changed
    }
}
