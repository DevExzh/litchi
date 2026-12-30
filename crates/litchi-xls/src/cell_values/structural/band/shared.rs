//! A cut across a shared expression can give each surviving cell a different
//! offset. Resolve the original tokens at each member before shifting them.
use super::*;
use crate::cell_values::{groups, parse_reference};
use crate::formula::{
    FormulaReferenceSpan as Span, resolve_shared_reference, shared_formula_reference_spans,
};

struct Template {
    body: Vec<u8>,
    spans: Vec<Span>,
}

#[derive(Default)]
pub(super) struct Splits {
    templates: BTreeMap<Reference, Template>,
    pub(super) cells: Vec<(std::ops::Range<usize>, Vec<u8>)>,
    bytes: usize,
}

impl Splits {
    // PtgExp is authoritative, including for overlapping or sparse ranges.
    pub(super) fn member(
        &mut self,
        band: Band,
        pos: usize,
        raw: &[u8],
        limits: &SourceLimits,
    ) -> Result<Option<&mut [u8]>> {
        let Some((SHARED_FORMULA, anchor)) = groups::pointer(raw) else {
            return Ok(None);
        };
        let at = parse_reference(&raw[4..], FORMULA)?;
        let mut end_of_group = pos + groups::MEMBER;
        if at == anchor {
            let owner = groups::owner(raw, SHARED_FORMULA)?;
            end_of_group += owner.len();
            let rect = groups::range(owner)?;
            let area = Area::new(
                rect.start().row,
                rect.start().column.into(),
                rect.end().row,
                rect.end().column.into(),
            );
            if band.deletes(area) {
                return Ok(None);
            }
            let len = usize::from(binary::read_u16_le_at(owner, 12)?);
            let Some(tokens) = owner.get(14..14 + len) else {
                return Err(refused("truncated XLS shared formula"));
            };
            let Some((mut same, offsets, three)) = shared_formula_reference_spans(tokens) else {
                return Ok(None); // let the ordinary dependency scan report the obstacle
            };
            let mut probe = tokens.to_vec();
            if (!band.touches(area) || band.whole(area))
                && offsets.iter().all(|&s| {
                    band.relative_reference(&mut probe, s, &[area], rule::Origin::Shared)
                        .is_ok()
                })
            {
                return Ok(None);
            }
            if owner.len() - 14 > 8224 - 22 {
                return Err(refused(
                    "the shared formula is too long to split, shorten it in Excel",
                ));
            }
            let mut body = owner[12..].to_vec();
            for span in offsets {
                // PtgRefN/PtgAreaN become ordinary PtgRef/PtgArea, with
                // the original operand class and the same field widths.
                let first = match span {
                    Span::Cell { row, .. } => row,
                    Span::Area { first_row, .. } => first_row,
                };
                body[first + 1] -= 8;
                same.push(span);
            }
            same.extend(three.into_iter().filter_map(|s| s.reference));
            self.templates
                .insert(anchor, Template { body, spans: same });
        }
        let Some(template) = self.templates.get(&anchor) else {
            return Ok(None);
        };
        self.bytes = self.bytes.saturating_add(template.body.len());
        if self.bytes > limits.max_entry_bytes() {
            return Err(Error::Limit {
                kind: crate::LimitKind::EntryBytes,
                observed: self.bytes as u64,
                maximum: limits.max_entry_bytes() as u64,
            });
        }
        self.cells.push((pos..end_of_group, template.body.clone()));
        let body = &mut self
            .cells
            .last_mut()
            .ok_or(Error::Internal("missing shared formula member"))?
            .1;
        let end = 2 + usize::from(binary::read_u16_le_at(body, 0)?);
        let tokens = &mut body[2..end];
        for &span in &template.spans {
            let [a, b, x, y] = dependencies::values(tokens, span);
            let resolve = |r, c| {
                resolve_shared_reference(r, c, Some((at.row, at.column.into())))
                    .map_err(|_| refused("invalid shared formula reference"))
            };
            let (r, c) = resolve(a, x)?;
            let (s, d) = resolve(b, y)?;
            dependencies::write_reference(tokens, span, false, Some([r, s, c & 255, d & 255]))?;
        }
        Ok(Some(tokens))
    }
}
