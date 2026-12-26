//! Text alternatives for equation drawings.

use std::ops::Range;

use litchi_drawingml::math::{linear_run, tag_name};

use super::{Block, Error, Result, Splice, cnvpr_id, invalid, sites};

impl Block {
    pub(super) fn choice_by_id(&self, xml: &[u8], id: u32) -> Result<Range<usize>> {
        for shape in &self.choice_shapes {
            if cnvpr_id(&xml[shape.clone()])? == Some(id) {
                return Ok(shape.clone());
            }
        }
        Err(invalid("the equation block has no matching Choice shape"))
    }
}

/// The edit that gives block `index` of `xml` a text Fallback: a copy of
/// its Choice shape in which every equation is a run of its linear form,
/// preserving any background picture. Office ignores the Fallback; other readers show
/// the text.
pub(super) fn text_fallback(xml: &[u8], index: usize, id: u32) -> Result<(Range<usize>, String)> {
    let (sites, blocks) = sites::scan(xml)?;
    let block = blocks
        .get(index)
        .ok_or_else(|| invalid("the equation block disappeared"))?;
    let mut shape = block.choice_by_id(xml, id)?;
    // A background picture is user content. Preserve its whole shape,
    // refreshing only the linear text from the corresponding Choice.
    let mut body = None;
    if block.blip.is_some() && !block.preview() {
        let text = |range: &Range<usize>| block.bodies.iter().find(|b| range.contains(&b.start));
        for target in &block.fallback_shapes {
            if cnvpr_id(&xml[target.clone()])? == Some(id)
                && let Some(from) = text(&shape)
            {
                shape = from.clone();
                body = text(target).cloned().or_else(|| {
                    // A background-only shape may not have a text body yet.
                    let end =
                        target.start + xml[target.clone()].iter().rposition(|b| *b == b'<')?;
                    Some(end..end)
                });
                break;
            }
        }
    }
    let mut copy = Splice::default();
    for site in sites
        .iter()
        .filter(|site| shape.start <= site.element.start && site.element.end <= shape.end)
    {
        let omml = std::str::from_utf8(&xml[site.content.clone()])
            .map_err(|error| Error::Xml(error.to_string()))?;
        copy.replace(
            site.element.start - shape.start..site.element.end - shape.start,
            linear_run(omml),
        );
    }
    let copy = String::from_utf8(copy.apply(&xml[shape], usize::MAX)?)
        .map_err(|error| Error::Xml(error.to_string()))?;
    if let Some(target) = body {
        return Ok((target, copy));
    }
    if block.shared {
        // Only a corresponding fallback shape belongs to this equation.
        // Never create or discard another drawing to make the branches match.
        for target in &block.fallback_shapes {
            if cnvpr_id(&xml[target.clone()])? == Some(id) {
                return Ok((target.clone(), copy));
            }
        }
        return Ok((0..0, String::new()));
    }
    let block_name = tag_name(&xml[block.range.clone()])?;
    match (&block.fallback, &block.fallback_tag) {
        (Some((range, empty)), Some(tag)) => {
            let name = tag_name(&xml[tag.clone()])?;
            let open = std::str::from_utf8(&xml[tag.clone()])
                .map_err(|error| Error::Xml(error.to_string()))?;
            let open = if *empty {
                let trimmed = open.trim_end_matches('>').trim_end().trim_end_matches('/');
                format!("{trimmed}>")
            } else {
                open.to_owned()
            };
            Ok((range.clone(), format!("{open}{copy}</{name}>")))
        },
        _ => {
            // No Fallback yet: one goes before the block's end tag, under
            // the block's own prefix.
            let prefix = block_name
                .split_once(':')
                .map_or(String::new(), |(prefix, _)| format!("{prefix}:"));
            let close = format!("</{block_name}>");
            let at = block
                .range
                .end
                .checked_sub(close.len())
                .filter(|at| xml[*at..block.range.end] == *close.as_bytes())
                .ok_or_else(|| invalid("the equation block is malformed"))?;
            Ok((
                at..at,
                format!("<{prefix}Fallback>{copy}</{prefix}Fallback>"),
            ))
        },
    }
}
