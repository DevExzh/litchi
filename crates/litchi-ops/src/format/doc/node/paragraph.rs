//! Select the paragraph properties needed for reads and replay.

use super::{Format, Node, NodeProps, Result, Source, spec};
use litchi_doc::parts::pap::{BorderStyle, ParagraphProperties};

type DumpWarnings<'a> = (&'a mut Vec<&'static str>, &'a mut Option<&'static str>);

const EDGES: usize = 53;
const TABS: usize = 63;

fn visible(p: &ParagraphProperties) -> usize {
    let b = &p.borders;
    if p.shading.is_none()
        && p.tab_stops.is_empty()
        && p.use_page_setup_settings.is_none()
        && p.adjust_right_indent.is_none()
        && b.top.is_none()
        && b.left.is_none()
        && b.bottom.is_none()
        && b.right.is_none()
        && b.between.is_none()
        && b.bar.is_none()
    {
        EDGES - 1 // The fill alias is absent as well.
    } else {
        66
    }
}

impl Node<'_> {
    pub(crate) fn list_binding(
        &self,
    ) -> Result<Option<litchi_doc::parts::numbering::ParagraphListBinding<'_>>> {
        Ok(self
            .native_paragraph()?
            .and_then(|p| self.doc.parsed().paragraph_list_binding(p)))
    }

    pub(super) fn paragraph_format(&self, dump: Option<DumpWarnings<'_>>) -> Result<Format<'_>> {
        let Some(paragraph) = self.native_paragraph()? else {
            return Ok(Format::empty());
        };
        let p = paragraph.properties();
        let len = visible(p);
        let reading = dump.is_none();
        let omit = if len < EDGES {
            // The same mask that omits duplicate names on replay also
            // skips all eight empty border and colour getters on reads.
            Some(0)
        } else if let Some((dropped, effect)) = dump {
            let mut mask = 0u8;
            let b = &p.borders;
            for (i, line) in [b.top, b.left, b.bottom, b.right, b.between, b.bar]
                .into_iter()
                .enumerate()
            {
                let Some(line) = line else {
                    continue;
                };
                let key = spec::PARAGRAPH_PROPS[EDGES + i].name;
                if !(2..=96).contains(&line.width)
                    || matches!(line.style, BorderStyle::Inset | BorderStyle::Outset)
                {
                    mask |= 1 << i;
                    dropped.push(key);
                } else if line.shadow || line.frame {
                    effect.get_or_insert(key);
                }
            }
            if p.tab_stops.len() > 64 {
                mask |= OMIT_TABS;
                dropped.push(spec::PARAGRAPH_PROPS[TABS].name);
            }
            Some(mask)
        } else {
            None
        };
        let source = NodeProps::Paragraph {
            paragraph,
            doc: self.doc,
            flags: None,
            omit,
        };
        let len = if reading && p.list_format_override.is_some() {
            67
        } else {
            len
        };
        Ok(Format::new(&spec::PARAGRAPH_PROPS[..len], Source::Doc(source)).without(&["text"]))
    }

    pub(crate) fn dump_paragraph(
        &self,
        dropped: &mut Vec<&'static str>,
        effect: &mut Option<&'static str>,
    ) -> Result<Format<'_>> {
        self.paragraph_format(Some((dropped, effect)))
    }
}

const OMIT_TABS: u8 = 1 << 6;

// Replay only the pbdr spelling and separate shading channels. The numeric
// pattern also covers binary values without a WordprocessingML name.
pub(super) fn skip(index: usize, mask: u8) -> bool {
    match index {
        25..=32 | 52 | 59..=60 => true,
        53..=58 => mask & (1 << (index - EDGES)) != 0,
        TABS => mask & OMIT_TABS != 0,
        _ => false,
    }
}
