//! Use the query reader's style cascade for the fields a table contributes.
//! Leave unrelated fields and direct run formatting alone.

use super::super::dom::Node;
use crate::compose::{Block, Inline, RunProps, Style};
use crate::properties::HexColor;
use crate::styles::catalog::effective::Resolver;
use litchi_core::RGBColor;
use std::cell::OnceCell;
use std::sync::Arc;

#[derive(Default, Clone, Copy, PartialEq)]
pub(super) struct Text(u8);

static FIELDS: [&str; 7] = ["b", "i", "bCs", "iCs", "sz", "szCs", "color"];

impl Text {
    pub(super) fn read(node: Node<'_>) -> Self {
        let mut fields = 0;
        for child in node.elements() {
            if let Some(i) = FIELDS.iter().position(|&n| child.name() == n) {
                fields |= 1 << i;
            }
        }
        Self(fields)
    }

    pub(super) fn overlay(&mut self, over: &Self) {
        self.0 |= over.0;
    }

    fn apply(self, props: &RunProps, run: &mut RunProps) {
        macro_rules! inherit {
            ($($bit:literal => $field:ident),*) => {
                $(if self.0 & (1<<$bit)!=0 {
                    run.$field = run.$field.or(props.$field);
                })*
            }
        }
        inherit!(0=>bold,1=>italic,2=>bold_cs,3=>italic_cs,4=>size,5=>size_cs,6=>color);
    }
}

pub(in crate::compose::read) struct TextResolver<'p> {
    package: &'p crate::Package,
    pub(in crate::compose::read) theme: Option<&'p [u8]>,
    pub(in crate::compose::read) settings: Option<&'p [u8]>,
    resolver: OnceCell<Option<Box<Resolver>>>,
}

pub(super) struct Cached {
    key: (u16, Option<usize>, Option<usize>),
    props: RunProps,
}

impl<'p> TextResolver<'p> {
    pub(in crate::compose::read) fn new(package: &'p crate::Package) -> Self {
        Self {
            package,
            theme: None,
            settings: None,
            resolver: OnceCell::new(),
        }
    }

    pub(super) fn resolver(&self) -> Option<&Resolver> {
        self.resolver
            .get_or_init(|| {
                let catalog = self.package.style_catalog().ok()??;
                Some(Box::new(Resolver::new(
                    Some(Arc::new(catalog)),
                    self.theme,
                    self.settings,
                )))
            })
            .as_deref()
    }

    pub(super) fn apply(
        &self,
        blocks: &mut [Block],
        styles: &[Style],
        table: Option<usize>,
        (regions, fields): (u16, Text),
        last: &mut Option<Cached>,
    ) -> bool {
        let Some(resolver) = self.resolver() else {
            return false;
        };
        let id = |index: Option<usize>| index.and_then(|i| styles.get(i)).map(|s| s.id.as_str());
        for block in blocks {
            let Block::Paragraph(p) = block else { continue };
            for run in p.inlines.iter_mut().filter_map(Inline::run_properties_mut) {
                let key = (regions, p.props.style, run.style);
                if last.as_ref().is_none_or(|prior| prior.key != key) {
                    let Some(props) =
                        resolver.table_text(id(table), regions, id(p.props.style), id(run.style))
                    else {
                        return false;
                    };
                    let props = RunProps {
                        bold: props.bold.map(|v| v.0),
                        italic: props.italic.map(|v| v.0),
                        bold_cs: props.bold_cs.map(|v| v.0),
                        italic_cs: props.italic_cs.map(|v| v.0),
                        size: props.size.and_then(|v| u16::try_from(v.0.0).ok()),
                        size_cs: props.size_cs.and_then(|v| u16::try_from(v.0).ok()),
                        color: props.color.map(|(v, _)| match v {
                            HexColor::Rgb([r, g, b]) => Some(RGBColor { r, g, b }),
                            HexColor::Auto => None,
                        }),
                        ..Default::default()
                    };
                    *last = Some(Cached { key, props });
                }
                if let Some(last) = last {
                    fields.apply(&last.props, run);
                }
            }
        }
        true
    }
}
