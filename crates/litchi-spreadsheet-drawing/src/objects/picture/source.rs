//! Retain only direct paint fragments during the existing anchor scan.
//! The namespace reader runs on first access to an effect, never on the part.

use super::{DML, Effects, STRICT_DML, STRICT_XDR, XDR};
use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::chart::edit::formatting::StopColor;
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::ResolveResult,
};
use std::sync::{Arc, OnceLock};

#[derive(Default)]
pub(in crate::objects) struct Cache {
    start: Option<usize>,
    gradient: bool,
    root: Option<Arc<BytesStart<'static>>>,
    last: Option<Arc<Paint>>,
}

#[derive(Debug)]
pub(in crate::objects) struct Paint {
    root: Arc<BytesStart<'static>>,
    parents: [BytesStart<'static>; 3],
    fragment: Box<[u8]>,
    pub(in crate::objects) gradient: bool,
    value: OnceLock<Effects>,
}

impl PartialEq for Paint {
    fn eq(&self, other: &Self) -> bool {
        self.root == other.root && self.parents == other.parents && self.fragment == other.fragment
    }
}

impl Cache {
    pub(in crate::objects) fn begin(&mut self, start: usize, gradient: bool) {
        self.gradient |= gradient;
        self.start.get_or_insert(start);
    }

    pub(in crate::objects) fn finish(
        &mut self,
        stack: &[BytesStart<'_>],
        xml: &[u8],
        end: usize,
    ) -> Option<Arc<Paint>> {
        let start = self.start.take()?;
        let gradient = std::mem::take(&mut self.gradient);
        let origin = ReaderOrigin::of(xml);
        let fragment = xml.get(origin.offset(start as u64)?..origin.offset(end as u64)?)?;
        // Repeated shapes often have the same paints. Share only when the
        // enclosing tags also agree, including all namespace declarations.
        if let Some(last) = &self.last
            && last.fragment.as_ref() == fragment
            && last
                .parents
                .iter()
                .zip(&stack[1..])
                .all(|(a, b)| a.as_ref() == b.as_ref())
        {
            return Some(Arc::clone(last));
        }
        let root = self
            .root
            .get_or_insert_with(|| Arc::new(stack[0].clone().into_owned()));
        let paint = Arc::new(Paint {
            root: Arc::clone(root),
            parents: std::array::from_fn(|i| stack[i + 1].clone().into_owned()),
            fragment: fragment.into(),
            gradient,
            value: OnceLock::new(),
        });
        self.last = Some(Arc::clone(&paint));
        Some(paint)
    }
}

impl Paint {
    pub(in crate::objects) fn effects(&self, color: StopColor) -> &Effects {
        self.value
            .get_or_init(|| self.read(color).unwrap_or_default())
    }

    fn read(&self, color: StopColor) -> Option<Effects> {
        let mut r = NsReader::from_reader(self.fragment.as_ref());
        let mut dml = DML;
        let mut xdr = XDR;
        for (i, tag) in std::iter::once(self.root.as_ref())
            .chain(self.parents.iter())
            .enumerate()
        {
            r.resolver_mut().push(tag).ok()?;
            let ResolveResult::Bound(ns) = r.resolver().resolve_element(tag.name()).0 else {
                return None;
            };
            if i == 0 && ns.as_ref() == STRICT_XDR.as_bytes() {
                xdr = STRICT_XDR;
                dml = STRICT_DML;
            }
            if ns.as_ref() != xdr.as_bytes() {
                return None;
            }
        }
        let mut fx = Effects::default();
        let mut list = false;
        loop {
            let (ns, event) = r.read_resolved_event().ok()?;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::End(_) => {
                    list = false;
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            if matches!(ns,ResolveResult::Bound(n) if n.as_ref()==dml.as_bytes()) {
                match (list, tag.local_name().as_ref()) {
                    (false, b"effectLst") if !empty => {
                        list = true;
                        continue;
                    },
                    (false, b"gradFill")
                    | (true, b"outerShdw" | b"softEdge" | b"glow" | b"reflection") => {
                        fx.read(&tag, &r, empty, color);
                    },
                    _ => {},
                }
            }
            if !empty {
                r.read_to_end(tag.name()).ok()?;
            }
        }
        Some(fx)
    }
}
