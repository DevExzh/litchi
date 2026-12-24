//! Keep offsets into the drawing and resolve its paints on first use.
//! Neighbouring anchors usually share all four namespace scopes.

use super::{DML, Effects, STRICT_DML, STRICT_XDR, XDR};
use crate::objects::{Color, Element, Limits, Result, resolve, scan};
use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::chart::edit::formatting::StopColor;
use litchi_opc::{PackURI, PartData, Relationships};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::ResolveResult,
};
use std::{
    fmt,
    ops::Range,
    sync::{Arc, OnceLock},
};

/// Shared drawing XML. Source-backed parts keep their memory reservation.
#[derive(Clone)]
pub enum DrawingSource {
    /// An eager package's drawing blob.
    Eager(Arc<Vec<u8>>),
    /// A source-backed drawing part.
    Source(PartData),
}

impl DrawingSource {
    fn bytes(&self) -> &[u8] {
        match self {
            Self::Eager(blob) => blob,
            Self::Source(data) => data.as_bytes(),
        }
    }

    /// Read the drawing, sharing its bytes with any deferred effects.
    ///
    /// # Errors
    /// Returns an error for malformed markup or an exceeded limit.
    pub fn read<C: Color>(
        &self,
        relationships: &Relationships,
        image: impl Fn(&PackURI) -> Option<(String, u64)>,
        limits: &Limits,
    ) -> Result<Vec<Element<C>>> {
        let limits = limits.validate()?;
        let (mut elements, _, _) = scan::inventory(self.bytes(), limits, Some(self))?;
        resolve(&mut elements, relationships, &image, limits)?;
        Ok(elements)
    }
}

struct Root {
    source: DrawingSource,
    tag: BytesStart<'static>,
}

struct Scope {
    root: Arc<Root>,
    parents: [BytesStart<'static>; 3],
    reader: OnceLock<Option<Reader>>,
}

struct Reader {
    template: NsReader<&'static [u8]>,
    dml: &'static str,
}

impl Scope {
    fn prepare(&self) -> Option<Reader> {
        let mut reader = NsReader::from_reader(&[][..]);
        let (mut xdr, mut dml) = (XDR, DML);
        for (i, tag) in std::iter::once(&self.root.tag)
            .chain(&self.parents)
            .enumerate()
        {
            reader.resolver_mut().push(tag).ok()?;
            let ResolveResult::Bound(ns) = reader.resolver().resolve_element(tag.name()).0 else {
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
        Some(Reader {
            template: reader,
            dml,
        })
    }
}

#[derive(Default)]
pub(in crate::objects) struct Cache {
    start: Option<usize>,
    gradient: bool,
    recent: [Option<Arc<Paint>>; 2],
}

pub(in crate::objects) struct Paint {
    scope: Arc<Scope>,
    span: Range<usize>,
    pub(in crate::objects) gradient: bool,
    value: OnceLock<Box<Effects>>,
}

impl fmt::Debug for Paint {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_tuple("Paint").field(&self.span).finish()
    }
}

impl PartialEq for Paint {
    fn eq(&self, other: &Self) -> bool {
        self.scope.root.tag == other.scope.root.tag
            && self.scope.parents == other.scope.parents
            && self.fragment() == other.fragment()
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
        source: Option<&DrawingSource>,
    ) -> Option<Arc<Paint>> {
        let start = self.start.take()?;
        let gradient = std::mem::take(&mut self.gradient);
        let origin = ReaderOrigin::of(xml);
        let span = origin.offset(start as u64)?..origin.offset(end as u64)?;
        let fragment = xml.get(span.clone())?;
        // Keep the lookup bounded for drawings with many distinct paints.
        let mut scope = None;
        for paint in self.recent.iter().flatten() {
            if paint
                .scope
                .parents
                .iter()
                .zip(&stack[1..])
                .all(|(a, b)| a.as_ref() == b.as_ref())
            {
                if paint.fragment() == fragment {
                    return Some(Arc::clone(paint));
                }
                scope = Some(Arc::clone(&paint.scope));
            }
        }
        let scope = match scope {
            Some(scope) => scope,
            None => {
                let root = match &self.recent[0] {
                    Some(previous) => Arc::clone(&previous.scope.root),
                    None => Arc::new(Root {
                        // Only the borrowed-slice API lacks an owning handle.
                        source: source
                            .cloned()
                            .unwrap_or_else(|| DrawingSource::Eager(Arc::new(xml.to_vec()))),
                        tag: stack[0].clone().into_owned(),
                    }),
                };
                Arc::new(Scope {
                    root,
                    parents: std::array::from_fn(|i| stack[i + 1].clone().into_owned()),
                    reader: OnceLock::new(),
                })
            },
        };
        let paint = Arc::new(Paint {
            scope,
            span,
            gradient,
            value: OnceLock::new(),
        });
        self.recent[1] = self.recent[0].replace(Arc::clone(&paint));
        Some(paint)
    }
}

impl Paint {
    fn fragment(&self) -> &[u8] {
        &self.scope.root.source.bytes()[self.span.clone()]
    }

    pub(in crate::objects) fn effects(&self, color: StopColor) -> &Effects {
        self.value
            .get_or_init(|| Box::new(self.read(color).unwrap_or_default()))
    }

    fn read(&self, color: StopColor) -> Option<Effects> {
        let reader = self
            .scope
            .reader
            .get_or_init(|| self.scope.prepare())
            .as_ref()?;
        let dml = reader.dml;
        let mut r = reader.template.clone();
        *r.get_mut() = self.fragment();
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
                        // A successful read consumed the whole property. Only
                        // unrecognized markup still needs to be skipped.
                        if let Some(next) = fx.read(&tag, &r, empty, color) {
                            r = next;
                            continue;
                        }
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
