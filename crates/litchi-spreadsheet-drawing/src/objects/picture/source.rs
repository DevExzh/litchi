//! Keep offsets into the drawing and resolve its paints on first use.
//! Neighbouring anchors usually share all four namespace scopes.

use super::{DML, Effects, STRICT_DML, STRICT_XDR, XDR};
use crate::objects::{Color, Element, Limits, Result, resolve, scan};
use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::chart::edit::formatting::StopColor;
use litchi_opc::{
    PackURI, PartData, Relationships, xml_attributes::BytesStartExt as _,
    xml_namespace::decoded_uri,
};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::{DEFAULT_MAX_DECLARATIONS_PER_ELEMENT, Namespace, QName, ResolveResult},
};
use std::{
    collections::HashMap,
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

// Only the qualified name and namespace declarations affect how a paint
// is resolved. In particular, links to different cells share this context.
#[derive(Default, Eq, Hash, PartialEq)]
struct Tag {
    name: Vec<u8>,
    bindings: Vec<(Box<[u8]>, String)>,
}

impl Tag {
    fn read(&mut self, tag: &BytesStart<'_>) -> Option<()> {
        self.name.clear();
        self.name.extend_from_slice(tag.name().as_ref());
        self.bindings.clear();
        if tag.attributes_raw().is_empty() {
            return Some(());
        }
        for attr in tag.unchecked_attributes() {
            let Ok(attr) = attr else { break };
            if attr.key.as_namespace_binding().is_none() {
                continue;
            }
            if self.bindings.len() == DEFAULT_MAX_DECLARATIONS_PER_ELEMENT {
                return None;
            }
            let name = attr.key.as_ref();
            let uri = decoded_uri(&attr.value, tag.decoder()).ok()?;
            // Attribute order is immaterial. Preserve the order of any
            // duplicate declaration so the resolver still sees the last one.
            let at = self
                .bindings
                .partition_point(|(key, _)| key.as_ref() <= name);
            self.bindings.insert(at, (name.into(), uri.into_owned()));
        }
        Some(())
    }
}

struct Root {
    source: DrawingSource,
    tag: Tag,
}

struct Scope {
    root: Arc<Root>,
    parents: Arc<[Tag; 3]>,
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
            .chain(self.parents.iter())
            .enumerate()
        {
            let resolver = reader.resolver_mut();
            resolver.set_level(i as u16 + 1);
            for (key, uri) in &tag.bindings {
                resolver
                    .add(
                        QName(key).as_namespace_binding()?,
                        Namespace(uri.as_bytes()),
                    )
                    .ok()?;
            }
            let ResolveResult::Bound(ns) = resolver.resolve_element(QName(&tag.name)).0 else {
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
    root: Option<Option<Arc<Root>>>,
    parents: [Tag; 3],
    scopes: HashMap<Arc<[Tag; 3]>, Recent>,
}

struct Recent {
    scope: Arc<Scope>,
    paints: [Option<Arc<Paint>>; 2],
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
        for (parent, tag) in self.parents.iter_mut().zip(&stack[1..]) {
            parent.read(tag)?;
        }
        let recent = match self.scopes.get_mut(&self.parents) {
            Some(recent) => recent,
            None => {
                // Resolve the root once, even for a malformed declaration.
                let root = self
                    .root
                    .get_or_insert_with(|| {
                        let mut tag = Tag::default();
                        tag.read(&stack[0])?;
                        Some(Arc::new(Root {
                            // Only the borrowed-slice API lacks an owning handle.
                            source: source
                                .cloned()
                                .unwrap_or_else(|| DrawingSource::Eager(Arc::new(xml.to_vec()))),
                            tag,
                        }))
                    })
                    .as_ref()?;
                let parents = Arc::new(std::mem::take(&mut self.parents));
                let scope = Arc::new(Scope {
                    root: Arc::clone(root),
                    parents: Arc::clone(&parents),
                    reader: OnceLock::new(),
                });
                self.scopes.entry(parents).or_insert(Recent {
                    scope,
                    paints: [None, None],
                })
            },
        };
        // Bound the fragment comparisons even for a sheet of unique paints.
        for paint in recent.paints.iter().flatten() {
            if paint.fragment() == fragment {
                return Some(Arc::clone(paint));
            }
        }
        let paint = Arc::new(Paint {
            scope: Arc::clone(&recent.scope),
            span,
            gradient,
            value: OnceLock::new(),
        });
        recent.paints[1] = recent.paints[0].replace(Arc::clone(&paint));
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

#[cfg(test)]
mod tests {
    use super::super::effects::color;
    use super::*;

    fn paint(cache: &mut Cache, shape: &str, props: &str) -> Arc<Paint> {
        let xml = br#"<d:effectLst><d:softEdge rad="12700"/></d:effectLst>"#;
        let stack = [
            BytesStart::new("x:wsDr").with_attributes([("xmlns:x", XDR)]),
            BytesStart::new("x:twoCellAnchor"),
            BytesStart::from_content(shape, "x:sp".len()),
            BytesStart::from_content(props, "x:spPr".len()),
        ];
        cache.begin(0, false);
        cache.finish(&stack, xml, xml.len(), None).unwrap()
    }

    #[test]
    fn links_and_macro_names_do_not_split_a_namespace_scope() {
        let mut cache = Cache::default();
        let first = paint(
            &mut cache,
            &format!(r#"x:sp macro="m1" textlink="Sheet1!A1" xmlns:d="{DML}" xmlns:p="urn:p""#),
            "x:spPr",
        );
        assert_eq!(first.effects(color).soft_edge, Some(Some(12700)));
        for i in 1..=3 {
            let other = paint(
                &mut cache,
                &format!(r#"x:sp xmlns:d="urn:other{i}""#),
                "x:spPr",
            );
            assert_eq!(other.effects(color).soft_edge, None);
        }
        let again = paint(
            &mut cache,
            &format!(
                r#"x:sp xmlns:p="urn:&#112;" textlink="Sheet1!A2" macro="m2" xmlns:d="{}""#,
                DML.replace('/', "&#x2F;")
            ),
            "x:spPr bwMode='auto'",
        );
        assert!(Arc::ptr_eq(&first, &again));
        assert_eq!(cache.scopes.len(), 4);
    }

    #[test]
    fn a_deeper_binding_overrides_only_its_own_paint() {
        let mut cache = Cache::default();
        let shape = format!("x:sp xmlns:d='{DML}'");
        let hidden = paint(&mut cache, &shape, "x:spPr xmlns:d='urn:other'");
        let visible = paint(
            &mut cache,
            "x:sp xmlns:d='urn:other'",
            &format!("x:spPr xmlns:d='{DML}'"),
        );
        let inherited = paint(&mut cache, &shape, "x:spPr");
        assert_eq!(visible.effects(color).soft_edge, Some(Some(12700)));
        assert_eq!(hidden.effects(color).soft_edge, None);
        assert_eq!(inherited.effects(color).soft_edge, Some(Some(12700)));
    }
}
