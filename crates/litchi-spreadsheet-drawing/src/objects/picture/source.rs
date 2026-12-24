//! Keep offsets into the drawing and resolve its paints on first use.
//! Neighbouring anchors usually share all four namespace scopes.

use super::{DML, Effects, STRICT_DML, STRICT_XDR, XDR};
use crate::objects::{Color, Element, Limits, Result, resolve, scan};
use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::chart::edit::formatting::StopColor;
use litchi_opc::{
    PackURI, PartData, Relationships,
    xml_attributes::BytesStartExt as _,
    xml_namespace::{decoded_uri, push_bindings},
};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::{DEFAULT_MAX_DECLARATIONS_PER_ELEMENT, Namespace, ResolveResult},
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

// XML names and namespace values cannot contain NUL. Separate fields and
// levels explicitly so an inner redeclaration never aliases an outer one.
fn scope_key(key: &mut String, tags: &[BytesStart<'_>]) -> Option<()> {
    key.clear();
    let mut declarations = Vec::new();
    for tag in tags {
        key.push_str(std::str::from_utf8(tag.name().as_ref()).ok()?);
        key.push('\0');
        for attr in tag.unchecked_attributes() {
            let Ok(attr) = attr else { break };
            if attr.key.as_namespace_binding().is_none() {
                continue;
            }
            if declarations.len() == DEFAULT_MAX_DECLARATIONS_PER_ELEMENT {
                return None;
            }
            let name = attr.key.as_ref();
            let at =
                declarations.partition_point(|a: &quick_xml::events::attributes::Attribute<'_>| {
                    a.key.as_ref() <= name
                });
            declarations.insert(at, attr);
        }
        for attr in declarations.drain(..) {
            key.push_str(std::str::from_utf8(attr.key.as_ref()).ok()?);
            key.push('\0');
            key.push_str(&decoded_uri(&attr.value, tag.decoder()).ok()?);
            key.push('\0');
        }
        key.push('\0');
    }
    Some(())
}

// The edit lookup also needs the resolved names that the inventory uses.
// Quick-xml keeps lexical bindings. Override only escaped drawing bindings
// at this level, leaving relationship and extension namespaces untouched.
pub(super) fn resolve_paint_bindings(
    resolver: &mut quick_xml::name::NamespaceResolver,
    tag: &BytesStart<'_>,
) -> quick_xml::Result<()> {
    for attr in tag.unchecked_attributes() {
        let Ok(attr) = attr else { break };
        if let Some(prefix) = attr.key.as_namespace_binding()
            && attr.value.contains(&b'&')
            && let Ok(uri) = decoded_uri(&attr.value, tag.decoder())
            && matches!(uri.as_ref(), DML | STRICT_DML | XDR | STRICT_XDR)
        {
            resolver.add(prefix, Namespace(uri.as_bytes()))?;
        }
    }
    Ok(())
}

struct Root {
    source: DrawingSource,
    name: String,
}

struct Scope {
    root: Arc<Root>,
    parents: String,
    reader: Option<Reader>,
}

struct Reader {
    template: NsReader<&'static [u8]>,
    dml: &'static str,
}

impl Reader {
    fn prepare(stack: &[BytesStart<'_>]) -> Option<Self> {
        let mut reader = NsReader::from_reader(&[][..]);
        let (mut xdr, mut dml) = (XDR, DML);
        for (i, tag) in stack.iter().enumerate() {
            let resolver = reader.resolver_mut();
            push_bindings(resolver, tag, tag.decoder()).ok()?;
            let ResolveResult::Bound(ns) = resolver.resolve_element(tag.name()).0 else {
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
    key: String,
    scopes: HashMap<String, usize>,
    recent: Vec<Recent>,
    // The parent tags of the previous paint and the scope they resolved to.
    tags: [Vec<u8>; 3],
    last: Option<usize>,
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
        self.scope.root.name == other.scope.root.name
            && self.scope.parents == other.scope.parents
            && self.fragment() == other.fragment()
    }
}

impl Cache {
    pub(in crate::objects) fn begin(&mut self, start: usize, gradient: bool) {
        self.gradient |= gradient;
        self.start.get_or_insert(start);
    }

    /// Find or add the scope of these parent tags.
    fn scope(
        &mut self,
        stack: &[BytesStart<'_>],
        xml: &[u8],
        source: Option<&DrawingSource>,
    ) -> Option<usize> {
        scope_key(&mut self.key, &stack[1..])?;
        let index = match self.scopes.get(&self.key) {
            Some(&index) => index,
            None => {
                let root = if let Some(first) = self.recent.first() {
                    Arc::clone(&first.scope.root)
                } else {
                    let mut name = String::new();
                    scope_key(&mut name, &stack[..1])?;
                    Arc::new(Root {
                        // Only the borrowed-slice API lacks an owning handle.
                        source: source
                            .cloned()
                            .unwrap_or_else(|| DrawingSource::Eager(Arc::new(xml.to_vec()))),
                        name,
                    })
                };
                let index = self.recent.len();
                self.scopes.insert(self.key.clone(), index);
                self.recent.push(Recent {
                    scope: Arc::new(Scope {
                        root,
                        parents: self.key.clone(),
                        reader: Reader::prepare(stack),
                    }),
                    paints: [None, None],
                });
                index
            },
        };
        for (last, tag) in self.tags.iter_mut().zip(&stack[1..]) {
            last.clear();
            last.extend_from_slice(tag);
        }
        self.last = Some(index);
        Some(index)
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
        // Neighbours mostly repeat their parent tags byte for byte.
        let repeated = self.last.filter(|_| {
            self.tags
                .iter()
                .zip(&stack[1..])
                .all(|(a, b)| a[..] == b[..])
        });
        let index = match repeated {
            Some(index) => index,
            None => self.scope(stack, xml, source)?,
        };
        let recent = &mut self.recent[index];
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
        let reader = self.scope.reader.as_ref()?;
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

    #[test]
    fn setting_an_effect_with_an_escaped_parent_binding_is_byte_identical() {
        use super::super::{PictureFormat, format_shape};
        let xml = concat!(
            "<x:wsDr xmlns:x='http://schemas.openxmlformats.org/drawingml/2006/spreadsheet&#68;rawing'>",
            "<x:oneCellAnchor><x:sp><x:nvSpPr><x:cNvPr id='1'/></x:nvSpPr>",
            "<x:spPr xmlns:d='http://schemas.openxmlformats.org/drawingml/2006/mai&#110;'>",
            "<d:effectLst><d:softEdge rad='12700'/></d:effectLst>",
            "</x:spPr></x:sp></x:oneCellAnchor></x:wsDr>",
        );
        let mut effects = Effects::default();
        effects.soft_edge = Some(Some(12700));
        let change = PictureFormat {
            effects: Some(Box::new(effects)),
            ..Default::default()
        };
        let result = format_shape(
            xml.as_bytes(),
            &Relationships::new("/xl/drawings".into()),
            0,
            &change,
            &Limits::DEFAULT,
        )
        .unwrap();
        assert!(result.is_none());
    }
}
