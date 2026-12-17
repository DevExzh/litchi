//! Positional writes may use only a physical list shared with navigation.
//! A declaration such as `.../ma&#x69;n` can make an extra sibling visible
//! to the edit resolver. Check the whole parent, including later siblings,
//! before accepting any of its physical ranges.

use std::ops::Range;

use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};
use litchi_ooxml_common::xml::{DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, PrefixDeclaration, ResolveResult};
use quick_xml::reader::NsReader;

use super::{PRESENTATIONML_NAMESPACE, STRICT_PRESENTATIONML_NAMESPACE};
use crate::{Error, Result};

#[derive(Clone, Copy)]
pub(crate) enum Selection {
    Grid,
    InsertGrid,
    InsertText,
    Cells,
    Text,
}

#[derive(Clone, Copy)]
enum Parent {
    Drawing,
    Graphic,
    Data,
    Table,
    Grid,
    Row,
    Cell,
    Body,
    Paragraph,
    Leaf,
}

impl Parent {
    fn child(self, local: &[u8], selection: Selection) -> Option<(Self, bool)> {
        use Parent::{Body, Cell, Data, Drawing, Graphic, Grid, Leaf, Paragraph, Row, Table};
        Some(match (self, local) {
            (Drawing, b"graphic") => (Graphic, false),
            (Graphic, b"graphicData") => (Data, false),
            (Data, b"tbl") => (Table, false),
            (Table, b"tblGrid") if matches!(selection, Selection::Grid | Selection::InsertGrid) => {
                (Grid, false)
            },
            (Grid, b"gridCol") => (Leaf, false),
            (Table, b"tr") => (Row, false),
            (Row, b"tc") => (Cell, false),
            (Drawing | Cell, b"txBody")
                if matches!(selection, Selection::Text | Selection::InsertText) =>
            {
                (Body, matches!(self, Drawing))
            },
            (Body, b"p") => (Paragraph, false),
            (Paragraph, b"r" | b"br" | b"fld") => (Leaf, false),
            _ => return None,
        })
    }
}

pub(crate) fn check(
    xml: &[u8],
    drawing: Range<usize>,
    selection: Selection,
    operation: &'static str,
) -> Result<()> {
    // A lexical and a decoded namespace can select different elements only
    // if the binding contains a reference. Avoid an extra scan otherwise.
    let inserting = matches!(selection, Selection::InsertGrid | Selection::InsertText);
    if memchr::memchr(b'&', &xml[..drawing.end]).is_none()
        && (!inserting || memchr::memmem::find(&xml[drawing.clone()], b"extLst").is_none())
    {
        return Ok(());
    }
    let mut reader = NsReader::from_reader(&xml[drawing.clone()]);
    if drawing.start != 0 {
        let inherited = InScopeNamespaces::at_offset(xml, drawing.start, &Limits::default())?;
        for (prefix, uri) in inherited.iter() {
            let key = if prefix.is_empty() {
                PrefixDeclaration::Default
            } else {
                PrefixDeclaration::Named(prefix)
            };
            reader
                .resolver_mut()
                .add(key, Namespace(uri))
                .map_err(|e| Error::Xml(e.to_string()))?;
        }
    }
    let mut stack = Vec::<(Parent, bool)>::new();
    loop {
        let (ns, event) = reader.read_resolved_event()?;
        match event {
            Event::Start(ref tag) | Event::Empty(ref tag) => {
                let parent = if let Some((parent, ended)) = stack.last_mut() {
                    if inserting
                        && matches!(
                            parent,
                            Parent::Table
                                | Parent::Grid
                                | Parent::Row
                                | Parent::Paragraph
                                | Parent::Body
                        )
                        && tag.local_name().as_ref() == b"extLst"
                    {
                        if let ResolveResult::Bound(Namespace(raw)) = &ns {
                            let uri = litchi_opc::xml_namespace::decoded_uri(raw, tag.decoder())?;
                            if [DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE]
                                .contains(&uri.as_bytes())
                            {
                                *ended = true;
                            }
                        }
                    }
                    let (next, presentation) =
                        match parent.child(tag.local_name().as_ref(), selection) {
                            Some(step) => step,
                            None => {
                                if matches!(event, Event::Start(_)) {
                                    reader.read_to_end(tag.name())?;
                                }
                                continue;
                            },
                        };
                    let wanted = if presentation {
                        [PRESENTATIONML_NAMESPACE, STRICT_PRESENTATIONML_NAMESPACE]
                    } else {
                        [DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE]
                    };
                    let member = if let ResolveResult::Bound(Namespace(uri)) = ns {
                        let lexical = wanted.contains(&uri);
                        if !lexical && uri.contains(&b'&') {
                            let decoded =
                                litchi_opc::xml_namespace::decoded_uri(uri, tag.decoder())?;
                            if wanted.contains(&decoded.as_bytes()) {
                                return Err(Error::refused(
                                    RefusalKind::UnsupportedContent,
                                    operation,
                                    "the document and edit namespace scopes select different siblings",
                                ));
                            }
                        }
                        lexical
                    } else {
                        false
                    };
                    if !member {
                        if matches!(event, Event::Start(_)) {
                            reader.read_to_end(tag.name())?;
                        }
                        continue;
                    }
                    if *ended {
                        return Err(Error::refused(
                            RefusalKind::UnsupportedContent,
                            operation,
                            "an addressable element follows the parent extension list",
                        ));
                    }
                    next
                } else {
                    Parent::Drawing
                };
                if matches!(event, Event::Start(_)) {
                    stack.push((parent, false));
                }
            },
            Event::End(_) => {
                stack.pop();
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}
