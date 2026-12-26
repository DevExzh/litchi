//! Text effects a note run inherits from the styles part. A Word 2010 text
//! fill or outline in the document defaults, in the run's character style or
//! in its paragraph's style, each through `w:basedOn`, paints the run's
//! glyphs over `w:color` just as one in the run's own properties does.

use super::runs::{Run, WORD_2010};
use crate::namespace::is_wordprocessing_namespace;
use crate::styles::Type;
use crate::styles::catalog::{Catalog, Entry};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, PrefixDeclaration, ResolveResult};
use quick_xml::reader::NsReader;

/// The deepest element nesting the effect scan follows.
const MAX_DEPTH: usize = 256;

/// Styles whose child elements Word ignores ([MS-OI29500] 2.1.242a).
const IGNORED: [&str; 3] = ["DefaultParagraphFont", "NoList", "TableNormal"];

/// The text effects of a styles part, for the runs of one note.
pub(super) struct Inherited {
    /// The document-default run properties paint the glyphs.
    defaults: bool,
    styles: Option<Styles>,
}

/// The type of `entry`: a style without `w:type` is a paragraph style
/// (ECMA-376 Part 1 §17.7.4.17).
fn kind(entry: &Entry) -> Type {
    entry.kind().unwrap_or(Type::Paragraph)
}

/// Whether a style, through its `w:basedOn` chain, paints the glyphs.
#[derive(Clone, Copy, PartialEq, Eq)]
enum State {
    Unknown,
    /// On the chain being walked; meeting it again closes a cycle.
    Visiting,
    Known(bool),
}

/// The styles of the part, each answered at most once.
struct Styles {
    catalog: Catalog,
    /// Style positions ordered by identifier, then by position, so the first
    /// style of an identifier is found as [`Catalog::get`] finds it.
    order: Vec<usize>,
    /// The default character and paragraph styles: the last of each type
    /// marked `w:default`, as ECMA-376 Part 1 §17.7.4.17 specifies.
    default_character: Option<usize>,
    default_paragraph: Option<usize>,
    state: Vec<State>,
    /// Run property fragments scanned, for the cost tests.
    #[cfg(test)]
    scans: usize,
}

impl Inherited {
    /// Read the styles part `xml`. A part the readers cannot read leaves the
    /// note's own markup to decide, as without a styles part.
    pub(super) fn new(xml: Option<std::sync::Arc<Vec<u8>>>) -> Self {
        let Some(xml) = xml else {
            return Self {
                defaults: false,
                styles: None,
            };
        };
        Self {
            defaults: paints(
                &xml,
                &[],
                &[b"styles", b"docDefaults", b"rPrDefault", b"rPr"],
            ),
            styles: Catalog::from_xml(xml).ok().map(Styles::new),
        }
    }

    /// Whether `run`, in a paragraph whose first own `w:pStyle` is
    /// `paragraph`, inherits a text fill or outline. A run naming no
    /// character style, a missing one or one of another type takes the
    /// default character style, and a paragraph likewise the default
    /// paragraph style.
    pub(super) fn paints(&mut self, run: &Run, paragraph: Option<&Option<String>>) -> bool {
        if self.defaults {
            return true;
        }
        let Some(styles) = &mut self.styles else {
            return false;
        };
        let character = styles.named(
            run.style.as_ref(),
            Type::Character,
            styles.default_character,
        );
        let paragraph = styles.named(paragraph, Type::Paragraph, styles.default_paragraph);
        character.is_some_and(|at| styles.resolve(at))
            || paragraph.is_some_and(|at| styles.resolve(at))
    }
}

impl Styles {
    fn new(catalog: Catalog) -> Self {
        let entries = catalog.entries();
        let mut order: Vec<usize> = (0..entries.len()).collect();
        litchi_core::sort::by(&mut order, |a, b| entries[*a].id().cmp(entries[*b].id()));
        let default = |wanted| {
            entries
                .iter()
                .rposition(|entry| entry.is_default() && kind(entry) == wanted)
        };
        Self {
            default_character: default(Type::Character),
            default_paragraph: default(Type::Paragraph),
            state: vec![State::Unknown; entries.len()],
            order,
            catalog,
            #[cfg(test)]
            scans: 0,
        }
    }

    /// The position of the first style with identifier `id`.
    fn find(&self, id: &str) -> Option<usize> {
        let entries = self.catalog.entries();
        let at = self
            .order
            .partition_point(|position| entries[*position].id() < id);
        self.order
            .get(at)
            .copied()
            .filter(|position| entries[*position].id() == id)
    }

    /// The style a first `w:rStyle` or `w:pStyle` element selects: the one
    /// it names when that is of type `wanted`, otherwise `default`.
    fn named(
        &self,
        element: Option<&Option<String>>,
        wanted: Type,
        default: Option<usize>,
    ) -> Option<usize> {
        element
            .and_then(Option::as_deref)
            .and_then(|id| self.find(id))
            .filter(|at| kind(&self.catalog.entries()[*at]) == wanted)
            .or(default)
    }

    /// Whether the style at `start` or a style it is based on paints the
    /// glyphs. The chain follows `w:basedOn` to styles of the same type and
    /// ends at a cycle; every style walked keeps the answer, so each style's
    /// properties are scanned at most once.
    fn resolve(&mut self, start: usize) -> bool {
        let mut path = Vec::new();
        let mut current = Some(start);
        let answer = loop {
            let Some(at) = current else { break false };
            match self.state[at] {
                State::Known(answer) => break answer,
                State::Visiting => break false,
                State::Unknown => {},
            }
            self.state[at] = State::Visiting;
            path.push(at);
            let entry = &self.catalog.entries()[at];
            if IGNORED.contains(&entry.id()) {
                break false;
            }
            #[cfg(test)]
            {
                self.scans += 1;
            }
            if self
                .catalog
                .run_properties_xml(entry)
                .is_some_and(|(xml, bindings)| paints(&xml, &bindings, &[b"r", b"rPr"]))
            {
                break true;
            }
            current = entry
                .based_on()
                .and_then(|parent| self.find(parent))
                .filter(|parent| kind(&self.catalog.entries()[*parent]) == kind(entry));
        };
        for at in path {
            self.state[at] = State::Known(answer);
        }
        answer
    }
}

/// Whether the run properties reached through the WordprocessingML elements
/// `path` from the root of `xml`, read with `inherited` in scope, hold a
/// Word 2010 `textFill` or `textOutline` as a property extension: a child
/// in another namespace, or nested only in such children. A change
/// snapshot's properties are not the run's. XML the scan cannot read holds
/// none.
fn paints(xml: &[u8], inherited: &[(Option<Vec<u8>>, Vec<u8>)], path: &[&[u8]]) -> bool {
    let mut reader = NsReader::from_reader(xml);
    for (prefix, namespace) in inherited {
        let prefix = prefix
            .as_deref()
            .map_or(PrefixDeclaration::Default, PrefixDeclaration::Named);
        if reader
            .resolver_mut()
            .add(prefix, Namespace(namespace))
            .is_err()
        {
            return false;
        }
    }
    // Per open element: whether it lies on `path` (`Path`), is the run
    // properties or an extension inside them (`Region`), or neither.
    #[derive(Clone, Copy, PartialEq, Eq)]
    enum Open {
        Path,
        Region,
        Other,
    }
    let mut open: Vec<Open> = Vec::new();
    loop {
        let Ok(event) = reader.read_event() else {
            return false;
        };
        let (tag, empty) = match &event {
            Event::Start(tag) => (tag, false),
            Event::Empty(tag) => (tag, true),
            Event::End(_) => {
                open.pop();
                continue;
            },
            Event::Eof => return false,
            _ => continue,
        };
        if open.len() >= MAX_DEPTH {
            return false;
        }
        let resolved = reader.resolver().resolve_element(tag.name()).0;
        let local = tag.local_name();
        let local = local.as_ref();
        let parent = open.last().copied();
        let on_path = parent.is_none_or(|parent| parent == Open::Path);
        let state = if on_path
            && open.len() < path.len()
            && is_wordprocessing_namespace(&resolved)
            && local == path[open.len()]
        {
            if open.len() + 1 == path.len() {
                Open::Region
            } else {
                Open::Path
            }
        } else if parent == Some(Open::Region)
            && matches!(resolved, ResolveResult::Bound(_))
            && !is_wordprocessing_namespace(&resolved)
        {
            if matches!(
                resolved,
                ResolveResult::Bound(namespace) if namespace.as_ref() == WORD_2010
            ) && matches!(local, b"textFill" | b"textOutline")
            {
                return true;
            }
            Open::Region
        } else {
            Open::Other
        };
        if !empty {
            open.push(state);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";

    fn defaults(styles: &str) -> bool {
        Inherited::new(Some(std::sync::Arc::new(styles.as_bytes().to_vec()))).defaults
    }

    #[test]
    fn document_defaults_paint_only_through_their_run_properties() {
        let fill = format!(r#"<x:textFill xmlns:x="{W14}"><x:noFill/></x:textFill>"#);
        let wrap = |inner: &str| format!(r#"<w:styles xmlns:w="{W}">{inner}</w:styles>"#);
        assert!(defaults(&wrap(&format!(
            "<w:docDefaults><w:rPrDefault><w:rPr>{fill}</w:rPr></w:rPrDefault></w:docDefaults>"
        ))));
        // Paragraph defaults, a change snapshot and a stray prefix do not.
        for inner in [
            format!("<w:docDefaults><w:pPrDefault><w:pPr><w:rPr>{fill}</w:rPr></w:pPr></w:pPrDefault></w:docDefaults>"),
            format!("<w:docDefaults><w:rPrDefault><w:rPr><w:rPrChange><w:rPr>{fill}</w:rPr></w:rPrChange></w:rPr></w:rPrDefault></w:docDefaults>"),
            "<w:docDefaults><w:rPrDefault><w:rPr><w14:textFill xmlns:w14=\"urn:other\"/></w:rPr></w:rPrDefault></w:docDefaults>".to_owned(),
            format!("<w:docDefaults/><w:latentStyles>{fill}</w:latentStyles>"),
        ] {
            assert!(!defaults(&wrap(&inner)), "{inner}");
        }
        assert!(!defaults("<not-xml"));
    }

    fn styles(chain: &str) -> Styles {
        let xml = format!(r#"<w:styles xmlns:w="{W}">{chain}</w:styles>"#);
        Styles::new(Catalog::from_xml(std::sync::Arc::new(xml.into_bytes())).unwrap())
    }

    #[test]
    fn each_style_is_scanned_once_however_many_runs_ask() {
        let link = |i: usize, parent: usize| {
            format!(
                r#"<w:style w:type="character" w:styleId="S{i}"><w:basedOn w:val="S{parent}"/><w:rPr><w:b/></w:rPr></w:style>"#
            )
        };
        let chain: String = (0..4000).map(|i| link(i, i + 1)).collect();
        let mut chain = styles(&chain);
        let start = chain.find("S0").unwrap();
        for _ in 0..250 {
            assert!(!chain.resolve(start));
        }
        assert_eq!(chain.scans, 4000);
        // A cycle is walked once too, from any of its styles.
        let cycle: String = (0..3000).map(|i| link(i, (i + 1) % 3000)).collect();
        let mut cycle = styles(&cycle);
        for i in (0..3000).step_by(7) {
            let at = cycle.find(&format!("S{i}")).unwrap();
            assert!(!cycle.resolve(at));
        }
        assert_eq!(cycle.scans, 3000);
    }
}
