//! Resolve the style properties that decide a note run's visibility and
//! font slots. A styles part holding compatibility blocks is resolved under
//! every reading a consumer may select, and a result counts only when all
//! readings agree.

use super::guard::{Direct, MARKUP_COMPATIBILITY, complex};
use super::{Edit, Package, Result, part_scan};
use crate::properties::{self, Run};
use crate::styles::{Type, catalog::Catalog};
use std::sync::Arc;

#[derive(Default, Clone)]
pub(super) struct Selection {
    pub cs: bool,
    pub rtl: bool,
    pub fonts: properties::Fonts,
    pub east_language: Option<String>,
    vanish: bool,
    web_hidden: bool,
    ambiguous: bool,
}

impl Selection {
    fn apply(&mut self, run: &Run, style: bool) -> Result<()> {
        if run.invalid_properties().any(|name| {
            matches!(
                name,
                "vanish" | "webHidden" | "specVanish" | "cs" | "rtl" | "rFonts" | "lang"
            )
        }) {
            return Err(complex());
        }
        if let Some(value) = run.vanish {
            // ECMA-376 §17.7.3. In a style, false leaves the inherited
            // value alone. Direct formatting is absolute.
            self.vanish = if style { self.vanish ^ value } else { value };
        }
        // specVanish applies to paragraph marks only.
        // Writer also suppresses webHidden content in printed output.
        self.web_hidden = run.web_hidden.unwrap_or(self.web_hidden);
        self.cs = run.complex_script.unwrap_or(self.cs);
        self.rtl = run.right_to_left.unwrap_or(self.rtl);
        if let Some(fonts) = &run.fonts {
            let dst = &mut self.fonts;
            dst.hint = fonts.hint.or(dst.hint);
            // A nearer literal also replaces an inherited theme, and vice versa.
            if fonts.ascii.is_some() || fonts.ascii_theme.is_some() {
                dst.ascii.clone_from(&fonts.ascii);
                dst.ascii_theme = fonts.ascii_theme;
            }
            if fonts.h_ansi.is_some() || fonts.h_ansi_theme.is_some() {
                dst.h_ansi.clone_from(&fonts.h_ansi);
                dst.h_ansi_theme = fonts.h_ansi_theme;
            }
            if fonts.east_asia.is_some() || fonts.east_asia_theme.is_some() {
                dst.east_asia.clone_from(&fonts.east_asia);
                dst.east_asia_theme = fonts.east_asia_theme;
            }
            if fonts.complex_script.is_some() || fonts.complex_script_theme.is_some() {
                dst.complex_script.clone_from(&fonts.complex_script);
                dst.complex_script_theme = fonts.complex_script_theme;
            }
        }
        if let Some(east) = run
            .language
            .as_ref()
            .and_then(|lang| lang.east_asia.as_ref())
        {
            self.east_language = Some(east.clone());
        }
        Ok(())
    }

    fn hidden(&self, vanish: Option<bool>, web_hidden: Option<bool>) -> Result<bool> {
        if vanish.is_none() && self.ambiguous {
            return Err(complex());
        }
        Ok(vanish.unwrap_or(self.vanish) || web_hidden.unwrap_or(self.web_hidden))
    }
}

/// Whether a run shows, as every reading of the styles and the run's own
/// properties decides it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Visibility {
    Visible,
    Hidden,
    Unknown,
}

/// The styles of one reading of the styles part.
#[derive(Default)]
struct Reading {
    catalog: Option<Catalog>,
    defaults: Selection,
}

// The style catalog indexes structural names by local name. Prove those
// names are Word names before relying on that index for a visible edit.
fn validate_style_names(xml: &[u8]) -> Result<()> {
    use crate::namespace::is_wordprocessing_namespace;
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    use quick_xml::reader::NsReader;

    let mut reader = NsReader::from_reader(xml);
    let mut parents = vec![0u16];
    loop {
        let event = reader.read_event().map_err(|_| complex())?;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if parents.len() > 256 {
                    return Err(complex());
                }
                let local = tag.local_name();
                let bit = match local.as_ref() {
                    b"docDefaults" => 1,
                    b"rPrDefault" => 2,
                    b"rPr" => 4,
                    b"basedOn" => 8,
                    b"vanish" => 16,
                    b"webHidden" => 32,
                    b"cs" => 64,
                    b"rtl" => 128,
                    _ => 0,
                };
                let scope = reader.resolver();
                let structural = bit != 0 || matches!(local.as_ref(), b"style" | b"styles");
                if structural && !is_wordprocessing_namespace(&scope.resolve_element(tag.name()).0)
                {
                    return Err(complex());
                }
                let seen = parents.last_mut().ok_or_else(complex)?;
                if *seen & bit != 0 {
                    return Err(complex());
                }
                *seen |= bit;
                if structural || tag.attributes_raw().contains(&b'&') {
                    let mut attrs = 0u8;
                    for attr in tag.checked_attributes() {
                        let attr = attr.map_err(|_| complex())?;
                        if attr.key.as_ref() == b"xmlns" || attr.key.as_ref().starts_with(b"xmlns:")
                        {
                            if attr.value.contains(&b'&') {
                                return Err(complex());
                            }
                            continue;
                        }
                        let mask = match (local.as_ref(), attr.key.local_name().as_ref()) {
                            (b"style", b"styleId") => 1,
                            (b"style", b"type") => 2,
                            (b"style", b"default") => 4,
                            (b"basedOn", b"val") => 8,
                            _ => continue,
                        };
                        if attrs & mask != 0
                            || !is_wordprocessing_namespace(&scope.resolve_attribute(attr.key).0)
                        {
                            return Err(complex());
                        }
                        attrs |= mask;
                    }
                }
                if open {
                    parents.push(0);
                }
            },
            Event::End(_) => {
                parents.pop().ok_or_else(complex)?;
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

impl Reading {
    fn load(xml: Arc<Vec<u8>>) -> Result<Self> {
        validate_style_names(&xml)?;
        let catalog = Catalog::from_xml(xml)?;
        let mut seen = std::collections::HashSet::new();
        for entry in catalog.entries() {
            if !seen.insert(entry.id()) {
                return Err(complex());
            }
        }
        for kind in [Type::Paragraph, Type::Character] {
            if catalog
                .entries()
                .iter()
                .filter(|e| e.is_default() && e.kind() == Some(kind))
                .nth(1)
                .is_some()
            {
                return Err(complex());
            }
        }
        let tree = part_scan::scan_kept(catalog.xml(), 3, |name| name == b"docDefaults")?;
        let mut defaults = Selection::default();
        if let Some(mark) = tree
            .child(0, b"docDefaults")
            .and_then(|at| tree.child(at, b"rPrDefault"))
            .and_then(|at| tree.child(at, b"rPr"))
        {
            let element = &tree.elements[mark];
            let xml = part_scan::wrap(
                &element.prefix,
                "r",
                &catalog.xml()[element.start..element.end],
            );
            defaults.apply(&properties::parse_run(&xml, &tree.bindings(mark))?, false)?;
        }
        Ok(Self {
            catalog: Some(catalog),
            defaults,
        })
    }

    fn resolve(&self, character: Option<&str>, paragraph: Option<&str>) -> Result<Selection> {
        let mut selected = self.defaults.clone();
        let Some(catalog) = &self.catalog else {
            return Ok(selected);
        };
        for (id, kind) in [(paragraph, Type::Paragraph), (character, Type::Character)] {
            let mut next = id.and_then(|key| catalog.get(key)).or_else(|| {
                catalog
                    .entries()
                    .iter()
                    .find(|entry| entry.is_default() && entry.kind() == Some(kind))
            });
            let mut chain = Vec::new();
            while let Some(entry) = next {
                if chain.len() >= 128 || entry.kind() != Some(kind) {
                    return Err(complex());
                }
                chain.push(entry);
                next = entry
                    .based_on()
                    .map(|key| catalog.get(key).ok_or_else(complex))
                    .transpose()?;
            }
            let mut previous = false;
            for entry in chain.into_iter().rev() {
                let properties = catalog.run_properties(entry)?;
                // Some renderers replace rather than toggle a second value
                // within a basedOn chain. A direct override settles either
                // interpretation. Otherwise the source cannot be proved.
                if let Some(value) = properties.vanish {
                    selected.ambiguous |= previous;
                    previous |= value;
                }
                selected.apply(&properties, true)?;
            }
        }
        Ok(selected)
    }
}

/// The styles part under each reading of its compatibility blocks.
pub(super) struct Styles {
    readings: Vec<Result<Reading>>,
}

impl Styles {
    /// The styles of `raw`, or document defaults alone without a part.
    pub(super) fn load(raw: Option<&Arc<Vec<u8>>>) -> Self {
        let readings = match raw.map(readings) {
            None => vec![Ok(Reading::default())],
            Some(Ok(readings)) => readings.into_iter().map(Reading::load).collect(),
            Some(Err(error)) => vec![Err(error)],
        };
        Self { readings }
    }

    /// The visibility of a run with `direct` properties in a paragraph of
    /// `paragraph` style. An unresolvable reading leaves it unknown.
    pub(super) fn visibility(&self, direct: &[Direct], paragraph: Option<&str>) -> Visibility {
        let mut seen = None;
        for reading in &self.readings {
            let Ok(reading) = reading else {
                return Visibility::Unknown;
            };
            for variant in direct {
                let hidden = reading
                    .resolve(variant.style.as_deref(), paragraph)
                    .and_then(|selected| selected.hidden(variant.vanish, variant.web_hidden));
                match (hidden, seen) {
                    (Err(_), _) => return Visibility::Unknown,
                    (Ok(hidden), Some(before)) if hidden != before => return Visibility::Unknown,
                    (Ok(hidden), _) => seen = Some(hidden),
                }
            }
        }
        match seen {
            Some(false) => Visibility::Visible,
            Some(true) => Visibility::Hidden,
            None => Visibility::Unknown,
        }
    }

    /// The script and font selection of a run under each reading.
    pub(super) fn selections(
        &self,
        direct: &Run,
        paragraph: Option<&str>,
    ) -> Result<Vec<Selection>> {
        self.readings
            .iter()
            .map(|reading| {
                let reading = reading.as_ref().map_err(|_| complex())?;
                let mut selected = reading.resolve(direct.style.as_deref(), paragraph)?;
                selected.apply(direct, false)?;
                Ok(selected)
            })
            .collect()
    }
}

/// Whether a styles part names a visibility property at all. An element
/// name cannot be written with character references, so a part without
/// these bytes holds no such element; a part with them is resolved in full.
pub(super) fn may_hide(xml: &[u8]) -> bool {
    [b"vanish".as_slice(), b"webHidden"]
        .iter()
        .any(|name| xml.windows(name.len()).any(|window| window == *name))
}

/// One payload per reading of the part's compatibility blocks: as the
/// style reader skips them, with every block's fallback, and with every
/// block's first, second and later choice. Branch content moves out of the
/// block's scope, so a block declaration that would change whether a name
/// is a WordprocessingML name has no single reading.
fn readings(raw: &Arc<Vec<u8>>) -> Result<Vec<Arc<Vec<u8>>>> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    use quick_xml::name::{Namespace, ResolveResult};
    use quick_xml::reader::NsReader;

    struct Block {
        range: std::ops::Range<usize>,
        choices: Vec<std::ops::Range<usize>>,
        fallback: Option<std::ops::Range<usize>>,
    }
    let xml = raw.as_slice();
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let offset = |position| origin.offset(position).ok_or_else(complex);
    let mut reader = NsReader::from_reader(xml);
    let mut blocks: Vec<Block> = Vec::new();
    // Depth of the open block and of its open branch, with the branch's
    // content start.
    let mut block = None::<usize>;
    let mut branch = None::<(usize, usize, bool)>;
    let mut depth = 0usize;
    // Declarations in scope: depth, prefix and whether the namespace is a
    // WordprocessingML namespace.
    let mut scopes: Vec<(usize, Option<Vec<u8>>, bool)> = Vec::new();
    // Block declarations whose meaning differs outside the block.
    let mut moved: Vec<(usize, Option<Vec<u8>>)> = Vec::new();
    let is_word = |uri: &[u8]| {
        uri == crate::namespace::WORDPROCESSINGML_NAMESPACE
            || uri == crate::namespace::STRICT_WORDPROCESSINGML_NAMESPACE
    };
    loop {
        let start = offset(reader.buffer_position())?;
        let event = reader.read_event().map_err(|_| complex())?;
        let end = offset(reader.buffer_position())?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let empty = matches!(event, Event::Empty(_));
                let resolver = reader.resolver();
                let compatibility = matches!(
                    resolver.resolve_element(tag.name()).0,
                    ResolveResult::Bound(Namespace(uri)) if uri == MARKUP_COMPATIBILITY
                );
                let local = tag.local_name();
                let structural = compatibility
                    && matches!(
                        local.as_ref(),
                        b"AlternateContent" | b"Choice" | b"Fallback"
                    );
                if tag
                    .attributes_raw()
                    .windows(5)
                    .any(|window| window == b"xmlns")
                {
                    let mut declared = Vec::new();
                    for attr in tag.checked_attributes() {
                        let attr = attr.map_err(|_| complex())?;
                        let prefix = match attr.key.as_ref() {
                            b"xmlns" => None,
                            key => match key.strip_prefix(b"xmlns:") {
                                Some(prefix) => Some(prefix.to_vec()),
                                None => continue,
                            },
                        };
                        let word = is_word(&attr.value);
                        let outside = scopes
                            .iter()
                            .rev()
                            .find(|(_, declared, _)| *declared == prefix)
                            .is_some_and(|(_, _, word)| *word);
                        if structural && word != outside {
                            moved.push((depth, prefix.clone()));
                        }
                        declared.push((depth, prefix, word));
                    }
                    if !empty {
                        scopes.extend(declared);
                    }
                }
                // A name using such a declaration reads differently once
                // the branch content moves out of the block.
                if !moved.is_empty() {
                    let uses = |prefix: Option<&[u8]>| {
                        moved.iter().any(|(_, moved)| moved.as_deref() == prefix)
                    };
                    if uses(tag.name().prefix().map(|prefix| prefix.into_inner())) {
                        return Err(complex());
                    }
                    for attr in tag.checked_attributes() {
                        let key = attr.map_err(|_| complex())?.key;
                        if let Some(prefix) = key.prefix()
                            && prefix.as_ref() != b"xmlns"
                            && uses(Some(prefix.into_inner()))
                        {
                            return Err(complex());
                        }
                    }
                }
                match (block, branch, local.as_ref()) {
                    (None, None, b"AlternateContent") if structural => {
                        blocks.push(Block {
                            range: start..end,
                            choices: Vec::new(),
                            fallback: None,
                        });
                        if !empty {
                            block = Some(depth);
                        }
                    },
                    (Some(at), None, b"Choice" | b"Fallback") if structural && depth == at + 1 => {
                        let fallback = local.as_ref() == b"Fallback";
                        let current = blocks.last_mut().ok_or_else(complex)?;
                        if fallback && current.fallback.is_some() {
                            return Err(complex());
                        }
                        if empty {
                            if fallback {
                                current.fallback = Some(end..end);
                            } else {
                                current.choices.push(end..end);
                            }
                        } else {
                            branch = Some((depth, end, fallback));
                        }
                    },
                    (Some(_), _, _) if structural => return Err(complex()),
                    _ => {},
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(complex)?;
                while scopes.last().is_some_and(|(at, _, _)| *at >= depth) {
                    scopes.pop();
                }
                while moved.last().is_some_and(|(at, _)| *at >= depth) {
                    moved.pop();
                }
                if let Some((at, content, fallback)) = branch
                    && at == depth
                {
                    let current = blocks.last_mut().ok_or_else(complex)?;
                    if fallback {
                        current.fallback = Some(content..start);
                    } else {
                        current.choices.push(content..start);
                    }
                    branch = None;
                } else if block == Some(depth) {
                    blocks.last_mut().ok_or_else(complex)?.range.end = end;
                    block = None;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if blocks.is_empty() {
        return Ok(vec![Arc::clone(raw)]);
    }
    let most = blocks
        .iter()
        .map(|block| block.choices.len())
        .max()
        .unwrap_or(0);
    let mut readings = vec![Arc::clone(raw)];
    for choice in (0..most).map(Some).chain([None]) {
        let mut projected = Vec::with_capacity(xml.len());
        let mut cursor = 0;
        for block in &blocks {
            projected.extend_from_slice(&xml[cursor..block.range.start]);
            let selected = choice
                .and_then(|index| block.choices.get(index))
                .or(block.fallback.as_ref());
            if let Some(content) = selected {
                projected.extend_from_slice(&xml[content.clone()]);
            }
            cursor = block.range.end;
        }
        projected.extend_from_slice(&xml[cursor..]);
        readings.push(Arc::new(projected));
    }
    Ok(readings)
}

impl Edit<Package> {
    pub(super) fn note_styles(&self) -> Result<Option<Arc<Vec<u8>>>> {
        self.related_part(super::super::styles::styles_relationship(self.is_strict()?))?
            .map(|(name, _)| self.part_payload(&name)?.ok_or_else(complex))
            .transpose()
    }
}
