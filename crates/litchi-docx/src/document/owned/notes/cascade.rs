//! Resolve the properties that select the visible content and font slots
//! of a note. The source is the staged styles part, projected as for reads.

use super::guard::{Target, complex};
use super::{Edit, Package, Result, part_scan};
use crate::properties::{self, Run};
use crate::styles::{Type, catalog::Catalog};
use std::borrow::Cow;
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

#[derive(Default)]
pub(super) struct RunStyles {
    catalog: Option<Catalog>,
    defaults: Selection,
}

fn visibility_markup(xml: &[u8]) -> Result<bool> {
    // XML local names cannot use character references. A negative result
    // avoids parsing a style catalog for an ordinary text assignment.
    let text = std::str::from_utf8(xml).map_err(|_| complex())?;
    // This also examines every Choice and Fallback. Projecting a branch
    // cannot introduce a name that occurs in none of its source elements.
    Ok(text.contains("anish") || text.contains("webHidden"))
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

impl RunStyles {
    pub(super) fn load(raw: Option<Arc<Vec<u8>>>, text_only: bool) -> Result<Self> {
        let Some(raw) = raw else {
            return Ok(Self::default());
        };
        let xml = match litchi_ooxml_common::mce::process_ooxml(&raw).map_err(|_| complex())? {
            Cow::Borrowed(_) => raw,
            Cow::Owned(bytes) => Arc::new(bytes),
        };
        if text_only && !visibility_markup(&xml)? {
            return Ok(Self::default());
        }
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

    pub(super) fn for_run(&self, direct: &Run, paragraph: Option<&str>) -> Result<Selection> {
        let mut selected = self.resolve(direct.style.as_deref(), paragraph)?;
        selected.apply(direct, false)?;
        Ok(selected)
    }
}

impl Edit<Package> {
    pub(super) fn note_styles(&self) -> Result<Option<Arc<Vec<u8>>>> {
        self.related_part(super::super::styles::styles_relationship(self.is_strict()?))?
            .map(|(name, _)| self.part_payload(&name)?.ok_or_else(complex))
            .transpose()
    }

    /// Plain notes retain the first contributing run. A rich note can only
    /// be accepted unchanged, and only when there is no possible hiding.
    pub(super) fn replacement_source(&self, target: &Target, equal: bool) -> Result<usize> {
        let raw = match self.note_styles()? {
            Some(raw) if visibility_markup(&raw)? => Some(raw),
            _ => None,
        };
        if !target.visibility && raw.is_none() {
            return Ok(0);
        }
        Self::visible_source(target, equal, raw)
    }

    fn visible_source(target: &Target, equal: bool, raw: Option<Arc<Vec<u8>>>) -> Result<usize> {
        let styles = RunStyles::load(raw, true)?;
        if target.rich {
            return Err(complex());
        }
        if target.runs.is_empty() {
            if styles
                .resolve(None, target.first_style.as_deref())?
                .hidden(None, None)?
            {
                return Err(complex());
            }
            return Ok(0);
        }
        for (index, run) in target.runs.iter().enumerate() {
            let selected = styles.resolve(
                run.character_style.as_deref(),
                run.paragraph_style.as_deref(),
            )?;
            let hidden = selected.hidden(run.vanish, run.web_hidden)?;
            if equal {
                if hidden {
                    return Err(complex());
                }
            } else if !hidden {
                return Ok(index);
            }
        }
        if equal { Ok(0) } else { Err(complex()) }
    }
}
