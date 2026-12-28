//! Intern each combination of an ordinary cell style and ordered rules.
//! Copy the source style's properties, including attributes we don't model.

use super::super::{drawing, root_namespace_declared};
use super::splice;
use super::{
    BTreeMap, Fragment, OFFICE, Plan, Result, STYLE, Span, attribute, is_element, lookup, rule,
};
use crate::advanced::write_style_open;

struct Binding {
    span: usize,
    derived: bool,
    assigned: Option<String>,
    maps: String,
    plain: bool,
    rebuild: bool,
    touched: bool,
    used: bool,
}

#[derive(Default)]
pub(super) struct Styles {
    // Source names and display aliases resolve to the same semantic key.
    bases: BTreeMap<String, String>,
    names: BTreeMap<String, String>,
    mapped: BTreeMap<String, usize>,
    bindings: Vec<Binding>,
    pub(super) inconsistent: bool,
    positions: BTreeMap<String, usize>,
    added: Vec<(String, Option<String>, String)>,
    bind_formula: bool,
    next: usize,
}

// Fold the parsed events once per style. The same ordinary key and
// ordered map keys drive interning, restoration and publication checks.
// Formatting whitespace, comments and instructions stay in the source.
#[cold]
fn meaning(
    xml: &str,
    spans: &[Span],
    index: usize,
    names: &BTreeMap<String, String>,
) -> Result<(String, String)> {
    use quick_xml::events::Event;
    let s = &spans[index];
    let mut key = String::new();
    let mut maps = String::new();
    let mut reader = quick_xml::Reader::from_str(&xml[s.start..s.end]);
    let mut depth = 0usize;
    let mut text = String::new();
    let mut children = drawing::direct(spans, index, STYLE, "map").into_iter();
    let invalid = |_| super::super::invalid_error("invalid ODS style XML");
    loop {
        let start = s.start
            + usize::try_from(reader.buffer_position())
                .map_err(|_| super::super::invalid_error("invalid style offset"))?;
        let event = reader.read_event().map_err(invalid)?;
        // A reference, CDATA section or comment can split one text node.
        // Decide whether it was indentation only at the next element.
        if matches!(event, Event::Start(_) | Event::Empty(_) | Event::End(_)) && !text.is_empty() {
            if !text.as_bytes().iter().all(u8::is_ascii_whitespace) {
                key.push('\x02');
                key.push_str(&text);
                key.push('\0');
            }
            text.clear();
        }
        match event {
            Event::Start(ref t) | Event::Empty(ref t) => {
                let empty = matches!(event, Event::Empty(_));
                if depth == 1
                    && t.name().as_ref() == b"style:map"
                    && let Some(i) = children.next()
                    && let Some(map) = rule(xml, &spans[i])?.and_then(|r| super::map_key(&r, names))
                {
                    maps.push_str(&map);
                    if !empty {
                        reader.read_to_end(t.name()).map_err(invalid)?;
                    }
                    continue;
                }
                let (name, attrs, _) = super::super::tag_parts(&xml[start..])?;
                if depth > 0 {
                    key.push('<');
                    key.push_str(&name);
                    key.push('\0');
                }
                let mut ordered = BTreeMap::new();
                for (k, v) in attrs {
                    if k == "xmlns"
                        || k.starts_with("xmlns:")
                        || depth == 0 && matches!(k.as_str(), "style:name" | "style:family")
                    {
                        continue;
                    }
                    ordered.insert(k, v);
                }
                for (k, v) in ordered {
                    key.push_str(&k);
                    key.push('\0');
                    key.push_str(&v);
                    key.push('\0');
                }
                if empty {
                    if depth > 0 {
                        key.push('>');
                    }
                } else {
                    depth += 1;
                }
            },
            Event::End(_) => {
                depth -= 1;
                if depth > 0 {
                    key.push('>');
                }
            },
            Event::Text(t) => text.push_str(
                &t.xml_content(quick_xml::XmlVersion::Explicit1_0)
                    .map_err(|_| super::super::invalid_error("invalid ODS style text"))?,
            ),
            Event::CData(t) => text.push_str(
                &t.xml_content(quick_xml::XmlVersion::Explicit1_0)
                    .map_err(|_| super::super::invalid_error("invalid ODS style text"))?,
            ),
            Event::GeneralRef(r) => litchi_odf_common::core::xml::push_reference(&mut text, &r)?,
            Event::Eof => break,
            _ => {},
        }
    }
    Ok((key, maps))
}

fn plain(parent: &str) -> String {
    if parent.is_empty() {
        String::new()
    } else {
        format!("style:parent-style-name\0{parent}\0")
    }
}

// Distinct ordinary styles may have identical properties. Preserve the
// source name in the derived name, but only use it when the ordinary
// properties still agree. Map recognition itself is independent of names.
fn source_name(name: &str) -> Option<&str> {
    let (number, source) = name.strip_prefix("LitchiMap")?.split_once('_')?;
    number.parse::<usize>().ok()?;
    Some(source)
}

fn style_key(base: &mut String, source: Option<&str>) {
    if let Some(name) = source {
        base.push('\0');
        base.push_str(name);
    }
}

impl Styles {
    #[cold]
    pub(super) fn read(
        xml: &str,
        spans: &[Span],
        names: &BTreeMap<String, String>,
    ) -> Result<Self> {
        let mut styles = Self {
            bind_formula: !root_namespace_declared(xml, "of"),
            ..Self::default()
        };
        for (index, s) in spans.iter().enumerate() {
            if !s
                .parent
                .is_some_and(|p| is_element(&spans[p], OFFICE, "automatic-styles"))
            {
                continue;
            }
            let Some(name) = super::cell_style(xml, spans, index)? else {
                continue;
            };
            let (mut base, maps) = meaning(xml, spans, index, names)?;
            if !maps.is_empty() {
                styles.mapped.insert(name.clone(), styles.bindings.len());
                styles.bindings.push(Binding {
                    span: index,
                    assigned: None,
                    derived: name.strip_prefix("LitchiMap").is_some_and(|n| {
                        n.split('_')
                            .next()
                            .is_some_and(|s| s.parse::<usize>().is_ok())
                    }),
                    maps: maps.clone(),
                    plain: base.is_empty(),
                    rebuild: false,
                    touched: false,
                    used: false,
                });
            }
            if let Some(alias) = attribute(xml, s, b"style:display-name")?
                && lookup(&styles.bases, &alias).is_none()
            {
                styles.positions.insert(alias.clone(), index);
                styles.bases.insert(alias, base.clone());
            }
            styles.positions.insert(name.clone(), index);
            styles.bases.insert(name.clone(), base.clone());
            base.push_str(&maps);
            if !maps.is_empty() {
                style_key(&mut base, source_name(&name));
            }
            styles.names.insert(base, name);
        }
        for (alias, name) in names {
            if lookup(&styles.bases, alias).is_none() {
                styles.bases.insert(alias.clone(), plain(name));
            }
            styles.names.insert(plain(name), name.clone());
        }
        Ok(styles)
    }

    // Grid assignments are tracked by the run walk. Other references
    // (e.g. a parent style or an applied style in a separate part)
    // also reserve the name before numbering private replacements.
    pub(super) fn reserve_users(&mut self, package: &super::Archive) -> Result<()> {
        if self.mapped.is_empty() {
            return Ok(());
        }
        let content = package.content_xml();
        for (xml, grid) in [(content, true), (package.styles_xml().unwrap_or(""), false)] {
            super::references(xml, &mut |_, tag, key, value| {
                let assignment = match tag {
                    b"table:table-cell" | b"table:covered-table-cell" => key == "table:style-name",
                    b"table:table-row" | b"table:table-column" => {
                        key == "table:default-cell-style-name"
                    },
                    _ => false,
                };
                if !(tag == b"style:style" && key == "style:name" || grid && assignment)
                    && let Some(&i) = lookup(&self.mapped, value)
                {
                    self.bindings[i].used = true;
                }
            })?;
        }
        Ok(())
    }

    // A flat workbook exposes the same automatic styles in both parts.
    // Removing a sheet cannot remove just one view of a shared style.
    pub(super) fn retain_shared(
        &mut self,
        xml: &str,
        spans: &[Span],
        names: &BTreeMap<String, String>,
    ) -> Result<()> {
        if self.mapped.is_empty() {
            return Ok(());
        }
        for (i, s) in spans.iter().enumerate() {
            if s.parent
                .is_some_and(|p| is_element(&spans[p], OFFICE, "automatic-styles"))
                && let Some(name) = super::cell_style(xml, spans, i)?
                && let Some(&slot) = lookup(&self.mapped, &name)
            {
                let (base, maps) = meaning(xml, spans, i, names)?;
                let binding = &mut self.bindings[slot];
                binding.used |= binding.maps == maps && lookup(&self.bases, &name) == Some(&base);
            }
        }
        Ok(())
    }

    // In a generated tail an inherited style came from the row or column,
    // so its ordinary properties are not cell content. A recorded direct
    // assignment, even an empty style, must stay on the cell.
    pub(super) fn padding_map(&mut self, name: &str) -> bool {
        if let Some(&i) = lookup(&self.mapped, name)
            && source_name(name).map_or_else(|| self.bindings[i].plain, str::is_empty)
        {
            self.bindings[i].touched = true;
            return true;
        }
        false
    }

    pub(super) fn mapped(&self, name: &str) -> bool {
        lookup(&self.mapped, name).is_some()
    }

    // Compare the actual assignment, not the style chosen by interning.
    // Defaults participate only where the cell has no direct style.
    pub(super) fn check(&mut self, current: &str, default: &str, maps: &str) {
        self.inconsistent |= self.actual(current, default) != maps;
    }

    pub(super) fn actual(&self, current: &str, default: &str) -> &str {
        let name = if current.is_empty() { default } else { current };
        lookup(&self.mapped, name).map_or("", |&i| self.bindings[i].maps.as_str())
    }

    #[cold]
    pub(super) fn select(&mut self, current: &str, default: &str, maps: &str) -> Result<String> {
        if maps.is_empty() && !self.mapped(current) {
            return Ok(current.to_owned());
        }
        let source = if let Some(&i) = lookup(&self.mapped, current) {
            self.bindings[i].touched = true;
            // An unshared producer style keeps its definition and name.
            // Other combinations on the same base need their own copies.
            let binding = &mut self.bindings[i];
            if binding.rebuild && !binding.derived {
                if binding.assigned.is_none() {
                    binding.assigned = Some(maps.to_owned());
                    binding.used = binding.maps == maps;
                    if !binding.used && !maps.is_empty() {
                        self.added.push((current.to_owned(), None, maps.to_owned()));
                    }
                }
                if binding.assigned.as_deref() == Some(maps) {
                    return Ok(current.to_owned());
                }
            }
            source_name(current).filter(|&original| {
                let base = if original.is_empty() {
                    default
                } else {
                    original
                };
                !self.mapped(base)
                    && lookup(&self.bases, base)
                        .zip(lookup(&self.bases, current))
                        .is_some_and(|(a, b)| a == b)
            })
        } else if !current.is_empty() || !default.is_empty() && !self.mapped(default) {
            Some(current)
        } else {
            None
        };
        if maps.is_empty() {
            if let Some(original) = source {
                return Ok(original.to_owned());
            }
            if default.is_empty()
                && lookup(&self.mapped, current).is_some_and(|&i| self.bindings[i].plain)
            {
                return Ok(String::new());
            }
        }
        let name = if current.is_empty() { default } else { current };
        let mut base = match lookup(&self.bases, name) {
            Some(b) => b.clone(),
            None => plain(name),
        };
        let parent = name;
        base.push_str(maps);
        style_key(&mut base, source);
        let selected = if let Some(name) = lookup(&self.names, &base) {
            name.clone()
        } else {
            let name = loop {
                self.next += 1;
                let mut name = format!("LitchiMap{}", self.next);
                if let Some(original) = source {
                    name.push('_');
                    name.push_str(original);
                }
                if lookup(&self.bases, &name).is_none()
                    || lookup(&self.mapped, &name).is_some_and(|&i| self.bindings[i].rebuild)
                {
                    break name;
                }
            };
            self.added
                .push((parent.to_owned(), Some(name.clone()), maps.to_owned()));
            self.names.insert(base, name.clone());
            name
        };
        if let Some(&i) = lookup(&self.mapped, &selected)
            && !self.bindings[i].rebuild
        {
            self.bindings[i].used = true;
        }
        Ok(selected)
    }

    // Number the final combinations in grid order. Temporary styles from
    // earlier rule additions must not affect the numbering or XML order.
    // Reserve producer styles and every name still used on another sheet.
    #[cold]
    pub(super) fn prepare_sheet(
        &mut self,
        xml: &str,
        spans: &[Span],
        tables: &[usize],
        sheet: &str,
        common: &BTreeMap<String, String>,
    ) -> Result<()> {
        if self.mapped.is_empty() {
            return Ok(());
        }
        for &i in tables {
            let other = attribute(xml, &spans[i], b"table:name")?.as_deref() != Some(sheet);
            self.sheet_references(xml, spans, i, other)?;
        }
        for (name, &i) in &self.mapped {
            let binding = &mut self.bindings[i];
            binding.rebuild = binding.touched && !binding.used && !common.contains_key(name);
        }
        self.names.retain(|_, name| {
            !lookup(&self.mapped, name).is_some_and(|&i| self.bindings[i].rebuild)
        });
        Ok(())
    }

    // The first physical occurrence is enough for repeated rows and cells.
    // Read defaults as well as direct assignments, including single quotes
    // and escaped names. A surviving sheet can share the source style.
    pub(super) fn sheet_references(
        &mut self,
        xml: &str,
        spans: &[Span],
        table: usize,
        surviving: bool,
    ) -> Result<()> {
        let children = &spans[table + 1..];
        let end = children.partition_point(|s| s.start < spans[table].end);
        self.references(xml, &children[..end], surviving)
    }

    #[cold]
    fn references(&mut self, xml: &str, spans: &[Span], surviving: bool) -> Result<()> {
        if self.mapped.is_empty() {
            return Ok(());
        }
        for s in spans {
            let key: &[u8] = match s.local.as_str() {
                "table-cell" | "covered-table-cell" => b"table:style-name",
                "table-row" | "table-column" => b"table:default-cell-style-name",
                _ => continue,
            };
            if let Some(name) = attribute(xml, s, key)?
                && let Some(&i) = lookup(&self.mapped, &name)
            {
                if surviving {
                    self.bindings[i].used = true;
                } else {
                    self.bindings[i].touched = true;
                }
            }
        }
        Ok(())
    }

    #[cold]
    pub(super) fn finish(
        mut self,
        package: &super::Archive,
        old: &str,
        spans: &[Span],
        edits: &mut Plan,
    ) -> Result<()> {
        let xml = package.content_xml();
        if self.bindings.iter().any(|b| !b.used && !b.touched) && old != xml {
            self.references(old, &super::scan(old)?, false)?;
        }
        let remove_maps = |index, changes: &mut Vec<super::Change>| -> Result<()> {
            for i in drawing::direct(spans, index, STYLE, "map") {
                if rule(xml, &spans[i])?.is_some() {
                    changes.push((spans[i].start..spans[i].end, Fragment::deletion()));
                }
            }
            Ok(())
        };
        for binding in self.bindings {
            if binding.used || !binding.touched {
                continue;
            }
            let s = &spans[binding.span];
            if binding.derived {
                edits.edits.push((s.start..s.end, Fragment::deletion()));
            } else {
                remove_maps(binding.span, &mut edits.edits)?;
            }
        }
        if self.added.is_empty() {
            return Ok(());
        }
        let copies = super::predicates::copies(xml, spans)?;
        let mut added = Fragment::empty();
        for (parent, name, keys) in self.added {
            let origin = lookup(&self.positions, &parent).copied();
            let bind = self.bind_formula
                && !origin.is_some_and(|i| {
                    root_namespace_declared(&xml[spans[i].start..spans[i].tag_end], "of")
                });
            let maps = super::write_maps(&keys, bind, &copies);
            if let Some(i) = origin {
                let s = &spans[i];
                let Some(name) = name else {
                    edits.edits.push(splice::children(
                        xml,
                        s,
                        Fragment::markup(maps)?,
                        "</style:style>",
                    )?);
                    continue;
                };
                let mut changes = vec![splice::assignment(xml, s, "style:name", true, &name)?];
                remove_maps(i, &mut changes)?;
                if !maps.is_empty() {
                    changes.push(splice::children(
                        xml,
                        s,
                        Fragment::markup(maps)?,
                        "</style:style>",
                    )?);
                }
                added.append(edits.copy(package, s, &mut changes)?);
            } else {
                let name = name.ok_or_else(|| {
                    super::super::invalid_error(format!("ODS style {parent} lost its source"))
                })?;
                let mut text = String::new();
                write_style_open(
                    &mut text,
                    &name,
                    "table-cell",
                    (!parent.is_empty()).then_some(parent.as_str()),
                    None,
                )?;
                text.push_str(&maps);
                text.push_str("</style:style>");
                added.append(Fragment::markup(text)?);
            }
        }
        if added.bytes().is_empty() {
            return Ok(());
        }
        if let Some(owner) = spans
            .iter()
            .find(|s| is_element(s, OFFICE, "automatic-styles") && s.parent == Some(0))
        {
            edits.edits.push(splice::children(
                xml,
                owner,
                added,
                "</office:automatic-styles>",
            )?);
        } else {
            let at = spans
                .iter()
                .find(|s| is_element(s, OFFICE, "body"))
                .ok_or_else(|| super::super::invalid_error("missing ODS body"))?
                .start;
            let mut wrapper = Fragment::start_tag("<office:automatic-styles>")?;
            wrapper.append(added);
            wrapper.append(Fragment::end_tag("</office:automatic-styles>")?);
            edits.edits.push((at..at, wrapper));
        }
        Ok(())
    }
}
