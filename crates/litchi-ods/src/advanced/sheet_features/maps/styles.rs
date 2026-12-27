//! Intern each combination of an ordinary cell style and ordered rules.
//! Copy the source style's properties, including attributes we don't model.

use super::super::{append_automatic_styles, drawing, root_namespace_declared, set_attr};
use super::{
    BTreeMap, Fragment, OFFICE, Plan, Result, STYLE, Span, attribute, is_element, lookup, rule,
};
use crate::advanced::{replace_attribute_value, write_style_open};

struct Binding {
    span: usize,
    maps: String,
    plain_parent: Option<String>,
    rebuild: bool,
    touched: bool,
    used: bool,
}

#[derive(Default)]
pub(super) struct Styles {
    // The open tag with an empty name, followed by all ordinary children.
    bases: BTreeMap<String, String>,
    names: BTreeMap<String, String>,
    mapped: BTreeMap<String, usize>,
    bindings: Vec<Binding>,
    pub(super) inconsistent: bool,
    added: String,
    bind_formula: bool,
    next: usize,
}

#[inline(never)]
fn plain(parent: &str) -> Result<String> {
    let mut tag = String::new();
    write_style_open(
        &mut tag,
        "",
        "table-cell",
        (!parent.is_empty()).then_some(parent),
        None,
    )?;
    Ok(tag)
}

fn append_gap(base: &mut String, gap: &str) {
    // Only indentation directly inside style:style is insignificant.
    if !gap.as_bytes().iter().all(u8::is_ascii_whitespace) {
        base.push_str(gap);
    }
}

// Declarations only give the attributes and map expressions their namespace.
// Any other property, child, or unknown content keeps the style material.
fn plain_parent(base: &str) -> Result<Option<String>> {
    let base = base.trim_end();
    let (_, attributes, _) = super::super::tag_parts(base)?;
    let mut parent = String::new();
    for (name, value) in attributes {
        match name.as_str() {
            "style:name" | "style:family" | "xmlns" => {},
            "style:parent-style-name" => parent = value,
            key if key.starts_with("xmlns:") => {},
            _ => return Ok(None),
        }
    }
    Ok(Some(parent))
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
            // A derived opening tag must satisfy the compact writer even
            // when its source uses single quotes or spaces around '='.
            let mut base = set_attr(&xml[s.start..s.tag_end], "style:name", Some(""))?;
            if base.ends_with("/>") {
                base.truncate(base.len() - 2);
                base.push('>');
            }
            let opening = base.len();
            let mut end = s.tag_end;
            let mut maps = String::new();
            for (_, child) in drawing::descendants(spans, index) {
                if child.parent != Some(index) {
                    continue;
                }
                append_gap(&mut base, &xml[end..child.start]);
                end = child.end;
                if is_element(child, STYLE, "map")
                    && let Some(test) = rule(xml, child)?.and_then(|r| super::render(&r, names))
                {
                    maps.push_str(&test);
                } else if child.namespace.as_deref() == Some(STYLE)
                    && child.local.ends_with("-properties")
                {
                    let (tag, attrs, empty) =
                        super::super::tag_parts(&xml[child.start..child.tag_end])?;
                    base.push_str(&super::super::render_tag(&tag, &attrs, empty));
                    base.push_str(&xml[child.tag_end..end]);
                } else {
                    base.push_str(&xml[child.start..end]);
                }
            }
            if end < s.close_start {
                append_gap(&mut base, &xml[end..s.close_start]);
            }
            if !maps.is_empty() {
                styles.mapped.insert(name.clone(), styles.bindings.len());
                styles.bindings.push(Binding {
                    span: index,
                    maps: maps.clone(),
                    plain_parent: if base[opening..].trim().is_empty() {
                        plain_parent(&base[..opening])?
                    } else {
                        None
                    },
                    rebuild: false,
                    touched: false,
                    used: false,
                });
            }
            if let Some(alias) = attribute(xml, s, b"style:display-name")?
                && lookup(&styles.bases, &alias).is_none()
            {
                styles.bases.insert(alias, base.clone());
            }
            styles.bases.insert(name.clone(), base.clone());
            base.push_str(&maps);
            if !maps.is_empty() {
                style_key(&mut base, source_name(&name));
            }
            styles.names.insert(base, name);
        }
        for (alias, name) in names {
            if lookup(&styles.bases, alias).is_none() {
                styles.bases.insert(alias.clone(), plain(name)?);
            }
            styles.names.insert(plain(name)?, name.clone());
        }
        Ok(styles)
    }

    // In a generated tail an inherited style came from the row or column,
    // so its ordinary properties are not cell content. A recorded direct
    // assignment, even an empty style, must stay on the cell.
    pub(super) fn padding_map(&mut self, name: &str) -> bool {
        if let Some(&i) = lookup(&self.mapped, name)
            && source_name(name).map_or_else(
                || self.bindings[i].plain_parent.as_deref() == Some(""),
                str::is_empty,
            )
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
            source_name(current).filter(|&original| {
                let base = if original.is_empty() {
                    default
                } else {
                    original
                };
                !self.mapped(base)
                    && lookup(&self.bases, base)
                        .zip(lookup(&self.bases, current))
                        .is_some_and(|(a, b)| {
                            a == b
                                || normalized(a)
                                    .is_some_and(|left| normalized(b).as_ref() == Some(&left))
                        })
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
                && lookup(&self.mapped, current)
                    .is_some_and(|&i| self.bindings[i].plain_parent.as_deref() == Some(""))
            {
                return Ok(String::new());
            }
        }
        let name = if current.is_empty() { default } else { current };
        let mut base = match lookup(&self.bases, name) {
            Some(b) => b.clone(),
            None => plain(name)?,
        };
        let opening_len = base.len();
        base.push_str(maps);
        let xml_end = base.len();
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
            let markup = replace_attribute_value(
                &base[..xml_end],
                "style:name",
                &super::super::escape_xml(&name),
            )?;
            if self.bind_formula && !maps.is_empty() && !root_namespace_declared(&markup, "of") {
                // Scope the added binding to the new maps, so removing
                // them recovers the exact ordinary style declaration.
                let at = markup.len() - (xml_end - opening_len);
                self.added.push_str(&markup[..at]);
                for map in maps.split_inclusive("/>") {
                    self.added.push_str(&super::super::bind_local(
                        map.to_owned(),
                        "of",
                        litchi_odf_common::namespace::OFNS,
                    ));
                }
            } else {
                self.added.push_str(&markup);
            }
            self.added.push_str("</style:style>");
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
            binding.rebuild = binding.touched
                && !binding.used
                && !common.contains_key(name)
                && name.strip_prefix("LitchiMap").is_some_and(|suffix| {
                    suffix
                        .split('_')
                        .next()
                        .is_some_and(|n| n.parse::<usize>().is_ok())
                });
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
        xml: &str,
        old: &str,
        shared: Option<&str>,
        spans: &[Span],
        edits: &mut Plan,
    ) -> Result<()> {
        if self.bindings.iter().any(|b| !b.used && !b.touched) && old != xml {
            self.references(old, &super::scan(old)?, false)?;
        }
        for binding in self.bindings {
            let s = &spans[binding.span];
            if !binding.used
                && binding.touched
                && !shared.is_some_and(|part| part.contains(&xml[s.start..s.end]))
            {
                edits.edits.push((s.start..s.end, Fragment::deletion()));
            }
        }
        if !self.added.is_empty() {
            let (range, style) = append_automatic_styles(xml, spans, self.added)?;
            let style = String::from_utf8(style)
                .map_err(|_| super::super::invalid_error("invalid automatic style"))?;
            let Ok(markup) = Fragment::markup(super::super::layout::compact(style)?) else {
                edits.edits.clear();
                return Ok(());
            };
            edits.edits.push((range, markup));
        }
        Ok(())
    }
}

fn normalized(base: &str) -> Option<String> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(base);
    let mut out = String::new();
    loop {
        let start = usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let text = &base[start..usize::try_from(reader.buffer_position()).ok()?];
        match event {
            Event::Start(_) | Event::Empty(_) => {
                let (tag, mut attrs, empty) = super::super::tag_parts(text).ok()?;
                {
                    let mut ordered = BTreeMap::new();
                    for (name, value) in attrs.drain(..) {
                        ordered.insert(name, value);
                    }
                    attrs.extend(ordered);
                }
                out.push_str(&super::super::render_tag(&tag, &attrs, empty));
            },
            Event::Eof => return Some(out),
            _ => out.push_str(text),
        }
    }
}
