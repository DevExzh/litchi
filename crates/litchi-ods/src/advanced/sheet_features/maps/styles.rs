//! Intern each combination of an ordinary cell style and ordered rules.
//! Copy the source style's properties, including attributes we don't model.

use super::super::{append_automatic_styles, drawing};
use super::{BTreeMap, OFFICE, Result, STYLE, Span, Splice, attribute, is_element, rule};
use crate::advanced::{replace_attribute_value, write_style_open};

struct Binding {
    span: usize,
    maps: String,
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

impl Styles {
    #[cold]
    pub(super) fn read(
        xml: &str,
        spans: &[Span],
        names: &BTreeMap<String, String>,
    ) -> Result<Self> {
        let mut styles = Self {
            bind_formula: !super::super::root_namespace_declared(xml, "of"),
            ..Self::default()
        };
        for (index, s) in spans.iter().enumerate() {
            if !is_element(s, STYLE, "style")
                || !s
                    .parent
                    .is_some_and(|p| is_element(&spans[p], OFFICE, "automatic-styles"))
            {
                continue;
            }
            let Some(name) = super::style_attr(xml, spans, index, "name")? else {
                continue;
            };
            if super::style_attr(xml, spans, index, "family")?.as_deref() != Some("table-cell") {
                continue;
            }
            let mut base = xml[s.start..s.tag_end].to_owned();
            if !base.starts_with("<style:style ") || !base.contains(" style:name=") {
                let (_, mut attrs, empty) = super::super::tag_parts(&base)?;
                let key = crate::advanced::attribute_field(xml, spans, index, STYLE, "name", true)?;
                for (name, _) in &mut attrs {
                    if Some(&*name) == key.as_ref() {
                        *name = "style:name".into();
                    }
                }
                base = super::super::bind(
                    super::super::render_tag("style:style", &attrs, empty),
                    xml,
                    "style",
                    STYLE,
                );
            }
            let mut base = replace_attribute_value(&base, "style:name", "")?;
            if base.ends_with("/>") {
                base.truncate(base.len() - 2);
                base.push('>');
            }
            let mut end = s.tag_end;
            let mut maps = String::new();
            for i in drawing::direct(spans, index, STYLE, "map") {
                let map = &spans[i];
                let Some(test) = rule(xml, spans, i)?.and_then(|r| super::render(&r, names)) else {
                    continue;
                };
                maps.push_str(&test);
                base.push_str(&xml[end..map.start]);
                end = map.end;
            }
            if end < s.close_start {
                base.push_str(&xml[end..s.close_start]);
            }
            if !maps.is_empty() {
                styles.mapped.insert(name.clone(), styles.bindings.len());
                styles.bindings.push(Binding {
                    span: index,
                    maps: maps.clone(),
                    touched: false,
                    used: false,
                });
            }
            if let Some(alias) = super::style_attr(xml, spans, index, "display-name")? {
                styles.bases.entry(alias).or_insert_with(|| base.clone());
            }
            styles.bases.insert(name.clone(), base.clone());
            base.push_str(&maps);
            styles.names.insert(base, name);
        }
        for (alias, name) in names {
            if !styles.bases.contains_key(alias) {
                styles.bases.insert(alias.clone(), plain(name)?);
            }
            styles.names.insert(plain(name)?, name.clone());
        }
        Ok(styles)
    }

    pub(super) fn plain_map(&mut self, name: &str) -> Result<bool> {
        if let Some(&i) = self.mapped.get(name)
            && self.bases.get(name) == Some(&plain("")?)
        {
            self.bindings[i].touched = true;
            return Ok(true);
        }
        Ok(false)
    }

    pub(super) fn mapped(&self, name: &str) -> bool {
        self.mapped.contains_key(name)
    }

    // Compare the actual assignment, not the style chosen by interning.
    // Defaults participate only where the cell has no direct style.
    pub(super) fn check(&mut self, current: &str, default: &str, maps: &str) {
        let name = if current.is_empty() { default } else { current };
        let actual = self
            .mapped
            .get(name)
            .map_or("", |&i| self.bindings[i].maps.as_str());
        self.inconsistent |= actual != maps;
    }

    // Calc can hoist a mapped cell style into the default of the entire
    // column. Restore the ordinary default when projecting direct maps.
    pub(super) fn default_tag(&mut self, tag: &str, name: &str) -> Result<String> {
        if !self.mapped(name) {
            return Ok(tag.to_owned());
        }
        let ordinary = self.select(name, "", "")?;
        super::super::set_attr(
            tag,
            "table:default-cell-style-name",
            (!ordinary.is_empty()).then_some(&ordinary),
        )
    }

    #[cold]
    pub(super) fn select(&mut self, current: &str, default: &str, maps: &str) -> Result<String> {
        if maps.is_empty() && !self.mapped(current) {
            return Ok(current.to_owned());
        }
        if let Some(&i) = self.mapped.get(current) {
            self.bindings[i].touched = true;
        }
        let name = if current.is_empty() { default } else { current };
        let mut base = match self.bases.get(name) {
            Some(b) => b.clone(),
            None => plain(name)?,
        };
        if maps.is_empty() && (base == plain("")? || base == plain(default)?) {
            return Ok(String::new());
        }
        base.push_str(maps);
        let selected = if let Some(name) = self.names.get(&base) {
            name.clone()
        } else {
            let name = loop {
                self.next += 1;
                let name = format!("LitchiMap{}", self.next);
                if !self.bases.contains_key(&name) {
                    break name;
                }
            };
            let markup = replace_attribute_value(&base, "style:name", &name)?;
            if self.bind_formula && !markup.contains("xmlns:of=") {
                self.added.push_str(&super::super::bind(
                    markup,
                    "",
                    "of",
                    litchi_odf_common::namespace::OFNS,
                ));
            } else {
                self.added.push_str(&markup);
            }
            self.added.push_str("</style:style>");
            self.names.insert(base, name.clone());
            name
        };
        if let Some(&i) = self.mapped.get(&selected) {
            self.bindings[i].used = true;
        }
        Ok(selected)
    }

    /// A shared automatic style may still be in use on an untouched sheet.
    #[cold]
    pub(super) fn retain(&mut self, xml: &str, spans: &[Span], table: usize) -> Result<()> {
        if self.mapped.is_empty() {
            return Ok(());
        }
        for s in &spans[table + 1..] {
            if s.start >= spans[table].end {
                break;
            }
            let key: &[u8] = match s.local.as_str() {
                "table-cell" | "covered-table-cell" => b"table:style-name",
                "table-row" | "table-column" => b"table:default-cell-style-name",
                _ => continue,
            };
            if let Some(name) = attribute(xml, s, key)?
                && let Some(&i) = self.mapped.get(&name)
            {
                self.bindings[i].used = true;
            }
        }
        Ok(())
    }

    #[cold]
    pub(super) fn finish(
        self,
        xml: &str,
        old: &str,
        shared: Option<&str>,
        spans: &[Span],
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        for (name, index) in self.mapped {
            let reference = format!(r#"table:style-name="{}""#, super::escape_xml(&name));
            let binding = &self.bindings[index];
            if !binding.used
                && (binding.touched
                    || old.contains(&reference)
                        && !xml.contains(&reference)
                        && !shared.is_some_and(|part| {
                            part.contains(&xml[spans[binding.span].start..spans[binding.span].end])
                        }))
            {
                let s = &spans[binding.span];
                edits.push((s.start..s.end, Vec::new()));
            }
        }
        if !self.added.is_empty() {
            let (range, style) = append_automatic_styles(xml, spans, self.added)?;
            let style = String::from_utf8(style)
                .map_err(|_| super::super::invalid_error("invalid automatic style"))?;
            edits.push((range, super::super::layout::compact(style)?));
        }
        Ok(())
    }
}
