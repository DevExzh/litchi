//! List styles, numbering instances and nested list items.

use super::*;
use crate::shared::odf::units::twips_to_pt;

pub(super) fn number_format(n: NumberFormat) -> Option<&'static str> {
    match n.0 {
        0 => Some("1"),
        1 => Some("I"),
        2 => Some("i"),
        3 => Some("A"),
        4 => Some("a"),
        22 => Some("01"),
        255 => Some(""),
        _ => None,
    }
}

impl Writer<'_, '_, '_> {
    pub(super) fn list_styles(&mut self, out: &mut String) -> Result<()> {
        // Heading level and list membership are independent in Word. Prevent
        // consumers from synthesizing chapter numbers on unnumbered headings.
        let outline = self.names.automatic("Outline");
        let _ = write!(out, "<text:outline-style style:name=\"{outline}\">");
        for level in 1..=10 {
            let _ = write!(
                out,
                "<text:outline-level-style text:level=\"{level}\" style:num-format=\"\"/>"
            );
        }
        out.push_str("</text:outline-style>");
        let mut used = HashSet::new();
        for (i, instance) in self.doc.numbering.instances.iter().enumerate() {
            if let Some(def) = self.doc.numbering.definitions.get(instance.definition) {
                let name = self.list_names[i].clone();
                self.list_style(out, &name, def, &instance.start_overrides)?;
                used.insert(instance.definition);
            } else {
                self.rec.dropped(
                    Category::Numbering,
                    Location::Document,
                    Reason::UnreadableSource,
                )?;
            }
        }
        for (i, def) in self.doc.numbering.definitions.iter().enumerate() {
            if !used.contains(&i) {
                let name = self.names.automatic("List");
                self.list_style(out, &name, def, &[])?;
            }
        }
        Ok(())
    }

    fn list_style(
        &mut self,
        out: &mut String,
        name: &str,
        def: &ListDefinition,
        overrides: &[(u8, u32)],
    ) -> Result<()> {
        let loc = Location::Document;
        styled(out, "text:list-style", "style:name", name);
        if let Some(name) = &def.name {
            attr(out, "style:display-name", name);
        }
        out.push('>');
        for (i, level) in def.levels.iter().enumerate() {
            let mut a = String::new();
            attr(&mut a, "text:level", &(i + 1).to_string());
            let label = level
                .text
                .iter()
                .filter_map(|v| match v {
                    LevelText::Literal(t) => Some(t.as_str()),
                    _ => None,
                })
                .collect::<String>();
            let tag = if level.format.0 == 23 {
                let mut chars = label.chars();
                let bullet = chars.next().unwrap_or('•');
                if chars.next().is_some() || label.is_empty() {
                    self.loss(Category::Numbering, loc)?;
                }
                attr(&mut a, "text:bullet-char", &bullet.to_string());
                "text:list-level-style-bullet"
            } else {
                let format = match number_format(level.format) {
                    Some(f) => f,
                    None => {
                        self.loss(Category::Numbering, loc)?;
                        "1"
                    },
                };
                attr(&mut a, "style:num-format", format);
                let start = overrides
                    .iter()
                    .find(|(n, _)| usize::from(*n) == i)
                    .map_or(level.start, |(_, v)| *v);
                attr(&mut a, "text:start-value", &start.to_string());
                let levels: Vec<_> = level
                    .text
                    .iter()
                    .filter_map(|v| match v {
                        LevelText::Level(n) => Some(usize::from(*n)),
                        _ => None,
                    })
                    .collect();
                let prefix = level
                    .text
                    .iter()
                    .take_while(|v| matches!(v, LevelText::Literal(_)))
                    .filter_map(|v| {
                        if let LevelText::Literal(s) = v {
                            Some(s.as_str())
                        } else {
                            None
                        }
                    })
                    .collect::<String>();
                attr(&mut a, "style:num-prefix", &prefix);
                if !levels.is_empty() {
                    let suffix = level
                        .text
                        .iter()
                        .rev()
                        .take_while(|v| matches!(v, LevelText::Literal(_)))
                        .collect::<Vec<_>>();
                    let suffix = suffix
                        .into_iter()
                        .rev()
                        .filter_map(|v| {
                            if let LevelText::Literal(s) = v {
                                Some(s.as_str())
                            } else {
                                None
                            }
                        })
                        .collect::<String>();
                    attr(&mut a, "style:num-suffix", &suffix);
                    attr(&mut a, "text:display-levels", &levels.len().to_string());
                    let chain = levels
                        .iter()
                        .copied()
                        .eq((i + 1).saturating_sub(levels.len())..=i);
                    if !chain || level.text.windows(3).any(|w|matches!(w,[LevelText::Level(_),LevelText::Literal(s),LevelText::Level(_)] if s!=".")) {self.loss(Category::Numbering,loc)?;}
                } else if !format.is_empty() {
                    self.loss(Category::Numbering, loc)?;
                }
                "text:list-level-style-number"
            };
            let p = &level.paragraph;
            let mut align = String::new();
            let left = twips_to_pt(p.indent_left.unwrap_or_default().into());
            attr(&mut align, "fo:margin-left", &left);
            attr(
                &mut align,
                "fo:text-indent",
                &twips_to_pt(p.indent_first_line.unwrap_or_default().into()),
            );
            attr(
                &mut align,
                "text:label-followed-by",
                match level.suffix {
                    LevelSuffix::Tab => "listtab",
                    LevelSuffix::Space => "space",
                    LevelSuffix::Nothing => "nothing",
                },
            );
            if level.suffix == LevelSuffix::Tab {
                attr(
                    &mut align,
                    "text:list-tab-stop-position",
                    &twips_to_pt(
                        p.tabs
                            .first()
                            .map_or(p.indent_left.unwrap_or_default(), |t| t.position)
                            .into(),
                    ),
                );
            }
            let mut props =
                String::from(" text:list-level-position-and-space-mode=\"label-alignment\"");
            attr(
                &mut props,
                "fo:text-align",
                match level.alignment {
                    LevelAlignment::Left => "start",
                    LevelAlignment::Right => "end",
                    LevelAlignment::Center => "center",
                },
            );
            let mut children = element(
                "style:list-level-properties",
                &props,
                &element("style:list-level-label-alignment", &align, ""),
            );
            children.push_str(&self.run_properties(&level.run, loc)?);
            out.push_str(&element(tag, &a, &children));
            let rest = ParaProps {
                indent_left: p.indent_left,
                indent_first_line: p.indent_first_line,
                tabs: p.tabs.clone(),
                ..ParaProps::default()
            };
            if level.legal
                || level.restart_after.is_some()
                || level.style.is_some()
                || *p != rest
                || level.run.style.is_some()
            {
                self.loss(Category::Numbering, loc)?;
            }
        }
        out.push_str("</text:list-style>");
        Ok(())
    }
}

/// Each open list has an open item. Skipped levels use an unnumbered list
/// header so that starting at a nested level does not invent numbered items.
#[derive(Default)]
pub(super) struct Lists {
    instance: Option<usize>,
    items: Vec<&'static str>,
    previous: HashMap<usize, usize>,
}

impl Lists {
    fn close_level(&mut self, out: &mut String) {
        if let Some(item) = self.items.pop() {
            let _ = write!(out, "</{item}></text:list>");
        }
    }

    pub(super) fn close(&mut self, out: &mut String) {
        while !self.items.is_empty() {
            self.close_level(out);
        }
        self.instance = None;
    }

    pub(super) fn paragraph(
        &mut self,
        w: &mut Writer<'_, '_, '_>,
        out: &mut String,
        reference: Option<NumberingRef>,
        loc: Location,
    ) -> Result<()> {
        let Some((i, level)) =
            reference.and_then(|v| v.instance.map(|i| (i, usize::from(v.level))))
        else {
            self.close(out);
            return Ok(());
        };
        let Some(name) = w.list_names.get(i) else {
            self.close(out);
            return w.loss(Category::Numbering, loc);
        };
        if self.instance != Some(i) {
            self.close(out);
        }
        // Word defines nine list levels. Invalid input must not deepen the XML tree.
        if level > 8 {
            w.rec
                .degraded(Category::Numbering, loc, Reason::Approximated)?;
        }
        let depth = level.min(8) + 1;
        while self.items.len() > depth {
            self.close_level(out);
        }
        if self.items.len() == depth {
            if let Some(item) = self.items.last_mut() {
                let _ = write!(out, "</{item}><text:list-item>");
                *item = "text:list-item";
            }
        } else {
            while self.items.len() < depth {
                out.push_str("<text:list");
                if self.items.is_empty() {
                    w.list_id += 1;
                    attr(out, "text:style-name", name);
                    attr(out, "xml:id", &format!("list{}", w.list_id));
                    if let Some(id) = self.previous.insert(i, w.list_id) {
                        attr(out, "text:continue-list", &format!("list{id}"));
                    }
                }
                let item = if self.items.len() + 1 == depth {
                    "text:list-item"
                } else {
                    "text:list-header"
                };
                let _ = write!(out, "><{item}>");
                self.items.push(item);
            }
        }
        self.instance = Some(i);
        Ok(())
    }
}
