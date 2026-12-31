//! Publish the content, common styles and Calc view changes together.

use super::{Change, Grid, Result, Splice, database, put, put_lines, sf};
use crate::advanced::{attribute_field, is_element, one, resolved_attribute};
use sf::{XmlSourcePart, XmlSplicePublication, escape_xml, invalid_error};

impl Grid<'_> {
    pub(in crate::advanced) fn publish(
        &self,
        source: &[u8],
        change: Change<'_>,
        edits: Vec<Splice>,
        max: usize,
    ) -> Result<Vec<u8>> {
        let package = self.package.package();
        let mut parts = Vec::new();
        if (matches!(change, Change::Rename(_)) || change.rows().is_some())
            && self.xml.contains("object")
        {
            self.update_charts(change, &mut parts)?;
        }
        if !matches!(change, Change::Copy(_) | Change::Reorder)
            && let Some(xml) = self.package.styles_xml()
            && xml.contains(":map")
        {
            let spans = sf::scan(xml)?;
            let mut styles = Vec::new();
            if matches!(change, Change::Drop) {
                self.allow(self.leftovers(xml, &spans, true, &mut styles)?)?;
            } else {
                self.tags(xml, &spans, change, None, &mut styles, &[])?;
            }
            if !styles.is_empty() {
                parts.push(sf::publication(
                    &XmlSourcePart::load(package, "styles.xml")?,
                    styles,
                )?);
            }
        }
        if change.rows().is_none()
            && package.has_file("settings.xml")?
            && let Some(view) = self.views(change)?
        {
            parts.push(view);
        }
        let bytes = self.splice(source, edits, parts, max)?;
        if matches!(
            change,
            Change::Drop
                | Change::Line {
                    action: super::Action::Remove(_),
                    ..
                }
        ) {
            let bytes = if let Change::Line {
                rows,
                action: super::Action::Remove(at),
            } = change
            {
                sf::drawing::anchor::reanchor(
                    (self.xml, self.spans, self.table),
                    self.sheet,
                    rows,
                    at,
                    bytes,
                    max,
                )?
            } else {
                bytes
            };
            self.release_images(bytes)
        } else {
            Ok(bytes)
        }
    }

    pub(super) fn splice(
        &self,
        source: &[u8],
        mut edits: Vec<Splice>,
        mut parts: Vec<XmlSplicePublication>,
        max: usize,
    ) -> Result<Vec<u8>> {
        let package = self.package.package();
        if parts.is_empty() {
            sf::splice_sheet(source, edits, max)
        } else {
            sf::sort_edits(&mut edits);
            parts.push(sf::publication(
                &XmlSourcePart::load(package, "content.xml")?,
                edits,
            )?);
            sf::rebuild_package_with_xml_splices(package, parts, max)
        }
    }

    // Every Calc view has its own Tables map and active tab. ScriptConfiguration
    // uses the same keys, but CodeName is an independent macro identifier.
    pub(in crate::advanced) fn views(
        &self,
        change: Change<'_>,
    ) -> Result<Option<XmlSplicePublication>> {
        use sf::view::CONFIG;
        let part = XmlSourcePart::load(self.package.package(), "settings.xml")?;
        let xml = std::str::from_utf8(part.bytes())
            .map_err(|_| invalid_error("invalid ODS settings.xml encoding"))?;
        let spans = sf::scan(xml)?;
        let settings = one(&spans, sf::OFFICE, "settings")
            .map_err(|_| invalid_error("unsupported ODS settings.xml"))?;
        let name = |i| resolved_attribute(xml, &spans, i, CONFIG, "name");
        let in_set = |i: usize, key| -> Result<bool> {
            Ok(spans[i].parent == Some(settings)
                && is_element(&spans[i], CONFIG, "config-item-set")
                && name(i)?.as_deref() == Some(key))
        };
        let in_view = |i: usize| -> Result<bool> {
            let Some(views) = spans[i].parent else {
                return Ok(false);
            };
            let Some(set) = spans[views].parent else {
                return Ok(false);
            };
            Ok(is_element(&spans[i], CONFIG, "config-item-map-entry")
                && is_element(&spans[views], CONFIG, "config-item-map-indexed")
                && name(views)?.as_deref() == Some("Views")
                && in_set(set, "ooo:view-settings")?)
        };
        let new = match change {
            Change::Rename(to) | Change::Copy(to) => Some(to),
            Change::Drop => None,
            _ => return Ok(None),
        };
        let mut edits = Vec::new();
        for (i, s) in spans.iter().enumerate() {
            let Some(parent) = s.parent else {
                continue;
            };
            if is_element(s, CONFIG, "config-item-map-entry")
                && is_element(&spans[parent], CONFIG, "config-item-map-named")
            {
                let Some(key) = name(i)? else {
                    continue;
                };
                if key != self.sheet && Some(key.as_str()) != new {
                    continue;
                }
                let Some(owner) = spans[parent].parent else {
                    continue;
                };
                match name(parent)?.as_deref() {
                    Some("Tables") if in_view(owner)? => {},
                    Some("ScriptConfiguration")
                        if !matches!(change, Change::Copy(_))
                            && in_set(owner, "ooo:configuration-settings")? => {},
                    _ => continue,
                }
                if key != self.sheet {
                    // No sheet has the new name, so a removed one left this.
                    put(&mut edits, s.start..s.end, String::new());
                    continue;
                }
                if let Some(to) = new {
                    let qname = attribute_field(xml, &spans, i, CONFIG, "name", true)?
                        .ok_or_else(|| invalid_error("missing Calc view name"))?;
                    let mut tag = database::replace(&xml[s.start..s.tag_end], &qname, to)?;
                    if matches!(change, Change::Copy(_)) {
                        tag.push_str(&xml[s.tag_end..s.end]);
                        put_lines(&mut edits, s.end..s.end, tag)?;
                    } else {
                        put(&mut edits, s.start..s.tag_end, tag);
                    }
                } else {
                    put(&mut edits, s.start..s.end, String::new());
                }
            } else if !matches!(change, Change::Copy(_))
                && is_element(s, CONFIG, "config-item")
                && s.tag_end < s.end
                && quick_xml::escape::unescape(&xml[s.tag_end..s.close_start])
                    .is_ok_and(|v| v == self.sheet)
                && name(i)?.as_deref() == Some("ActiveTable")
                && in_view(parent)?
            {
                let fallback;
                let to = if let Some(to) = new {
                    to
                } else {
                    fallback = self.neighbour()?;
                    &fallback
                };
                let value = format!(
                    "{}{}{}",
                    &xml[s.start..s.tag_end],
                    escape_xml(to),
                    &xml[s.close_start..s.end]
                );
                put(&mut edits, s.start..s.end, value);
            }
        }
        if edits.is_empty() {
            return Ok(None);
        }
        Ok(Some(sf::publication(&part, edits)?))
    }
}
