//! Cached heading text and links. Pagination belongs to the layout engine.
use super::{
    Attribute, Body, BodyEdits, ContentsUpdate, Fragment, Kind, Ns, Result, children, replace,
    split, wrap, xml,
};
use crate::body::text::text_of;

pub(super) fn title(body: Body<'_>, name: &str, value: &str) -> String {
    if value.is_empty() {
        return String::new();
    }
    let p = body.prefixes();
    let t = p.prefix(Ns::Text);
    let mut out = format!("<{t}:index-title {t}:name=\"");
    xml::escape_into(&mut out, name);
    out.push_str(&format!(
        "_Head\"><{t}:p {t}:style-name=\"Contents_20_Heading\">"
    ));
    xml::encode_text(&mut out, p, value);
    out + &format!("</{t}:p></{t}:index-title>")
}

pub(super) fn unsupported() -> litchi_core::Error {
    litchi_core::Error::Unsupported("update this custom table of contents in LibreOffice".into())
}

fn set_title(body: Body<'_>, old: &str, value: &str) -> Result<String> {
    let (_, inner) = split(old);
    let mut nodes = children(body, inner)?;
    let Some(("p", para)) = nodes.next() else {
        return Err(unsupported());
    };
    let (open, content) = split(para);
    if text_of(body.prefixes(), Kind::Paragraph, content)? == value {
        return Ok(old.to_owned());
    }
    if nodes.next().is_some()
        || content.contains("<!")
        || content.contains("<?")
        || children(body, content)?.any(|(name, _)| !matches!(name, "s" | "tab" | "line-break"))
    {
        return Err(unsupported());
    }
    let mut encoded = String::new();
    xml::encode_text(&mut encoded, body.prefixes(), value);
    let mut out = old.to_owned();
    replace(&mut out, old, para, &wrap(open, &encoded));
    Ok(out)
}

impl BodyEdits {
    pub(super) fn entries(
        &mut self,
        body: Body<'_>,
        update: &ContentsUpdate,
        out: &mut String,
    ) -> Result<()> {
        let p = body.prefixes();
        let t = p.prefix(Ns::Text);
        let links = update.hyperlinks.unwrap_or(true);
        let mut names = std::collections::HashSet::new();
        if links {
            for node in body.nodes().filter(|n| n.kind() == Kind::Bookmark) {
                if let Some(name) = node.attribute(Attribute::Name) {
                    names.insert(name);
                }
            }
        }
        let mut indexes = body.tree().indexes.iter().peekable();
        for node in body.nodes().filter(|n| n.kind() == Kind::Heading) {
            while indexes
                .peek()
                .is_some_and(|r| r.end as usize <= node.range().start)
            {
                indexes.next();
            }
            if indexes
                .peek()
                .is_some_and(|r| r.contains(&(node.range().start as u32)))
            {
                continue;
            }
            let Some(level) = node
                .attribute(Attribute::OutlineLevel)
                .and_then(|s| s.parse::<u8>().ok())
                .filter(|n| (1..=update.levels.unwrap_or(3)).contains(n))
            else {
                continue;
            };
            if !std::iter::successors(node.parent(), |n| n.parent()).all(|n| {
                matches!(
                    n.kind(),
                    Kind::Body
                        | Kind::Section
                        | Kind::ListItem
                        | Kind::List
                        | Kind::Cell
                        | Kind::Row
                        | Kind::Table
                )
            }) {
                continue;
            }
            let text = node.text()?.replace(['\t', '\n'], " ");
            let text = text.trim();
            if text.is_empty() {
                continue;
            }
            out.push_str(&format!("<{t}:p {t}:style-name=\"Contents_20_{level}\">"));
            if links {
                let at = node.content_range().start;
                let old = node
                    .children()
                    .filter(|n| n.kind() == Kind::Bookmark)
                    .filter_map(|n| n.attribute(Attribute::Name))
                    .find(|s| s.starts_with("_Toc") || s.starts_with("__RefHeading__"));
                let anchor = if let Some(anchor) = old {
                    anchor.into_owned()
                } else {
                    // Multiple indexes can address this heading in one edit,
                    // each selecting a different subset of the outline.
                    let mut anchor = format!("_Toc{at}");
                    while names.contains(anchor.as_str()) {
                        anchor.push('_');
                    }
                    let marker = format!("<{t}:bookmark {t}:name=\"{anchor}\"/>");
                    self.inserts
                        .entry(at)
                        .or_insert_with(|| vec![Fragment::Markup(marker)]);
                    anchor
                };
                out.push_str(&format!(
                    "<{t}:a xmlns:xlink=\"{}\" xlink:type=\"simple\" xlink:href=\"#",
                    Ns::Xlink.uri()
                ));
                xml::escape_into(out, &anchor);
                out.push_str("\">");
            }
            xml::encode_text(out, p, text);
            if update.page_numbers.unwrap_or(true) {
                self.missing_index_pages += 1;
                out.push_str(&format!("<{t}:tab/>"));
            }
            if links {
                out.push_str(&format!("</{t}:a>"));
            }
            out.push_str(&format!("</{t}:p>"));
        }
        Ok(())
    }

    pub(super) fn cache(
        &mut self,
        body: Body<'_>,
        cache: &str,
        changed: Option<&str>,
        update: &ContentsUpdate,
        source: &str,
        rebuild: bool,
    ) -> Result<String> {
        let p = body.prefixes();
        let (open, inner) = split(cache);
        let mut title_node = None;
        let mut simple = !inner.contains("<!") && !inner.contains("<?");
        for (local, child) in children(body, inner)? {
            if local == "index-title" {
                simple &= title_node.replace(child).is_none();
            } else if rebuild {
                let (tag, content) = split(child);
                // Preserve customized entries and any pages a layout engine
                // has already supplied. A generated page tab is always last.
                let text = if let Some(("a", link)) = children(body, content)?.next() {
                    let (a, text) = split(link);
                    simple &= link == content
                        && xml::attributes(a)
                            .all(|(k, _)| matches!(k, "xmlns:xlink" | "xlink:type" | "xlink:href"));
                    text
                } else {
                    content
                };
                simple &= local == "p"
                    && xml::attributes(tag).count() == 1
                    && xml::attribute(tag, p, Ns::Text, "style-name").is_some_and(|name| {
                        name.strip_prefix("Contents_20_")
                            .and_then(|n| n.parse::<u8>().ok())
                            .is_some_and(|n| (1..=10).contains(&n))
                    })
                    && children(body, text)?.all(|(n, child)| match n {
                        "tab" => text.ends_with(child),
                        "s" => true,
                        _ => false,
                    });
            }
        }
        let mut heading = title_node.unwrap_or_default().to_owned();
        if let Some(value) = &update.title {
            heading = match title_node {
                Some(old) => set_title(body, old, value)?,
                None => changed.map_or_else(String::new, |name| title(body, name, value)),
            };
        }
        if rebuild {
            if simple && let Some(config) = super::templates::generated(body, source)? {
                self.entries(body, &config, &mut heading)?;
                return Ok(wrap(open, &heading));
            }
            if changed.is_none() {
                return Err(unsupported());
            }
            self.kept_index_entries = true;
        }
        if update.title.is_none() || heading == title_node.unwrap_or_default() {
            return Ok(cache.to_owned());
        }
        let mut out = inner.to_owned();
        if let Some(old) = title_node {
            replace(&mut out, inner, old, &heading);
        } else {
            out.insert_str(0, &heading);
        }
        Ok(wrap(open, &out))
    }
}
