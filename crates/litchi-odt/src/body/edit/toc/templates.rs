//! Writer's outline templates. Change individual tokens in place so that
//! custom spans, chapter settings and style references survive a set.
use super::{Body, ContentsUpdate, Ns, Result, apply_attribute, children, split, wrap, xml};

fn tab(body: Body<'_>, leader: Option<char>) -> String {
    let p = body.prefixes();
    let s = p.prefix(Ns::Style);
    let t = p.prefix(Ns::Text);
    let mut tag = format!("<{t}:index-entry-tab-stop {s}:type=\"right\"/>");
    super::super::layout::bind(&mut tag, p, &[Ns::Style]);
    set_leader(body, &mut tag, leader);
    tag
}

fn set_leader(body: Body<'_>, tag: &mut String, leader: Option<char>) {
    let p = body.prefixes();
    let value = leader.map(|c| c.to_string());
    let old = xml::attribute(tag, p, Ns::Style, "leader-char");
    if old.as_deref().filter(|s| *s != " ") != value.as_deref() {
        super::super::layout::bind(tag, p, &[Ns::Style]);
        apply_attribute(tag, p, Ns::Style, "leader-char", value.as_deref());
    }
}

fn append(body: Body<'_>, update: &ContentsUpdate, out: &mut String, defaults: bool) {
    let t = body.prefixes().prefix(Ns::Text);
    let link = update.hyperlinks.unwrap_or(defaults);
    let mut tokens = String::new();
    if link {
        tokens.push_str(&format!("<{t}:index-entry-link-start/>"));
    }
    tokens.push_str(&format!(
        "<{t}:index-entry-chapter/><{t}:index-entry-text/>"
    ));
    tokens.push_str(&tab(body, update.leader.unwrap_or(Some('.'))));
    if update.page_numbers.unwrap_or(defaults) {
        tokens.push_str(&format!("<{t}:index-entry-page-number/>"));
    }
    if link {
        tokens.push_str(&format!("<{t}:index-entry-link-end/>"));
    }
    for level in 1..=10 {
        out.push_str(&format!("<{t}:table-of-content-entry-template {t}:outline-level=\"{level}\" {t}:style-name=\"Contents_20_{level}\">{tokens}</{t}:table-of-content-entry-template>"));
    }
}

fn title(t: &str, value: &str) -> String {
    let mut out = format!("<{t}:index-title-template {t}:style-name=\"Contents_20_Heading\">");
    xml::escape_into(&mut out, value);
    out + &format!("</{t}:index-title-template>")
}

pub(super) fn new_source(body: Body<'_>, update: &ContentsUpdate, out: &mut String) {
    let t = body.prefixes().prefix(Ns::Text);
    let depth = update.levels.unwrap_or(3);
    out.push_str(&format!(
        "<{t}:table-of-content-source {t}:outline-level=\"{depth}\" {t}:use-index-marks=\"false\">"
    ));
    out.push_str(&title(t, update.title.as_deref().unwrap_or_default()));
    append(body, update, out, true);
    out.push_str(&format!("</{t}:table-of-content-source>"));
}

fn tokens(body: Body<'_>, inner: &str, update: &ContentsUpdate) -> Result<String> {
    let t = body.prefixes().prefix(Ns::Text);
    let mut out = String::new();
    let mut start = false;
    let mut end = false;
    let mut page = false;
    let mut tabbed = false;
    let mut at = 0;
    let mut page_at = None;
    for (local, child) in children(body, inner)? {
        let pos = child.as_ptr() as usize - inner.as_ptr() as usize;
        out.push_str(&inner[at..pos]);
        at = pos + child.len();
        match local {
            "index-entry-link-start" | "index-entry-link-end" => {
                if update.hyperlinks == Some(false) {
                    continue;
                }
                if local == "index-entry-link-start" {
                    start = true;
                } else {
                    end = true;
                    page_at.get_or_insert(out.len());
                }
            },
            "index-entry-page-number" => {
                page_at.get_or_insert(out.len());
                if update.page_numbers == Some(false) {
                    continue;
                }
                page = true;
            },
            "index-entry-tab-stop" => {
                tabbed = true;
                if let Some(leader) = update.leader {
                    let mut tag = split(child).0.to_owned();
                    super::super::layout::bind(&mut tag, p, &[Ns::Style]);
                    set_leader(body, &mut tag, leader);
                    out.push_str(&tag);
                    out.push_str(&child[split(child).0.len()..]);
                    continue;
                }
            },
            _ => {},
        }
        out.push_str(child);
    }
    out.push_str(&inner[at..]);
    let pos = page_at.unwrap_or(out.len());
    if update.page_numbers == Some(true) && !page {
        out.insert_str(pos, &format!("<{t}:index-entry-page-number/>"));
    }
    if !tabbed && let Some(leader) = update.leader {
        out.insert_str(pos, &tab(body, leader));
    }
    if update.hyperlinks == Some(true) {
        if !start {
            out.insert_str(0, &format!("<{t}:index-entry-link-start/>"));
        }
        if !end {
            out.push_str(&format!("<{t}:index-entry-link-end/>"));
        }
    }
    Ok(out)
}

pub(super) fn edit(body: Body<'_>, source: &str, update: &ContentsUpdate) -> Result<String> {
    let p = body.prefixes();
    let (old, inner) = split(source);
    let mut tag = old.to_owned();
    if let Some(n) = update.levels
        && xml::attribute(old, p, Ns::Text, "outline-level").and_then(|v| v.parse().ok()) != Some(n)
    {
        apply_attribute(&mut tag, p, Ns::Text, "outline-level", Some(&n.to_string()));
    }
    let switches =
        update.hyperlinks.is_some() || update.page_numbers.is_some() || update.leader.is_some();
    let mut found = false;
    let mut titled = false;
    let mut out = String::new();
    let mut at = 0;
    for (local, child) in children(body, inner)? {
        let pos = child.as_ptr() as usize - inner.as_ptr() as usize;
        out.push_str(&inner[at..pos]);
        at = pos + child.len();
        let (open, content) = split(child);
        if local == "table-of-content-entry-template" && switches {
            found = true;
            let new = tokens(body, content, update)?;
            if new != content {
                out.push_str(&wrap(open, &new));
                continue;
            }
        }
        if local == "index-title-template"
            && let Some(value) = &update.title
        {
            titled = true;
            if xml::unescape(content.trim()) != *value {
                if content.contains('<') {
                    return Err(super::entries::unsupported());
                }
                let mut escaped = String::new();
                xml::escape_into(&mut escaped, value);
                out.push_str(&wrap(open, &escaped));
                continue;
            }
        }
        out.push_str(child);
    }
    out.push_str(&inner[at..]);
    if !titled && let Some(value) = &update.title {
        out.insert_str(0, &title(p.prefix(Ns::Text), value));
    }
    if !found
        && (update.hyperlinks == Some(true)
            || update.page_numbers == Some(true)
            || update.leader.is_some())
    {
        append(body, update, &mut out, false);
    }
    Ok(if tag == old && out == inner {
        source.to_owned()
    } else {
        wrap(&tag, &out)
    })
}

// Only regenerate results when every source setting and token agrees with
// our outline writer. Custom templates are evaluated by the layout engine.
pub(super) fn generated(body: Body<'_>, source: &str) -> Result<Option<ContentsUpdate>> {
    let p = body.prefixes();
    let (tag, inner) = split(source);
    let mut config = ContentsUpdate {
        levels: xml::attribute(tag, p, Ns::Text, "outline-level").and_then(|s| s.parse().ok()),
        ..Default::default()
    };
    let mut items = children(body, inner)?;
    let (
        Some(("index-title-template", title)),
        Some(("table-of-content-entry-template", template)),
    ) = (items.next(), items.next())
    else {
        return Ok(None);
    };
    config.title = Some(xml::unescape(split(title).1).into_owned());
    let tokens = split(template).1;
    config.hyperlinks = Some(tokens.contains(":index-entry-link-start"));
    config.page_numbers = Some(tokens.contains(":index-entry-page-number"));
    for (name, token) in children(body, tokens)? {
        if name == "index-entry-tab-stop" {
            config.leader = Some(
                xml::attribute(token, p, Ns::Style, "leader-char").and_then(|v| v.parse().ok()),
            );
        }
    }
    let mut expected = String::new();
    new_source(body, &config, &mut expected);
    Ok((expected == source).then_some(config))
}
