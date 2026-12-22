//! Standard ODF metadata and typed user-defined properties.

use super::*;
use crate::shared::odf::meta::meta_xml;
use litchi_ooxml_common::custom::Value;

pub(super) fn document_meta(doc: &Document, rec: &mut Recorder<'_>) -> Result<String> {
    let m = &doc.metadata;
    let mut xml = meta_xml(m);
    let mut extra = String::new();
    if let Some(t) = m.last_printed {
        extra.push_str(&element("meta:print-date", "", &t.to_string()));
    }
    if let Some(props) = &doc.custom_props {
        for (name, value) in props.iter() {
            let (ty, v) = match value {
                Value::Text(v) => ("string", v.clone()),
                Value::Bool(v) => ("boolean", v.to_string()),
                Value::Time(v) => (
                    "date",
                    format!(
                        "{}+00:00",
                        litchi_core::metadata::Timestamp::Utc(*v).clock()
                    ),
                ),
                Value::ExtendedTime(clock) => ("date", format!("{clock}+00:00")),
                Value::F32(v) => ("float", v.to_string()),
                Value::F64(v) => ("float", v.to_string()),
                Value::I32(v) => ("float", v.to_string()),
                Value::I64(v) => {
                    if v.unsigned_abs() > (1u64 << 53) {
                        rec.degraded(Category::Metadata, Location::Document, Reason::Rounded)?;
                    }
                    ("float", v.to_string())
                },
                Value::Empty => {
                    rec.degraded(Category::Metadata, Location::Document, Reason::Approximated)?;
                    ("string", String::new())
                },
            };
            let mut a = String::new();
            attr(&mut a, "meta:name", name);
            attr(&mut a, "meta:value-type", ty);
            extra.push_str(&element("meta:user-defined", &a, &escaped(&v)));
        }
    }
    if let Some(i) = xml.rfind("</office:meta>") {
        xml.insert_str(i, &extra);
    }
    // The shared metadata writer regenerates the producer and omits source-layout statistics.
    if m.identifier.is_some()
        || m.template.is_some()
        || m.page_count.is_some()
        || m.word_count.is_some()
        || m.character_count.is_some()
        || m.character_count_with_spaces.is_some()
        || m.application.is_some()
        || m.category.is_some()
        || m.company.is_some()
        || m.manager.is_some()
        || m.content_status.is_some()
        || m.content_type.is_some()
        || m.version.is_some()
        || m.last_backup.is_some()
        || m.hyperlink_base.is_some()
        || m.security.is_some()
        || m.codepage.is_some()
        || m.revision
            .as_ref()
            .is_some_and(|v| v.trim().parse::<u32>().is_err())
    {
        rec.degraded(
            Category::Metadata,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if doc.vba_project.is_some() {
        rec.dropped(
            Category::Macros,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if doc.settings.protection.is_some() {
        rec.dropped(
            Category::Protection,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    // meta_xml escapes markup in every scalar. Preserve any whitespace-only
    // scalar explicitly when passing its output to the compact XML publisher.
    let mut compact = String::with_capacity(xml.len());
    for fragment in xml.split_inclusive('>') {
        if let Some((text, tag)) = fragment.split_once('<') {
            if text.trim().is_empty() {
                literal(&mut compact, text);
            } else {
                compact.push_str(text);
            }
            compact.push('<');
            compact.push_str(tag);
        }
    }
    Ok(compact)
}
