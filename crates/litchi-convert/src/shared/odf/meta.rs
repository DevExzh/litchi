//! The `meta.xml` part of an `OpenDocument` package (ODF 1.3 part 3,
//! 4 "Metadata").

use litchi_core::Metadata;

use super::xml::push_text;

fn element(out: &mut String, name: &str, value: &str) {
    out.push('<');
    out.push_str(name);
    out.push('>');
    push_text(out, value);
    out.push_str("</");
    out.push_str(name);
    out.push('>');
}

/// The `meta.xml` of a converted document: the generator, then each field
/// of `metadata` that ODF stores in `office:meta`. The document statistics
/// are left out: they describe the source layout, not the converted one.
pub(crate) fn meta_xml(metadata: &Metadata) -> String {
    write_metadata(metadata, metadata.language.as_deref())
}

/// Ordinary spreadsheet and presentation exports omit an empty language.
#[cfg(any(feature = "ods", feature = "odp", test))]
pub(crate) fn normalized_meta_xml(metadata: &Metadata) -> String {
    let language = metadata
        .language
        .as_deref()
        .map(str::trim)
        .filter(|s| !s.is_empty());
    write_metadata(metadata, language)
}

fn write_metadata(metadata: &Metadata, language: Option<&str>) -> String {
    let mut out = String::from(concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?>"#,
        r#"<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0""#,
        r#" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/""#,
        r#" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3">"#,
        "<office:meta>"
    ));
    element(
        &mut out,
        "meta:generator",
        litchi_core::producer::NAME_AND_VERSION,
    );
    let fields = [
        ("dc:title", metadata.title.as_deref()),
        ("dc:subject", metadata.subject.as_deref()),
        ("dc:description", metadata.description.as_deref()),
        ("meta:initial-creator", metadata.author.as_deref()),
        ("dc:creator", metadata.last_modified_by.as_deref()),
        ("dc:language", language),
    ];
    for (name, value) in fields {
        if let Some(value) = value {
            element(&mut out, name, value);
        }
    }
    for keyword in &metadata.keywords {
        element(&mut out, "meta:keyword", keyword);
    }
    if let Some(created) = metadata.created {
        element(&mut out, "meta:creation-date", &created.to_string());
    }
    if let Some(modified) = metadata.modified {
        element(&mut out, "dc:date", &modified.to_string());
    }
    if let Some(cycles) = metadata
        .revision
        .as_deref()
        .and_then(|revision| revision.trim().parse::<u32>().ok())
    {
        element(&mut out, "meta:editing-cycles", &cycles.to_string());
    }
    if let Some(minutes) = metadata.editing_time_minutes {
        element(&mut out, "meta:editing-duration", &format!("PT{minutes}M"));
    }
    out.push_str("</office:meta></office:document-meta>");
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn empty_metadata_writes_only_the_generator() {
        let xml = meta_xml(&Metadata::default());
        assert!(xml.contains("<meta:generator>"));
        assert!(!xml.contains("dc:title"));
        assert!(xml.ends_with("</office:meta></office:document-meta>"));
    }

    #[test]
    fn empty_language_is_omitted() {
        let meta = Metadata {
            language: Some("   ".into()),
            ..Default::default()
        };
        assert!(!normalized_meta_xml(&meta).contains("dc:language"));
        assert!(meta_xml(&meta).contains("<dc:language>&#32;&#32;&#32;</dc:language>"));
        let meta = Metadata {
            language: Some(" en ".into()),
            ..Default::default()
        };
        assert!(meta_xml(&meta).contains("<dc:language> en </dc:language>"));
        assert!(normalized_meta_xml(&meta).contains("<dc:language>en</dc:language>"));
    }

    #[test]
    fn fields_are_escaped_and_ordered() {
        let metadata = Metadata {
            title: Some("Q&A <draft>".to_owned()),
            author: Some("Ada".to_owned()),
            last_modified_by: Some("Grace".to_owned()),
            keywords: vec!["one".to_owned(), "two".to_owned()],
            created: Some(litchi_core::metadata::Timestamp::parse("2024-01-02T03:04:05Z").unwrap()),
            revision: Some("7".to_owned()),
            editing_time_minutes: Some(90),
            ..Metadata::default()
        };
        let xml = meta_xml(&metadata);
        assert!(xml.contains("<dc:title>Q&amp;A &lt;draft&gt;</dc:title>"));
        assert!(xml.contains("<meta:initial-creator>Ada</meta:initial-creator>"));
        assert!(xml.contains("<dc:creator>Grace</dc:creator>"));
        assert!(xml.contains("<meta:keyword>one</meta:keyword><meta:keyword>two</meta:keyword>"));
        assert!(xml.contains("<meta:creation-date>2024-01-02T03:04:05Z</meta:creation-date>"));
        assert!(xml.contains("<meta:editing-cycles>7</meta:editing-cycles>"));
        assert!(xml.contains("<meta:editing-duration>PT90M</meta:editing-duration>"));
    }
}
