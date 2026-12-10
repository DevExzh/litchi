//! BIFF caches may omit blank points, and keep the cached name alongside
//! a series-title reference. The shared chart writer emits dense point
//! indexes. Restore the sparse indexes in its own serialized series only.

use std::fmt::Write as _;

#[derive(Default)]
pub(super) struct Series {
    pub(super) name: Option<String>,
    fields: Vec<Field>,
}

struct Field {
    tag: &'static str,
    count: usize,
    indexes: Vec<u16>,
    numeric_categories: bool,
}

impl Series {
    pub(super) fn field(
        &mut self,
        tag: &'static str,
        declared: u16,
        indexes: Vec<u16>,
        numeric_categories: bool,
    ) {
        let count =
            usize::from(declared).max(indexes.last().map_or(0, |index| usize::from(*index) + 1));
        if numeric_categories
            || (!indexes.is_empty()
                && (count != indexes.len()
                    || !indexes
                        .iter()
                        .enumerate()
                        .all(|(i, n)| i == usize::from(*n))))
        {
            self.fields.push(Field {
                tag,
                count,
                indexes,
                numeric_categories,
            });
        }
    }

    fn empty(&self) -> bool {
        self.name.is_none() && self.fields.is_empty()
    }
}

fn points(xml: &str, field: &Field) -> Option<String> {
    let mut out = String::with_capacity(xml.len());
    let mut tail = xml;
    // The enclosing chart, including every tag matched here, was just
    // serialized by the DrawingML writer. Source text is XML-escaped.
    if let Some((head, rest)) = tail.split_once("<c:ptCount val=\"") {
        let (_, rest) = rest.split_once('"')?;
        let _ = write!(out, "{head}<c:ptCount val=\"{}\"", field.count);
        tail = rest;
        for index in &field.indexes {
            let (prefix, rest) = tail.split_once("<c:pt idx=\"")?;
            let (_, rest) = rest.split_once('"')?;
            let _ = write!(out, "{prefix}<c:pt idx=\"{index}\"");
            tail = rest;
        }
    }
    out.push_str(tail);
    if field.numeric_categories {
        out = out
            .replace("<c:strRef>", "<c:numRef>")
            .replace("</c:strRef>", "</c:numRef>")
            .replace(
                "<c:strCache>",
                "<c:numCache><c:formatCode>General</c:formatCode>",
            )
            .replace("</c:strCache>", "</c:numCache>")
            .replace(
                "<c:strLit>",
                "<c:numLit><c:formatCode>General</c:formatCode>",
            )
            .replace("</c:strLit>", "</c:numLit>");
    }
    Some(out)
}

pub(super) fn finish(bytes: Vec<u8>, series: &[Series]) -> Option<Vec<u8>> {
    if series.iter().all(Series::empty) {
        return Some(bytes);
    }
    let xml = String::from_utf8(bytes).ok()?;
    let mut out = String::with_capacity(xml.len());
    let mut tail = xml.as_str();
    for cache in series {
        let (head, rest) = tail.split_once("<c:ser>")?;
        let (body, rest) = rest.split_once("</c:ser>")?;
        out.push_str(head);
        out.push_str("<c:ser>");
        let mut edits = Vec::new();
        if let Some(name) = &cache.name {
            let at = body.find("</c:strRef>")?;
            let value = litchi_xlsx::authoring::chart::writer::escaped_text(name);
            edits.push((at,at,format!("<c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{value}</c:v></c:pt></c:strCache>")));
        }
        for field in &cache.fields {
            let start = body.find(&format!("<c:{}>", field.tag))?;
            let stop = start + body[start..].find(&format!("</c:{}>", field.tag))?;
            edits.push((start, stop, points(&body[start..stop], field)?));
        }
        edits.sort_by_key(|e| e.0);
        let mut last = 0;
        for (start, end, replacement) in edits {
            out.push_str(body.get(last..start)?);
            out.push_str(&replacement);
            last = end;
        }
        out.push_str(&body[last..]);
        out.push_str("</c:ser>");
        tail = rest;
    }
    out.push_str(tail);
    Some(out.into_bytes())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn sparse_numeric_points_keep_their_indexes_and_declared_count() {
        let mut series = Series::default();
        series.field("val", 8, vec![2, 6], false);
        let xml=b"<c:ser><c:val><c:numLit><c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>20</c:v></c:pt><c:pt idx=\"1\"><c:v>60</c:v></c:pt></c:numLit></c:val></c:ser>";
        let out = String::from_utf8(finish(xml.to_vec(), &[series]).unwrap()).unwrap();
        assert!(out.contains("<c:ptCount val=\"8\"/>"));
        assert!(out.contains("<c:pt idx=\"2\"><c:v>20</c:v>"));
        assert!(out.contains("<c:pt idx=\"6\"><c:v>60</c:v>"));
    }
}
