//! Decoded string charges shared by the slide reader and generated drawings.

pub(super) const fn name_bytes(namespace: &str, prefix: &str, name: &str) -> usize {
    namespace.len() + prefix.len() + name.len()
}

/// Names emitted on a new transitional slide. An empty local name charges
/// a namespace declaration, which stores only the prefix and URI.
pub const fn names(p: &[&str], a: &[&str], r: &[&str]) -> usize {
    const fn sum(namespace: &str, prefix: &str, names: &[&str]) -> usize {
        let mut total = 0;
        let mut i = 0;
        while i < names.len() {
            total += name_bytes(namespace, prefix, names[i]);
            i += 1;
        }
        total
    }
    sum(super::PML, "p", p) + sum(super::DML, "a", a) + sum(super::REL, "r", r)
}

/// The cell body and properties emitted by the table writer, before its
/// text and any end mark for an empty cell.
pub const CELL: usize = names(
    &[],
    &["tc", "txBody", "bodyPr", "lstStyle", "p", "r", "t", "tcPr"],
    &[],
);

/// What the reader charges for `slide`, even above its limit.
#[must_use]
pub fn slide(slide: &[u8]) -> Option<usize> {
    let limits = super::Limits {
        max_string_bytes: usize::MAX,
        ..super::Limits::DEFAULT
    };
    Some(
        super::slide_conformance_usage(slide, limits)
            .ok()?
            .1
            .strings,
    )
}

#[cfg(test)]
mod tests {
    #[test]
    fn generated_cell_charge_matches_the_reader() {
        let xml = format!(
            r#"<a:tc xmlns:a="{}"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>λ&amp;</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"#,
            super::super::DML,
        );
        let usage = super::super::fragment_usage(xml.as_bytes()).unwrap();
        assert_eq!(
            usage.strings,
            super::names(&[], &[""], &[]) + super::CELL + "λ&".len()
        );
    }
}
