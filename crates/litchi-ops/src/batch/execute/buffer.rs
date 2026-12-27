use super::BatchItem;

// The command stream can be a lazy iterator. Stop buffering before the
// staged byte budget runs out and let the next command start a new group.
pub(super) fn fits(item: &BatchItem<'_>, remaining: &mut usize) -> bool {
    let fields = [
        &item.path,
        &item.parent,
        &item.kind,
        &item.path2,
        &item.from,
        &item.to,
        &item.after,
        &item.before,
        &item.part,
        &item.xpath,
        &item.xml,
        &item.selector,
        &item.text,
        &item.doc_fonts,
    ];
    let bytes = fields
        .into_iter()
        .flatten()
        .fold(size_of::<BatchItem<'_>>(), |size, s| {
            size.saturating_add(s.len())
        });
    let bytes = item.props.as_ref().map_or(bytes, |props| {
        props.iter().fold(bytes, |size, (key, value)| {
            let size = size
                .saturating_add(key.as_str().len())
                .saturating_add(size_of_val(value));
            match value {
                crate::PropValue::List(strings) => strings.iter().fold(size, |sum, s| {
                    sum.saturating_add(size_of::<String>())
                        .saturating_add(s.len())
                }),
                _ => size.saturating_add(value.as_text().map_or(0, str::len)),
            }
        })
    });
    let Some(left) = remaining.checked_sub(bytes) else {
        return false;
    };
    *remaining = left;
    true
}
