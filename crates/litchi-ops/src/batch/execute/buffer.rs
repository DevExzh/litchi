use super::BatchItem;

// The command stream can be a lazy iterator. Stop buffering before the
// staged byte budget runs out and let the next command start a new group.
pub(super) fn fits(item: &BatchItem<'_>, remaining: &mut usize) -> bool {
    let bytes = size_of::<BatchItem<'_>>()
        + item.path.as_deref().map_or(0, str::len)
        + item.parent.as_deref().map_or(0, str::len);
    let bytes = item.props.as_ref().map_or(bytes, |props| {
        props.iter().fold(bytes, |size, (key, value)| {
            size.saturating_add(key.as_str().len())
                .saturating_add(value.as_text().map_or(0, str::len))
        })
    });
    let Some(left) = remaining.checked_sub(bytes) else {
        return false;
    };
    *remaining = left;
    true
}
