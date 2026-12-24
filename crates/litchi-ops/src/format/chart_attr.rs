//! Read one DrawingML shape attribute from a chart property stream.
pub(super) fn get(xml: &[u8], path: &str, attr: &[u8]) -> Option<String> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut depth = 0usize;
    let mut matched = 0usize;
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) => {
                if depth == matched + 1 {
                    let mut names = path.split_ascii_whitespace().skip(matched);
                    if names
                        .next()
                        .is_some_and(|n| n.as_bytes() == e.local_name().as_ref())
                    {
                        if names.next().is_none() {
                            return String::from_utf8(
                                e.try_get_attribute(attr).ok()??.value.into_owned(),
                            )
                            .ok();
                        }
                        matched += 1;
                    }
                }
                depth += 1;
            },
            Event::End(_) => {
                depth = depth.checked_sub(1)?;
                matched = matched.min(depth.saturating_sub(1));
            },
            Event::Eof => return None,
            _ => {},
        }
    }
}
