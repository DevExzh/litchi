//! Click listeners and drawing hyperlinks.

use super::{Event, Object, Range, attribute, local, reader};

/// What clicking a shape does: an `office:event-listeners` click listener
/// of the shape, else the `draw:a` the shape sits in.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Click {
    action: Option<String>,
    href: Option<String>,
    /// The listener element's bytes (`None` for a `draw:a` link).
    listener: Option<Range<usize>>,
    /// The `office:event-listeners` container and how many listeners it
    /// holds.
    container: Option<(Range<usize>, usize)>,
}

impl Click {
    /// `presentation:action` of a listener (`show`, `next-page`,
    /// `first-page`, ...); `None` for a `draw:a` link.
    #[must_use]
    pub fn action(&self) -> Option<&str> {
        self.action.as_deref()
    }

    /// `xlink:href`: a URL, or `#PageName` for a slide.
    #[must_use]
    pub fn href(&self) -> Option<&str> {
        self.href.as_deref()
    }

    /// Whether the click comes from a `draw:a` around the shape.
    #[must_use]
    pub fn is_wrapper(&self) -> bool {
        self.listener.is_none()
    }

    /// The listener element's bytes.
    pub(crate) fn listener(&self) -> Option<Range<usize>> {
        self.listener.clone()
    }

    /// The listener container and its listener count.
    pub(crate) fn container(&self) -> Option<(Range<usize>, usize)> {
        self.container.clone()
    }
}

/// The click action of `object`: its own click listener, else a `draw:a`
/// that holds only it.
#[must_use]
pub fn shape_click(xml: &str, object: &Object) -> Option<Click> {
    if let Some(click) = listener_click(xml, object) {
        return Some(click);
    }
    wrapper_click(xml, object)
}

fn listener_click(xml: &str, object: &Object) -> Option<Click> {
    let range = object.range();
    let source = xml.get(range.clone())?;
    if !source.contains("event-listener") {
        return None;
    }
    let mut reader = reader(source);
    let mut depth = 0usize;
    let mut container: Option<(usize, usize)> = None;
    let mut listeners = 0usize;
    let mut click: Option<Click> = None;
    loop {
        let start = usize::try_from(reader.buffer_position()).unwrap_or(0);
        let event = reader.read_event().ok()?;
        let end = usize::try_from(reader.buffer_position()).unwrap_or(source.len());
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let empty = matches!(source.as_bytes().get(end.saturating_sub(2)), Some(b'/'));
                let level = depth + 1;
                let name = tag.name();
                let name = local(name.as_ref());
                if level == 2 && name == b"event-listeners" {
                    container = Some((start, if empty { end } else { usize::MAX }));
                }
                if level == 3 && container.is_some() && name == b"event-listener" {
                    listeners += 1;
                    let event_name = attribute(&tag, b"event-name");
                    if click.is_none()
                        && event_name
                            .as_deref()
                            .is_some_and(|name| name.rsplit(':').next() == Some("click"))
                    {
                        click = Some(Click {
                            action: attribute(&tag, b"action"),
                            href: attribute(&tag, b"href"),
                            listener: Some(range.start + start..range.start + end),
                            container: None,
                        });
                        if !empty {
                            // The listener's end is fixed when it closes.
                            if let Some(click) = click.as_mut() {
                                click.listener = Some(range.start + start..usize::MAX);
                            }
                        }
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(tag) => {
                let name = tag.name();
                let name = local(name.as_ref());
                if depth == 3
                    && name == b"event-listener"
                    && let Some(click) = click.as_mut()
                    && let Some(listener) = click.listener.as_mut()
                    && listener.end == usize::MAX
                {
                    listener.end = range.start + end;
                }
                if depth == 2
                    && name == b"event-listeners"
                    && let Some(open) = container.as_mut()
                {
                    open.1 = end;
                }
                depth = depth.saturating_sub(1);
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let mut click = click?;
    if let Some((start, end)) = container {
        click.container = Some((range.start + start..range.start + end, listeners));
    }
    Some(click)
}

/// The opening and closing tags of a `draw:a` whose only content is
/// `object`.
pub(crate) fn wrapper_ranges(xml: &str, object: &Object) -> Option<(Range<usize>, Range<usize>)> {
    let start = object.range().start;
    let before = xml.get(..start)?.trim_end();
    if !before.ends_with('>') {
        return None;
    }
    let open = before.rfind('<')?;
    let tag = &before[open..];
    if tag.starts_with("</") || tag.ends_with("/>") {
        return None;
    }
    let qualified = tag[1..]
        .split(|character: char| character.is_ascii_whitespace() || character == '>')
        .next()?;
    if local(qualified.as_bytes()) != b"a" {
        return None;
    }
    // The link must close right after the object.
    let end = object.range().end;
    let after = xml.get(end..)?;
    let trimmed = after.trim_start();
    let close = format!("</{qualified}>");
    if !trimmed.starts_with(&close) {
        return None;
    }
    let whole_end = end + (after.len() - trimmed.len()) + close.len();
    Some((open..before.len(), whole_end - close.len()..whole_end))
}

/// A `draw:a` whose whole content is `object`.
fn wrapper_click(xml: &str, object: &Object) -> Option<Click> {
    let (tag, _) = wrapper_ranges(xml, object)?;
    let mut reader = reader(xml.get(tag)?);
    let Ok(Event::Start(start)) = reader.read_event() else {
        return None;
    };
    Some(Click {
        action: None,
        href: attribute(&start, b"href"),
        listener: None,
        container: None,
    })
}
