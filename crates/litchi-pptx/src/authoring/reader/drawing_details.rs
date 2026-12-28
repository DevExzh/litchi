//! Slide hyperlinks and unsupported drawing effects.

use super::{ClickSite, Effect, Element, Link, Location, Reader, Subject};

impl Reader<'_> {
    pub(super) fn drawing_effects(&mut self, shape: &Element, location: Location) {
        let props = shape.child("spPr");
        let line = props.and_then(|p| p.child("ln"));
        if line.is_some_and(|l| {
            l.child("gradFill").is_some()
                || l.child("pattFill").is_some()
                || l.child("custDash").is_some()
        }) {
            self.issue(Subject::Outlines, Effect::Approximated, location);
        }
        fn alpha(element: &Element, solid: bool) -> bool {
            element.children.iter().any(|child| {
                (child.name.starts_with("alpha") && !(solid && child.is("alpha")))
                    || alpha(child, solid)
            })
        }
        if [
            line,
            props.and_then(|p| p.child("gradFill")),
            props.and_then(|p| p.child("blipFill")),
            shape.child("blipFill"),
        ]
        .into_iter()
        .flatten()
        .any(|p| alpha(p, false))
            || props
                .and_then(|p| p.child("solidFill"))
                .is_some_and(|p| alpha(p, true))
        {
            self.issue(Subject::Transparency, Effect::NotRead, location);
        }
    }

    pub(super) fn click_details(
        &mut self,
        props: &Element,
        link: Option<&Link>,
        location: Location,
        site: Option<ClickSite>,
    ) {
        if self.media.shared.is_none() {
            return;
        }
        if props
            .child("hlinkHover")
            .or_else(|| props.child("hlinkMouseOver"))
            .is_some_and(is_link)
        {
            self.issue(Subject::Hyperlinks, Effect::NotRead, location);
        }
        let Some(click) = props.child("hlinkClick") else {
            return;
        };
        if link.is_none() && is_link(click) {
            self.issue(Subject::Hyperlinks, Effect::Unreadable, location);
        }
        if let Some(tip) = click.attr("tooltip").filter(|tip| !tip.is_empty()) {
            if let (Some(shared), Some(site), Some(_)) = (&mut self.media.shared, site, link) {
                shared.screen_tips.insert(site, tip.to_owned());
            } else {
                self.issue(Subject::ScreenTips, Effect::NotRead, location);
            }
        }
    }
}

fn is_link(element: &Element) -> bool {
    let action = element.attr("action").unwrap_or_default();
    action.starts_with("ppaction://hlink")
        || (action.is_empty() && element.attr("r:id").is_some_and(|id| !id.is_empty()))
}
