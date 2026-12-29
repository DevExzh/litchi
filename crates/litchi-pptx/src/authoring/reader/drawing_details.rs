//! Slide hyperlinks and unsupported drawing effects.

use super::{ClickSite, Effect, Element, Link, Location, PackURI, Reader, Subject};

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

    pub(super) fn click_site(&self, location: Location) -> Option<ClickSite> {
        match location {
            Location::Shape {
                container: super::Container::Slide(_),
                index,
            } => Some(ClickSite::shape(self.output_slide, index as u32)),
            _ => None,
        }
    }
    pub(super) fn click_details(
        &mut self,
        owner: &PackURI,
        props: &Element,
        link: Option<&Link>,
        location: Location,
        site: Option<ClickSite>,
    ) {
        if self.actions.is_none() || props.children.is_empty() {
            return;
        }
        // Both shape and run readers use the first click element.
        let mut retained = link.is_some();
        for event in &props.children {
            let trigger = match event.name.as_str() {
                "hlinkHover" | "hlinkMouseOver" => "hover",
                "hlinkClick" if std::mem::take(&mut retained) => {
                    if let Some(tip) = event.attr("tooltip").filter(|tip| !tip.is_empty()) {
                        if let (Some(shared), Some(site)) = (&mut self.actions, site) {
                            shared.screen_tips.insert(site, tip.to_owned());
                        } else {
                            self.issue(Subject::ScreenTips, Effect::NotRead, location);
                        }
                    }
                    continue;
                },
                "hlinkClick" => "click",
                _ => continue,
            };
            let at = if site.is_some_and(|s| s.run.is_some()) {
                "text"
            } else {
                "shape"
            };
            if action_target(event).is_some() {
                // The media reader reports a displaced hover action with its sound.
                if event.is("hlinkHover")
                    && event.child("snd").is_some()
                    && site.is_some_and(|s| s.run.is_none())
                {
                    continue;
                }
                let id = event.attr("r:id").unwrap_or_default();
                let rel = self.target(owner, id);
                let address = rel.as_ref().map_or(id, |(url, ..)| url);
                let action = event.attr("action").unwrap_or_default();
                self.lost_action(location, format!("{at} {trigger} {action} {address}"));
            } else if let Some(tip) = event.attr("tooltip").filter(|tip| !tip.is_empty()) {
                self.lost_action(location, format!("{at} {trigger} screen tip {tip}"));
            }
        }
    }
}

/// An empty action can still own an independent sound or screen tip.
pub(super) fn action_target(event: &Element) -> Option<&str> {
    match event.attr("action") {
        Some("ppaction://media") => None,
        None | Some("" | "ppaction://noaction") => event.attr("r:id").filter(|id| !id.is_empty()),
        action => action,
    }
}

impl Reader<'_> {
    pub(super) fn link(&self, element: &Element, owner: &PackURI) -> Option<Link> {
        use crate::actions::{Jump, Kind, classify};
        let id = element.attr("r:id").filter(|id| !id.is_empty());
        let action = element.attr("action").filter(|a| !a.is_empty());
        let kind = classify(action, id.is_some());
        match kind {
            Kind::SlideShowJump(jump) if id.is_none() => Some(match jump {
                Jump::NextSlide => Link::NextSlide,
                Jump::PreviousSlide => Link::PreviousSlide,
                Jump::FirstSlide => Link::FirstSlide,
                Jump::LastSlide => Link::LastSlide,
                Jump::LastSlideViewed => Link::LastSlideViewed,
                Jump::EndShow => Link::EndShow,
            }),
            Kind::CustomShow { id: show } if id.is_none() => {
                self.show_ids.get(&show)?.map(Link::CustomShow)
            },
            Kind::Unknown if id.is_none() => {
                let at = crate::hyperlinks::slide_number(action?)?.checked_sub(1)?;
                self.slide_parts.get(at).map(|_| Link::Slide(at))
            },
            Kind::Hyperlink | Kind::File | Kind::SlideJump => {
                let (target, external, rel) = self.target(owner, id?)?;
                if crate::hyperlinks::external_mode(&rel)? != external {
                    return None;
                }
                if external {
                    return (kind != Kind::SlideJump
                        && crate::hyperlinks::allowed_address(&target))
                    .then_some(Link::Url(target));
                }
                if kind == Kind::File {
                    return None;
                }
                self.slide_parts
                    .iter()
                    .position(|name| *name == target)
                    .map(Link::Slide)
            },
            _ => None,
        }
    }
}
