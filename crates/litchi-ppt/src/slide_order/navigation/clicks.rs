//! Shape clicks and text ranges share one definition list and destination table.

use super::{Binding, Destinations, Error, Refusal, Result, Transaction};
use crate::document_structure::Slide;
use crate::hyperlink::{
    Click, ClickAction, Hyperlinks, Interaction, InteractionJump, SlideAddress, Target,
    edit::{Definition, add_definition, click_atom, click_container},
};
use std::sync::Arc;

impl Destinations {
    pub(in crate::slide_order) fn click(
        &self,
        interaction: &Interaction,
        links: &Hyperlinks,
        order: &[Slide],
    ) -> Option<ClickAction> {
        ClickAction::resolve_with(interaction, links, &|key, address| {
            let binding = self.0.as_ref()?.get(&key)?;
            let (persist, id) = binding.identity?;
            // Check the definition actually written. The original ordinal
            // stays bound to the opened slide until publication.
            match address {
                SlideAddress::Id(actual) if !binding.ordinal && actual == id => {},
                SlideAddress::Ordinal(at) if binding.ordinal && at == binding.at.get() => {},
                _ => return None,
            }
            order
                .iter()
                .position(|s| s.persist_id() == persist && s.slide_id() == id)
                .map(super::Position::new)
        })
    }
}

#[derive(Default)]
pub(in crate::slide_order) struct Encoded {
    pub(in crate::slide_order) document: Option<Vec<u8>>,
    pub(in crate::slide_order) container: Option<Vec<u8>>,
}

impl Transaction {
    pub(in crate::slide_order) fn encode_click(
        &mut self,
        click: Option<&Click>,
    ) -> Result<Encoded> {
        let Some(click) = click else {
            return Ok(Encoded::default());
        };
        let invalid = |reason| {
            Error::Refused(Refusal::InvalidElementValue {
                element: "hyperlink",
                reason,
            })
        };
        let limits = self.source.limits();
        let (friendly, location);
        let mut binding = None;
        let tooltip = click.tooltip.as_deref();
        let definition = match &click.target {
            Target::CustomShow(_) => return Err(invalid("named-show clicks can only be read")),
            Target::Jump(InteractionJump::None | InteractionJump::LastSlideViewed) => {
                return Err(invalid("the jump is not a hyperlink target"));
            },
            Target::Jump(_) if tooltip.is_some() => {
                return Err(invalid("a slide-show jump has no screen tip"));
            },
            Target::Jump(_) => None,
            Target::Url(url) => {
                if url.is_empty() || url.contains('\0') {
                    return Err(invalid("the URL is empty or holds a NUL character"));
                }
                Some(Definition {
                    friendly_name: url,
                    target: Some(url),
                    location: None,
                    tooltip,
                })
            },
            Target::Slide(at) => {
                let slide = *self
                    .document
                    .slides()?
                    .get(at.get())
                    .ok_or(invalid("the target slide is outside the presentation"))?;
                binding = Some(Binding::new(slide, *at, false));
                let number = at.get() + 1;
                friendly = format!("Slide {number}");
                location = format!("{},{number},{friendly}", slide.slide_id());
                Some(Definition {
                    friendly_name: &friendly,
                    target: None,
                    location: Some(&location),
                    tooltip,
                })
            },
        };
        let (document, id) = if let Some(definition) = definition {
            let (record, id) = add_definition(self.working.document.bytes(), &definition, &limits)?;
            if let Some(binding) = binding {
                Arc::make_mut(self.destinations.0.get_or_insert_with(Arc::default))
                    .insert(id, binding);
            }
            (Some(record), id)
        } else {
            (None, 0)
        };
        Ok(Encoded {
            document,
            container: Some(click_container(&click_atom(&click.target, id), &limits)?),
        })
    }
}
