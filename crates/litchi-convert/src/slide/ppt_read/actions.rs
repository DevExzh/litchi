//! Resolve a binary action against slide identities and named shows.
use super::{Category, Link, Location, Reader, Result};
use litchi_ppt::{
    Interaction, InteractionAction, InteractionJump, InteractionLinkTarget, InteractionTrigger,
    hyperlink::{Click, Target},
};

impl Reader<'_, '_, '_> {
    pub(super) fn click(&mut self, interactions: &[Interaction]) -> Option<(Link, Option<String>)> {
        let interaction = interactions
            .iter()
            .find(|interaction| interaction.trigger == InteractionTrigger::Click)?;
        let hyperlinks = self.hyperlinks.as_ref()?;
        if interaction.action == InteractionAction::CustomShow
            || (interaction.action == InteractionAction::Hyperlink
                && interaction.link_target == InteractionLinkTarget::CustomShow)
        {
            let def = interaction.hyperlink(hyperlinks)?;
            let name = def.location.as_ref().or(def.target.as_ref())?;
            let show = *self.show_indices.get(name)?;
            self.recorder.converted(Category::Hyperlinks, 1);
            return Some((
                Link::CustomShow(show),
                def.extension.as_ref().and_then(|e| e.screen_tip.clone()),
            ));
        }
        let click = Click::resolve(interaction, hyperlinks, &self.slide_ids)?;
        let link = match click.target {
            Target::Url(url) if litchi_pptx::hyperlinks::allowed_address(&url) => Link::Url(url),
            Target::Url(_) => return None,
            Target::Slide(position) => Link::Slide(position.get()),
            Target::Jump(jump) => match jump {
                InteractionJump::NextSlide => Link::NextSlide,
                InteractionJump::PreviousSlide => Link::PreviousSlide,
                InteractionJump::FirstSlide => Link::FirstSlide,
                InteractionJump::LastSlide => Link::LastSlide,
                InteractionJump::LastSlideViewed => Link::LastSlideViewed,
                InteractionJump::EndShow => Link::EndShow,
                InteractionJump::None => return None,
            },
        };
        self.recorder.converted(Category::Hyperlinks, 1);
        Some((link, click.tooltip))
    }

    pub(super) fn report_lost_action(
        &mut self,
        action: &Interaction,
        resolved: bool,
        location: Location,
        owner: &str,
    ) -> Result<()> {
        if !matches!(
            action.action,
            InteractionAction::Hyperlink | InteractionAction::Jump | InteractionAction::CustomShow
        ) {
            return Ok(());
        }
        let trigger = match action.trigger {
            InteractionTrigger::Click if resolved => return Ok(()),
            InteractionTrigger::Click => "click",
            InteractionTrigger::MouseOver => "hover",
        };
        let address = self
            .hyperlinks
            .as_ref()
            .and_then(|links| action.hyperlink(links))
            .and_then(|d| d.location.as_deref().or(d.target.as_deref()))
            .unwrap_or_default();
        self.recorder.unmapped(
            Category::Hyperlinks,
            location,
            &format!(
                "{owner} {trigger} {} {:?} {address:?}",
                action.hyperlink_id, action.jump
            ),
        )
    }
}
