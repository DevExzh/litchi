//! Slide advance controls share the direct transition with the visual effect.
use super::spec::SlideProperty;
use crate::value::Scalar;
use litchi_pptx::transition::{Kind, Ms, Transition};

#[derive(Default)]
pub(super) struct Advance {
    after: Option<Option<Ms>>,
    click: Option<bool>,
}

impl Advance {
    pub(super) fn assign(&mut self, property: SlideProperty, value: Option<Scalar<'_>>) {
        match (property, value) {
            (SlideProperty::AdvanceClick, Some(Scalar::Bool(click))) => self.click = Some(click),
            (SlideProperty::AdvanceTime, Some(Scalar::Int(ms))) => {
                self.after = Some(Some(
                    Ms::new(ms as u32).expect("registry bounds milliseconds"),
                ))
            },
            (SlideProperty::AdvanceTime, None) => self.after = Some(None),
            _ => unreachable!("slide timing coercion"),
        }
    }

    pub(super) fn assigned(&self) -> bool {
        self.after.is_some() || self.click.is_some()
    }

    /// A direct effect replacement retains the native transition refusal.
    /// For timing alone, warning mode can leave the whole effect untouched.
    pub(super) fn edit_error(&self, source: litchi_pptx::Error, replacing: bool) -> crate::Error {
        if !replacing
            && let Some(r) = source.refusal()
            && r.kind() == litchi_core::edit::RefusalKind::UnsupportedContent
        {
            let key = if self.after.is_some() {
                "advanceTime"
            } else {
                "advanceClick"
            };
            return super::structure::error(crate::Code::UnsupportedProperty, r.reason())
                .with_property_wire(key);
        }
        super::write::native_error(source)
    }

    pub(super) fn apply(&self, current: Option<Transition>) -> Option<Transition> {
        if current.is_none() && self.after.flatten().is_none() && self.click.is_none() {
            return None;
        }
        let mut value = current.unwrap_or_else(|| Transition::new(Kind::None));
        if let Some(click) = self.click {
            value.set_click(click);
        }
        if let Some(after) = self.after {
            value.set_after(after);
        }
        Some(value.with_shared_advance())
    }
}
