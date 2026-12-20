//! Presentation-level canvas, privacy, printing and slideshow settings.
use std::sync::Arc;

use litchi_pptx::opened::PresentationSettings;
use litchi_pptx::presentation_properties::SlideSizeType;

use super::spec::{RootKey, SETTINGS};
use super::structure::bound;
use super::write::{Commit, Proof, native_snapshot_budget, opened_edit_options};
use super::{Editable, Pptx};
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Props, Result};

// OfficeCLI's SlideSizeDefaults in EMUs and ECMA-376 §19.2.1.39 type tokens.
// A preset changes the canvas only. Existing shape transforms stay intact.
const PRESETS: &[(&str, SlideSizeType, i64, i64)] = &[
    (
        "widescreen",
        SlideSizeType::Screen16x9,
        12_192_000,
        6_858_000,
    ),
    ("standard", SlideSizeType::Screen4x3, 9_144_000, 6_858_000),
    ("16:10", SlideSizeType::Screen16x10, 12_192_000, 7_620_000),
    ("a4", SlideSizeType::A4, 10_692_000, 7_560_000),
    ("a3", SlideSizeType::A3, 15_120_000, 10_692_000),
    ("letter", SlideSizeType::Letter, 10_058_400, 7_772_400),
    ("b4", SlideSizeType::B4Iso, 11_430_000, 8_574_000),
    ("b5", SlideSizeType::B5Iso, 8_208_000, 5_760_000),
    ("35mm", SlideSizeType::Film35mm, 10_287_000, 6_858_000),
    ("overhead", SlideSizeType::Overhead, 9_144_000, 6_858_000),
    ("banner", SlideSizeType::Banner, 7_315_200, 914_400),
    ("ledger", SlideSizeType::Ledger, 12_192_000, 9_144_000),
];

// JIS paper sizes and hagakiCard have no OfficeCLI preset. Report custom
// for those explicit types. Only an absent type calls for ratio inference.
pub(super) fn preset(kind: SlideSizeType) -> &'static str {
    PRESETS
        .iter()
        .find(|p| p.1 == kind)
        .map_or("custom", |p| p.0)
}

impl Pptx {
    pub(super) fn try_set_settings(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        if !crate::format::metadata::is_root(target)
            || !props
                .iter()
                .any(|(k, _)| SETTINGS.lookup(k.as_str()).is_some())
        {
            return Ok(None);
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let mut rest = Props::new();
        let mut s = PresentationSettings::default();
        let mut size = None;
        for (key, value) in props.iter() {
            let Some((_, entry)) = SETTINGS.lookup(key.as_str()) else {
                rest.push(key.reborrow(), value.reborrow());
                continue;
            };
            entry.prepare(Operation::Set, value, |key, v| {
                use RootKey::*;
                match (key, v) {
                    (SlideWidth, Some(Scalar::Length(n))) => s.width = Some(n.emu()),
                    (SlideHeight, Some(Scalar::Length(n))) => s.height = Some(n.emu()),
                    (SlideSize, Some(Scalar::Token(t))) => size = Some(t),
                    (FirstSlideNum, Some(Scalar::Int(n))) => s.first_slide_number = Some(n as u32),
                    (PrintWhat, Some(Scalar::Token(t))) => {
                        s.print_output = litchi_pptx::PrintOutput::from_xml_token(t)
                    },
                    (PrintColor, Some(Scalar::Token(t))) => {
                        s.color_mode = litchi_pptx::PrintColorMode::from_xml_token(t)
                    },
                    (CompatMode, Some(Scalar::Bool(v))) => s.compatibility_mode = Some(v),
                    (Rtl, Some(Scalar::Bool(v))) => s.right_to_left = Some(v),
                    (RemovePersonalInfo, Some(Scalar::Bool(v))) => {
                        s.remove_personal_info_on_save = Some(v)
                    },
                    (FrameSlides, Some(Scalar::Bool(v))) => s.frame_slides = Some(v),
                    (HiddenSlides, Some(Scalar::Bool(v))) => s.hidden_slides = Some(v),
                    (ScaleToFitPaper, Some(Scalar::Bool(v))) => s.scale_to_fit_paper = Some(v),
                    (ShowLoop, Some(Scalar::Bool(v))) => s.loop_show = Some(v),
                    (Narration, Some(Scalar::Bool(v))) => s.show_narration = Some(v),
                    (Animation, Some(Scalar::Bool(v))) => s.show_animation = Some(v),
                    (UseTimings, Some(Scalar::Bool(v))) => s.use_timings = Some(v),
                    _ => unreachable!("presentation setting matches its registered type"),
                }
                Ok(())
            })?;
        }
        if let Some(token) = size.filter(|t| *t != "custom") {
            let &(_, kind, w, h) = PRESETS
                .iter()
                .find(|p| p.0 == token)
                .expect("registered slide preset");
            s.slide_type = Some(kind);
            s.width = Some(w);
            s.height = Some(h);
        } else if size.is_some() || s.width.is_some() || s.height.is_some() {
            s.slide_type = Some(SlideSizeType::Custom);
        }
        let first = self.try_set_metadata(target, &rest, limits)?;
        let file = first.as_ref().map_or(self, |c| &c.after);
        let source = file.editable_owner_for_write()?;
        let base = file.metadata_owner(&source)?;
        let mut edit = base.edit_with_options(opened_edit_options(
            native_snapshot_budget(limits)
                .saturating_sub(first.as_ref().map_or(0, Commit::snapshot_bytes)),
        ))?;
        edit.set_presentation_settings(&s)?;
        let (target, patch) = edit.commit()?.into_parts();
        let target = Arc::new(target);
        let after = if patch.is_noop() {
            file.clone()
        } else {
            file.adopt_eager(Arc::clone(&target))
        };
        let proof = Proof::Eager(patch);
        let (source, proof) = match first {
            Some(first) => (
                first.source,
                Proof::Combined(vec![first.proof, proof].into_boxed_slice()),
            ),
            None => (source, proof),
        };
        Ok(Some(Commit::new(
            after,
            source,
            Editable::Eager(target),
            proof,
            props.len(),
        )))
    }
}
