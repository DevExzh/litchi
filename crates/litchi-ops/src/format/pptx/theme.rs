//! The presentation theme.
//!
//! `/theme` reads the theme the presentation's colors and fonts come from
//! (the presentation part's own theme, else the first slide master's, as
//! OfficeCLI's `GetThemePart`): the color scheme's twelve slots, the major
//! (`headingFont`) and minor (`bodyFont`) Latin, East Asian and complex
//! script typefaces, and the color scheme's `name`. `set` replaces scheme
//! colors (opaque RGB), typefaces and the scheme name; the theme part keeps
//! every other byte. `add` and `remove` are not offered (OfficeCLI neither).
//!
//! Source owners are promoted to an eager package for a theme write, as for
//! charts and SmartArt: the source-backed edit stages slide parts only.

use std::borrow::Cow;
use std::sync::Arc;

use litchi_drawingml::color::Rgb;
use litchi_drawingml::theme::{Color, Face, FontSet, Palette, Slot, Theme};

use super::spec::{THEME_WRITE_TABLE, ThemeKey};
use super::structure::{bound, error};
use super::write::{Commit, Proof};
use super::{Pptx, PptxOwner};
use crate::node::Value;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, Props, Result};

/// The theme a node shows.
#[derive(Clone)]
pub(super) struct ThemeItem {
    pub(super) theme: Arc<Theme>,
}

impl Pptx {
    /// The presentation theme, or `None` when the deck has none.
    pub(super) fn presentation_theme(&self) -> Result<Option<&Arc<Theme>>> {
        self.finish(|| {
            self.check_owner()?;
            let cached = match self.0.theme.get() {
                Some(value) => value,
                None => {
                    let result = match &self.0.owner {
                        PptxOwner::Source(presentation) => presentation.theme(),
                        PptxOwner::Eager(package) => package.theme(),
                    };
                    // The theme payload is immutable. Keep parse errors for
                    // direct theme queries, but let transient failures retry.
                    let value = match result.map_err(crate::Error::from) {
                        Ok(theme) => Ok(theme.map(Arc::new)),
                        Err(e) if matches!(e.code(), Code::InvalidValue | Code::CorruptFile) => {
                            Err(e)
                        },
                        Err(e) => return Err(e),
                    };
                    self.0.theme.get_or_init(|| value)
                },
            };
            cached.as_ref().map(Option::as_ref).map_err(Clone::clone)
        })
    }
}

const fn slot(key: ThemeKey) -> Option<Slot> {
    Some(match key {
        ThemeKey::Dark1 => Slot::Dark1,
        ThemeKey::Light1 => Slot::Light1,
        ThemeKey::Dark2 => Slot::Dark2,
        ThemeKey::Light2 => Slot::Light2,
        ThemeKey::Accent1 => Slot::Accent1,
        ThemeKey::Accent2 => Slot::Accent2,
        ThemeKey::Accent3 => Slot::Accent3,
        ThemeKey::Accent4 => Slot::Accent4,
        ThemeKey::Accent5 => Slot::Accent5,
        ThemeKey::Accent6 => Slot::Accent6,
        ThemeKey::Hyperlink => Slot::Hyperlink,
        ThemeKey::FollowedHyperlink => Slot::FollowedHyperlink,
        _ => return None,
    })
}

/// A typeface key's face (`true`: major) and script.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Writing {
    Latin,
    EastAsian,
    ComplexScript,
}

const fn typeface(key: ThemeKey) -> Option<(bool, Writing)> {
    Some(match key {
        ThemeKey::HeadingFont => (true, Writing::Latin),
        ThemeKey::BodyFont => (false, Writing::Latin),
        ThemeKey::HeadingFontEastAsian => (true, Writing::EastAsian),
        ThemeKey::BodyFontEastAsian => (false, Writing::EastAsian),
        ThemeKey::HeadingFontComplexScript => (true, Writing::ComplexScript),
        ThemeKey::BodyFontComplexScript => (false, Writing::ComplexScript),
        _ => return None,
    })
}

fn face_text(face: &Face, script: Writing) -> &str {
    match script {
        Writing::Latin => &face.latin,
        Writing::EastAsian => &face.east_asian,
        Writing::ComplexScript => &face.complex_script,
    }
}

fn typed_rgb(value: &Rgb) -> crate::value::Color {
    crate::value::Color::rgb(value.red(), value.green(), value.blue())
}

fn reported_rgb(color: &Color) -> Option<&Rgb> {
    match color {
        Color::Rgb(rgb) => Some(rgb),
        Color::System { last, .. } | Color::UnknownSystem { last, .. } => last.as_ref(),
    }
}

/// The value of the theme property at `index` (OfficeCLI's readback: a
/// system color reads as its last computed RGB; empty typefaces are not
/// reported).
pub(super) fn value(theme: &Theme, index: usize) -> Option<Value<'_>> {
    let key = ThemeKey::at(index)?;
    if let Some(slot) = slot(key) {
        return reported_rgb(theme.colors.color(slot)?)
            .map(typed_rgb)
            .map(Value::Color);
    }
    if let Some((major, script)) = typeface(key) {
        let face = if major {
            theme.fonts.major()
        } else {
            theme.fonts.minor()
        };
        let text = face_text(face, script);
        return (!text.is_empty()).then_some(Value::Text(Cow::Borrowed(text)));
    }
    let name = theme.colors.name();
    (!name.is_empty()).then_some(Value::Text(Cow::Borrowed(name)))
}

/// The palette with `name` and the slots of `palette`, changed by `colors`.
fn palette(source: &Palette, name: Option<&str>, colors: &[(Slot, Color)]) -> Palette {
    let mut out = Palette::new(name.unwrap_or(source.name()));
    for slot in Slot::ALL {
        let color = colors
            .iter()
            .find(|(at, _)| *at == slot)
            .map(|(_, color)| color)
            .or_else(|| source.color(slot));
        if let Some(color) = color {
            out = out.with(slot, color.clone());
        }
    }
    out
}

fn rgb_hex(color: &crate::value::Color) -> Result<String> {
    match color.base() {
        crate::value::Base::Rgb(value) if value.alpha() == 255 && color.transforms().is_empty() => {
            Ok(format!(
                "{:02X}{:02X}{:02X}",
                value.red(),
                value.green(),
                value.blue()
            ))
        },
        _ => Err(error(
            Code::InvalidValue,
            "a theme color must be an opaque RGB color",
        )
        .with_suggestion("use a hex color such as 4472C4")),
    }
}

fn leaf_error(error: impl std::fmt::Display) -> crate::Error {
    crate::Error::new(Code::InvalidValue, error.to_string())
        .with_format(litchi_core::FileFormat::Pptx)
}

impl Pptx {
    /// Project the root theme vocabulary onto the same native theme transaction.
    pub(super) fn try_set_root_theme(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        total: &SemanticLimits,
        request: &super::write::request::Request,
    ) -> Result<Option<Commit>> {
        let limits = &request.limits(super::write::request::Owner::Theme, total);
        if !crate::format::metadata::is_root(target) {
            return Ok(None);
        }
        let mut theme = Props::new();
        let mut first_key = None;
        let mut rest = Props::new();
        for (key, value) in props.iter() {
            if let Some((_, slot)) = super::spec::ROOT_THEME
                .iter()
                .find(|(name, _)| name.eq_ignore_ascii_case(key.as_str()))
            {
                first_key.get_or_insert(key.as_str());
                theme.push(
                    crate::Key::wire(super::spec::THEME_PROPS[*slot as usize].name),
                    value.reborrow(),
                );
            } else {
                rest.push(key.reborrow(), value.reborrow());
            }
        }
        if theme.is_empty() {
            return Ok(None);
        }
        let first = if rest.is_empty() {
            None
        } else {
            Some(self.set_admitted(target.clone(), rest, total, request)?)
        };
        let file = first.as_ref().map_or(self, |c| &c.after);
        let remaining = limits.with_snapshot_budget(
            limits
                .max_snapshot_bytes()
                .saturating_sub(first.as_ref().map_or(0, Commit::snapshot_bytes)),
        );
        let theme_path = TargetArg::parse("/theme")?;
        let next = file
            .try_set_theme(&theme_path, &theme, &remaining)
            .map_err(|err| match first_key {
                Some(key) if err.code() == Code::UnsupportedProperty => {
                    err.with_property_wire(key.to_owned())
                },
                _ => err,
            })?
            .ok_or_else(|| error(Code::PathNotFound, "the presentation has no theme"))?;
        Ok(Some(match first {
            Some(first) => Commit::new(
                next.after,
                first.source,
                next.target,
                Proof::Combined(vec![first.proof, next.proof].into_boxed_slice()),
                first.operations.saturating_add(next.operations),
            ),
            None => next,
        }))
    }

    /// A `set` on `/theme`; `None` for other targets.
    pub(super) fn try_set_theme(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let steps = path.path().steps();
        if steps.len() != 1 || !steps[0].name().eq_ignore_ascii_case("theme") {
            return Ok(None);
        }
        if !steps[0].predicates().is_empty() {
            crate::path::resolve::get(&super::Nav::new(self), path)?;
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let mut colors: Vec<(Slot, Color)> = Vec::new();
        let mut faces: Vec<(bool, Writing, String)> = Vec::new();
        let mut name = None;
        let mut staged = 0_usize;
        let mut seen = 0_u32;
        for (key, scalar) in props.iter() {
            let (index, entry) = THEME_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let bit = 1_u32 << index;
            if seen & bit != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a theme property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            seen |= bit;
            entry.prepare(Operation::Set, scalar, |key, value| {
                if let Some(Scalar::Text(text)) = value {
                    staged = staged.saturating_add(text.len());
                    bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                    super::write::validate_text(text)?;
                }
                if let Some(slot) = slot(key) {
                    let Some(Scalar::Color(color)) = value else {
                        unreachable!("theme color coercion")
                    };
                    let hex = rgb_hex(&color)?;
                    let next = Color::rgb(&hex).map_err(leaf_error)?;
                    colors.push((slot, next));
                } else if let Some((major, script)) = typeface(key) {
                    let text = match value {
                        Some(Scalar::Text(text)) => text,
                        _ => "",
                    };
                    // OfficeCLI: `none` and `default` clear a typeface.
                    let text = if text.eq_ignore_ascii_case("none")
                        || text.eq_ignore_ascii_case("default")
                    {
                        ""
                    } else {
                        text
                    };
                    faces.push((major, script, text.to_owned()));
                } else if let Some(Scalar::Text(text)) = value {
                    name = Some(text.to_owned());
                }
                Ok(())
            })?;
        }
        let source = self.editable_owner_for_write()?;
        let mut native = self.native_edit(&source, limits)?;
        let theme = native
            .theme_for_update()
            .map_err(|err| match (err, props.iter().next()) {
                (litchi_pptx::Error::Relationship(reason), Some((key, _))) => {
                    crate::Error::new(Code::UnsupportedProperty, reason)
                        .with_format(litchi_core::FileFormat::Pptx)
                        .with_property_wire(key.as_str().to_owned())
                },
                (err, _) => err.into(),
            })?
            .ok_or_else(|| error(Code::PathNotFound, "the presentation has no theme"))?;
        colors.retain(|(slot, next)| {
            theme.colors.color(*slot).and_then(reported_rgb) != reported_rgb(next)
        });
        if !colors.is_empty() || name.is_some() {
            let next = palette(&theme.colors, name.as_deref(), &colors);
            native
                .set_theme_colors(&next)
                .map_err(|error| match error {
                    litchi_pptx::Error::Drawing(error) => leaf_error(error),
                    error => crate::Error::from(error),
                })?;
        }
        if !faces.is_empty() {
            let mut major = theme.fonts.major().clone();
            let mut minor = theme.fonts.minor().clone();
            for (is_major, script, text) in faces {
                let face = if is_major { &mut major } else { &mut minor };
                match script {
                    Writing::Latin => face.latin = text,
                    Writing::EastAsian => face.east_asian = text,
                    Writing::ComplexScript => face.complex_script = text,
                }
            }
            let fonts = FontSet::new(theme.fonts.name(), major, minor);
            native
                .set_theme_fonts(&fonts)
                .map_err(|error| match error {
                    litchi_pptx::Error::Drawing(error) => leaf_error(error),
                    error => crate::Error::from(error),
                })?;
        }
        Ok(Some(self.commit_native(source, native)?))
    }
}
