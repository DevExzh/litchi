//! Direct drawing-page overrides. A shared style is copied before editing it.
use super::{Change, Planner, Result, formatting::GraphicEdit, invalid};
use crate::scene::styles::push_property;
use crate::scene::{AutomaticStyle, AutomaticStyles, Page, Scene, parts::property_value};
use litchi_core::RGBColor;
use litchi_odf_common::{datatype::Duration, value::parse_color};
use std::collections::HashMap;

const FAMILY: &str = "drawing-page";
const PROPS: &str = "drawing-page-properties";

/// Direct settings on a slide. Omitted fields leave the corresponding property untouched.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct PageSettings {
    /// Whether the slide is hidden during a show.
    pub hidden: Option<bool>,
    /// A solid fill, or an explicit request to inherit the master background.
    pub background: Option<Option<RGBColor>>,
    /// Transition preset, including `none` for no effect.
    pub transition: Option<String>,
    /// Delay in milliseconds before automatic advance.
    pub advance_time: Option<u32>,
    /// Advance manually instead of after a delay.
    pub advance_click: Option<bool>,
}

mod transition;

impl Scene {
    /// Whether a page can accept an explicit override in these namespaces.
    #[must_use]
    pub fn can_edit_page_style(
        &self,
        styles: &AutomaticStyles,
        page: &Page,
        settings: &PageSettings,
    ) -> bool {
        let p = &self.prefixes;
        p.style.is_some()
            && p.draw.is_some()
            && (p.presentation.is_some()
                || (settings.hidden.is_none()
                    && settings.transition.is_none()
                    && settings.advance_time.is_none()
                    && settings.advance_click.is_none()))
            && (p.smil.is_some()
                || settings
                    .transition
                    .as_deref()
                    .is_none_or(|effect| effect == "none"))
            && page
                .style_name()
                .and_then(|n| styles.get(FAMILY, n))
                .is_none_or(|s| styles.tags.check(s.range.start, s.range.end).is_ok())
    }

    /// The direct settings of a page, without resolving its master.
    #[must_use]
    pub fn page_settings(&self, xml: &str, styles: &AutomaticStyles, page: &Page) -> PageSettings {
        self.settings_and_master(xml, styles, page).0
    }

    fn settings_and_master(
        &self,
        xml: &str,
        styles: &AutomaticStyles,
        page: &Page,
    ) -> (PageSettings, bool) {
        let tag = page
            .style_name()
            .and_then(|name| styles.get(FAMILY, name))
            .and_then(|style| {
                style.projected.as_deref().or_else(|| {
                    xml.get(self.properties_tag(
                        xml,
                        style.start_tag.end..style.range.end,
                        PROPS,
                    )?)
                })
            })
            .unwrap_or_default();
        let p = &self.prefixes;
        let get = |prefix: &Option<String>, local| property_value(tag, prefix.as_deref()?, local);
        let presentation = |key| get(&p.presentation, key);
        let auto = presentation("transition-type").as_deref() == Some("automatic");
        let effect = get(&p.smil, "type");
        let transition = match effect.as_deref() {
            None => match presentation("transition-style").as_deref() {
                None | Some("none") => Some("none"),
                Some("dissolve") => Some("dissolve"),
                _ => None,
            },
            Some(kind) => transition::preset(
                kind,
                get(&p.smil, "subtype").as_deref(),
                get(&p.smil, "direction").as_deref(),
            ),
        };
        let fill = get(&p.draw, "fill");
        let color = get(&p.draw, "fill-color");
        let opacity = get(&p.draw, "opacity");
        // A disabled or translucent fill cannot be described by an opaque
        // RGB value. Impress also paints a lone fill-color as a solid fill.
        // PowerPoint writes false for an explicit page fill. This flag
        // controls the master background, not the page's own colour.
        let master = !matches!(
            presentation("background-visible").as_deref(),
            Some("false" | "0")
        );
        let background = if get(&p.draw, "opacity-name").is_some()
            || opacity.as_deref().is_some_and(|v| {
                v.strip_suffix('%').and_then(|n| n.parse::<f64>().ok()) != Some(100.)
            }) {
            None
        } else {
            match (fill.as_deref(), color.as_deref()) {
                (Some("none"), _) => Some(None),
                (None, None) if opacity.is_none() => Some(None),
                (None | Some("solid"), Some(value)) => parse_color(value).ok().map(Some),
                _ => None,
            }
        };
        (
            PageSettings {
                hidden: Some(presentation("visibility").as_deref() == Some("hidden")),
                background,
                transition: transition.map(str::to_owned),
                advance_click: Some(!auto),
                advance_time: if auto {
                    presentation("duration").map_or(Some(0), |v| {
                        u32::try_from(Duration::decode(&v).ok()?.as_millis()).ok()
                    })
                } else {
                    Some(0)
                },
            },
            master,
        )
    }
}

impl Planner<'_> {
    fn page_overrides(
        &self,
        new: &PageSettings,
        old: PageSettings,
        master: bool,
    ) -> Result<Vec<(String, Option<String>)>> {
        let prefixes = &self.scene.prefixes;
        let mut out = Vec::new();
        if let Some(fill) = new.background.filter(|fill| {
            new.background != old.background
                || master == fill.is_some() && self.scene.prefixes.presentation.is_some()
        }) {
            let draw = self.prefix(prefixes.draw.as_ref(), "drawing")?;
            if let Some(p) = &prefixes.presentation {
                push_property(
                    &mut out,
                    p,
                    "background-visible",
                    Some(if fill.is_some() { "false" } else { "true" }),
                );
            }
            push_property(&mut out, draw, "opacity", None);
            push_property(&mut out, draw, "opacity-name", None);
            push_property(&mut out, draw, "fill", fill.map(|_| "solid"));
            push_property(
                &mut out,
                draw,
                "fill-color",
                fill.map(|rgb| rgb.to_hex_string()).as_deref(),
            );
        }
        let mut set = |key: &str, value: Option<&str>| -> Result<()> {
            let prefix = self.prefix(prefixes.presentation.as_ref(), "presentation")?;
            push_property(&mut out, prefix, key, value);
            Ok(())
        };
        if let Some(hidden) = new.hidden.filter(|_| new.hidden != old.hidden) {
            set(
                "visibility",
                Some(if hidden { "hidden" } else { "visible" }),
            )?;
        }
        // ODF has one advance mode. Compare both inputs to the same snapshot
        // before deciding whether a change of mode needs a new duration.
        let time = new.advance_time;
        if new.advance_click == Some(true) && time.is_some_and(|ms| ms > 0) {
            return Err(invalid("a timed ODP slide cannot also use manual advance"));
        }
        if time.is_some() && time != old.advance_time
            || new.advance_click.is_some() && new.advance_click != old.advance_click
        {
            let manual = new.advance_click.unwrap_or(time == Some(0));
            set(
                "transition-type",
                Some(if manual { "manual" } else { "automatic" }),
            )?;
            let ms = time.unwrap_or_default();
            set(
                "duration",
                (!manual)
                    .then(|| format!("PT{}.{:03}S", ms / 1000, ms % 1000))
                    .as_deref(),
            )?;
        }
        if let Some(name) = &new.transition
            && new.transition != old.transition
        {
            let (kind, subtype, reverse) = transition::effect(name).map_err(invalid)?;
            set("transition-style", None)?;
            if !kind.is_empty() || prefixes.smil.is_some() {
                let smil = self.prefix(prefixes.smil.as_ref(), "smil")?;
                for (key, value) in [
                    ("type", kind),
                    ("subtype", subtype),
                    ("direction", if reverse { "reverse" } else { "" }),
                    ("fadeColor", ""),
                ] {
                    push_property(&mut out, smil, key, (!value.is_empty()).then_some(value));
                }
            }
        }
        Ok(out)
    }
}

type Edit<'a> = (
    &'a Page,
    Option<&'a AutomaticStyle>,
    Vec<(String, Option<String>)>,
);

#[derive(Default)]
pub(super) struct Pages<'a> {
    edits: Vec<Edit<'a>>,
}

impl<'a> Pages<'a> {
    pub(super) fn plan(
        planner: &Planner<'a>,
        styles: &'a AutomaticStyles,
        owners: &mut HashMap<&'a str, GraphicEdit<'a>>,
        unchanged: &mut Vec<usize>,
    ) -> Result<Self> {
        let mut pages = Self::default();
        for change in &planner.drawings {
            if let Change::SetPageSettings { page, settings } = change {
                let index = *page;
                let page = planner.page(index)?;
                let (old, master) = planner.scene.settings_and_master(planner.xml, styles, page);
                let changes = planner.page_overrides(settings, old, master)?;
                if changes.is_empty() {
                    unchanged.push(index);
                    continue;
                }
                let base = page.style_name().and_then(|n| styles.get(FAMILY, n));
                if let Some(base) = base {
                    owners.entry(base.name()).or_default();
                }
                pages.edits.push((page, base, changes));
            }
        }
        Ok(pages)
    }

    pub(super) fn apply(
        self,
        planner: &mut Planner<'_>,
        styles: &AutomaticStyles,
        definitions: &mut String,
        used: Vec<usize>,
        owners: &mut HashMap<&str, GraphicEdit<'_>>,
    ) -> Result<()> {
        if self.edits.is_empty() {
            return Ok(());
        }
        let style = planner.prefix(planner.scene.prefixes.style.as_ref(), "style")?;
        let draw = planner.prefix(planner.scene.prefixes.draw.as_ref(), "drawing")?;
        // At most one reservation per style, prior reference or new
        // page. Larger suffixes cannot be reached by this batch.
        let count = styles.as_slice().len();
        let mut reserved = vec![false; count + used.len() + self.edits.len()];
        for number in used.into_iter().chain(
            styles
                .as_slice()
                .iter()
                .filter_map(|s| s.name().strip_prefix('G')?.parse().ok()),
        ) {
            if number > count
                && let Some(slot) = reserved.get_mut(number - count - 1)
            {
                *slot = true;
            }
        }
        let mut next = 0;
        for (page, base, changes) in self.edits {
            if let Some(base) = base
                && let Some(owner) = owners.get_mut(base.name())
            {
                if owner.references == 1 {
                    planner.edit_properties(base, style, PROPS, changes)?;
                    continue;
                }
                owner.references = owner.references.saturating_sub(1);
            }
            while reserved[next] {
                next += 1;
            }
            next += 1;
            let name = format!("G{}", count + next);
            definitions.push_str(&planner.derive_style(
                base,
                FAMILY,
                page.style_name(),
                &name,
                &changes,
                style,
            )?);
            planner.tag(&page.start_tag, format!("{draw}:style-name"), Some(name));
        }
        Ok(())
    }
}

/// Optional content placed on a newly inserted slide.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct SlideContent {
    /// Named presentation page layout. An empty name requests a blank layout.
    pub layout: Option<String>,
    /// Text of the title placeholder.
    pub title: Option<String>,
    /// Text of the outline placeholder.
    pub text: Option<String>,
    /// Text of the speaker notes frame.
    pub notes: Option<String>,
}

impl Planner<'_> {
    pub(super) fn slide_body(
        &self,
        out: &mut String,
        content: &SlideContent,
        draw: &str,
    ) -> Result<()> {
        out.push('>');
        if let Some(title) = &content.title {
            out.push_str(&self.placeholder("title", title, ["1cm", "1cm", "22cm", "3cm"])?);
        }
        if let Some(body) = &content.text {
            out.push_str(&self.placeholder("outline", body, ["1cm", "5cm", "22cm", "12cm"])?);
        }
        if let Some(notes) = &content.notes {
            let p = self.presentation_prefix();
            let frame = self.placeholder("notes", notes, ["1cm", "12cm", "16cm", "10cm"])?;
            out.push_str(&format!("<{p}:notes>{frame}</{p}:notes>"));
        }
        out.push_str(&format!("</{draw}:page>"));
        Ok(())
    }
}
