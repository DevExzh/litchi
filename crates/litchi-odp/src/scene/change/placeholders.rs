//! Presentation roles on inserted slides and speaker notes.
use super::{Planner, Result, escape_attribute};
use crate::scene::{parts::property_value, scan::root_prefixes};
use quick_xml::events::Event;

#[derive(Default)]
pub(super) struct Roles {
    // The master's references take precedence over conventional style names.
    references: Vec<(String, String, String)>,
    defined: std::collections::HashSet<String>,
    layouts: Option<crate::model::page_layout::Collection>,
    selected: [String; 3],
    geometry: [Option<[String; 4]>; 3],
    pub(super) pending: String,
}

const ROLES: [&str; 3] = ["title", "outline", "notes"];

impl Roles {
    fn read(xml: &str) -> Result<Self> {
        // The reader leaves a leading byte order mark out of its positions.
        let xml = xml.strip_prefix('\u{feff}').unwrap_or(xml);
        let mut roles = Self::default();
        let mut reader = quick_xml::Reader::from_str(xml);
        let mut prefixes = crate::scene::Prefixes::default();
        let mut master = None;
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader
                .read_event()
                .map_err(|e| super::invalid(e.to_string()))?;
            match event {
                Event::Start(ref tag) | Event::Empty(ref tag) => {
                    let local = tag.local_name();
                    if local.as_ref() == b"document-styles" {
                        prefixes = root_prefixes(tag)?;
                    }
                    let raw = &xml[start..reader.buffer_position() as usize];
                    let get = |prefix: Option<&str>, key| {
                        property_value(raw, prefix?, key).map(|s| s.into_owned())
                    };
                    let s = prefixes.style.as_deref();
                    let p = prefixes.presentation.as_deref();
                    match local.as_ref() {
                        b"master-page" if matches!(event, Event::Start(_)) => {
                            master = get(s, "name")
                        },
                        b"style" if get(s, "family").as_deref() == Some("presentation") => {
                            if let Some(name) = get(s, "name") {
                                roles.defined.insert(name);
                            }
                        },
                        b"frame" => {
                            if let Some(name) = &master
                                && let Some(class) = get(p, "class")
                                && let Some(style) = get(p, "style-name")
                            {
                                roles.references.push((name.clone(), class, style));
                            }
                        },
                        _ => {},
                    }
                },
                Event::End(tag) if tag.local_name().as_ref() == b"master-page" => master = None,
                Event::Eof => break,
                _ => {},
            }
        }
        roles.layouts = crate::model::page_layout::parse(xml).ok();
        Ok(roles)
    }

    fn style_name(&mut self, master: &str, role: &str, style: &str) -> String {
        let name = self
            .references
            .iter()
            .find(|(m, r, _)| m == master && r == role)
            .map_or_else(
                || {
                    let suffix = if role == "outline" { "outline1" } else { role };
                    format!("{master}-{suffix}")
                },
                |(_, _, name)| name.clone(),
            );
        if self.defined.insert(name.clone()) {
            let binding = if style == "style" {
                r#" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0""#
            } else {
                ""
            };
            self.pending.push_str(&format!(
                r#"<{style}:style{binding} {style}:name="{}" {style}:family="presentation"/>"#,
                escape_attribute(&name)
            ));
        }
        name
    }

    fn select(&mut self, master: &str, layout: Option<&str>, needed: [bool; 3], style: &str) {
        for (i, role) in ROLES.iter().enumerate() {
            if !needed[i] {
                continue;
            }
            self.selected[i] = self.style_name(master, role, style);
            self.geometry[i] = layout
                .and_then(|l| self.layouts.as_ref()?.get(l))
                .and_then(|l| l.placeholders.iter().find(|p| p.role.as_str() == *role))
                .map(|p| [p.x, p.y, p.width, p.height].map(|v| v.to_string()));
        }
    }

    pub(super) fn frame(&self, class: &str) -> (&str, Option<&[String; 4]>) {
        let i = ROLES
            .iter()
            .position(|role| *role == class)
            .expect("known presentation class");
        (&self.selected[i], self.geometry[i].as_ref())
    }
}

impl Planner<'_> {
    pub(super) fn prepare_roles(
        &mut self,
        master: &str,
        layout: Option<&str>,
        needed: [bool; 3],
    ) -> Result<()> {
        if self.roles.is_none() {
            let mut roles = Roles::default();
            if let Some(source) = self.source
                && source.has_file("styles.xml")?
            {
                let xml = source.get_file("styles.xml")?;
                if let Ok(text) = std::str::from_utf8(&xml) {
                    roles = Roles::read(text)?;
                }
            }
            for style in self.scene.automatic_styles(self.xml)?.as_slice() {
                if style.family() == "presentation" {
                    roles.defined.insert(style.name().to_owned());
                }
            }
            self.roles = Some(Box::new(roles));
        }
        let style = self.scene.prefixes.style.as_deref().unwrap_or("style");
        if let Some(roles) = &mut self.roles {
            roles.select(master, layout, needed, style);
        }
        Ok(())
    }
}

impl Planner<'_> {
    // Without a presentation style Impress paints a new text placeholder
    // like a generic filled drawing. Preserve any style the frame already has.
    pub(super) fn role_style(&mut self, page: usize, role: &str) -> Result<String> {
        let master = self.page(page)?.master_page().unwrap_or("Default");
        self.prepare_roles(master, None, [false; 3])?;
        let style = self.scene.prefixes.style.as_deref().unwrap_or("style");
        Ok(self
            .roles
            .as_mut()
            .expect("prepared roles")
            .style_name(master, role, style))
    }

    // Older decks can have a class but no presentation style. Activating
    // the placeholder only changes the frame whose text is being written.
    pub(super) fn activate_placeholder(&mut self, story: &super::StoryRef) -> Result<()> {
        let frame = self.object(&story.object)?;
        let Some(role) = frame
            .class()
            .and_then(|c| ROLES.iter().position(|r| *r == c))
        else {
            return Ok(());
        };
        let Some(p) = self.scene.prefixes.presentation.as_deref() else {
            return Ok(());
        };
        if property_value(&self.xml[frame.start_tag.clone()], p, "style-name").is_none() {
            let master = self
                .page(story.object.page)?
                .master_page
                .as_deref()
                .unwrap_or("Default");
            let mut need = [false; 3];
            need[role] = true;
            self.prepare_roles(master, None, need)?;
            if let Some(roles) = &self.roles {
                self.tag(
                    &frame.start_tag,
                    format!("{p}:style-name"),
                    Some(roles.selected[role].clone()),
                );
            }
        }
        if frame.placeholder() == Some(true) {
            self.tag(
                &frame.start_tag,
                format!("{p}:placeholder"),
                Some("false".into()),
            );
        }
        Ok(())
    }
}

impl crate::scene::Scene {
    /// Whether the presentation prefix is unambiguous throughout this part.
    #[must_use]
    pub fn can_edit_roles(&self, xml: &str) -> bool {
        let Some(prefix) = self.prefixes.presentation.as_deref() else {
            return false;
        };
        let mut reader = quick_xml::Reader::from_str(xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag)) => {
                    for (key, uri) in crate::scene::parts::raw_attributes(&tag) {
                        let Some(name) = key.strip_prefix(b"xmlns:") else {
                            continue;
                        };
                        let presentation =
                            uri == litchi_odf_common::namespace::PRESENTATIONNS.as_bytes();
                        // Standalone layout definitions declare their own
                        // prefixes even in flat documents using an alias.
                        if name == prefix.as_bytes() {
                            if !presentation {
                                return false;
                            }
                        } else if presentation
                            && tag.local_name().as_ref() != b"presentation-page-layout"
                        {
                            return false;
                        }
                    }
                },
                Ok(Event::Eof) => return true,
                Err(_) => return false,
                _ => {},
            }
        }
    }
}
