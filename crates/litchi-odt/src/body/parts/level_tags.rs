//! The original tags used for editing one indexed list level.

use super::{ListLevel, Ns, Prefixes, StylePart, xml};
use std::borrow::Cow;

impl<'a> super::PartsView<'a> {
    pub(in crate::body) fn label_faces(self, part: StylePart) -> &'a xml::Faces {
        self.parts.label_faces[usize::from(part == StylePart::Common)].get_or_init(|| {
            let (source, p) = match part {
                StylePart::Common => (self.body.styles, &self.parts.style_prefixes),
                StylePart::Automatic => (self.body.content, self.body.prefixes()),
            };
            let mut faces = xml::Faces::new();
            let _ = xml::style_container(
                source,
                p,
                "font-face-decls",
                xml::AFTER_FONTS,
                Some(&mut faces),
            );
            faces
        })
    }
}

impl crate::body::Body<'_> {
    /// Whether a new common label style can be inserted.
    #[doc(hidden)]
    #[must_use]
    pub fn has_label_styles(self) -> bool {
        self.tree.common_insert.is_some()
    }
}

impl<'a> ListLevel<'a> {
    pub(in crate::body) fn tags(self) -> (&'a str, &'a Prefixes, StylePart, [&'a str; 5]) {
        let (xml, p) = self.style.source();
        let level = self.data();
        let mut tags = ["", "", "", "", ""];
        tags[0] = &xml[level.span.tag()];
        for (i, range) in [&level.properties, &level.alignment, &level.text]
            .into_iter()
            .enumerate()
        {
            if let Some(r) = range {
                tags[i + 1] = &xml[r.start as usize..r.end as usize];
            }
        }
        tags[4] = &xml[level.span.close_start as usize..level.span.end as usize];
        (xml, p, self.style.storage(), tags)
    }

    /// Whether an explicit label template would override the standard label.
    #[doc(hidden)]
    #[must_use]
    pub fn conflicting_template(self, label: &str) -> bool {
        let Some(template) = self
            .own(Ns::Loext, "num-list-format")
            .or_else(|| self.own(Ns::Style, "num-list-format"))
        else {
            return false;
        };
        // A bullet uses the same placeholder as a number in the template.
        if self.kind() == super::ListLevelKind::Bullet {
            return template != label
                && template
                    != format!(
                        "{}%{}%{}",
                        self.prefix().unwrap_or_default(),
                        self.level(),
                        self.suffix().unwrap_or_default()
                    );
        }
        // LibreOffice uses %1% where Word uses %1.
        let mut tail = label;
        for chunk in template.split_inclusive('%') {
            if let Some(digits) = chunk.strip_suffix('%')
                && !digits.is_empty()
                && digits.bytes().all(|b| b.is_ascii_digit())
                && let Some(after) = tail.strip_prefix(digits)
            {
                tail = after;
            } else if let Some(after) = tail.strip_prefix(chunk) {
                tail = after;
            } else {
                return true;
            }
        }
        !tail.is_empty()
    }

    /// Whether a level can carry label character properties.
    #[doc(hidden)]
    #[must_use]
    pub fn has_label_format(self) -> bool {
        self.data().text.is_some() || self.style_name().is_some() || self.font().is_some()
    }

    /// The referenced character style in this declaration's scope.
    #[doc(hidden)]
    #[must_use]
    pub fn character_style(self) -> Option<crate::body::Style<'a>> {
        let body = if self.style.master() {
            self.style.view.stories()?
        } else {
            self.style.view.body
        };
        let name = self.style_name()?;
        match self.style.part() {
            StylePart::Automatic => body.style_in_family(&name, "text"),
            StylePart::Common => body.common_style_in("text", &name),
        }
    }

    pub(super) fn resolve_font(self, name: Cow<'a, str>, part: StylePart) -> Cow<'a, str> {
        self.style
            .view
            .label_faces(part)
            .get(&*name)
            .filter(|f| !f.is_empty())
            .map_or(name, |font| Cow::Borrowed(font))
    }

    /// Resolved face of the label's character style.
    #[doc(hidden)]
    #[must_use]
    pub fn character_font(self) -> Option<Cow<'a, str>> {
        let style = self.character_style()?;
        let (id, family) = style.resolved_properties().1.label_fonts();
        id.map(|name| self.resolve_font(Cow::Borrowed(name), style.part()))
            .or_else(|| family.map(Cow::Borrowed))
    }

    /// Whether another script or font declaration could override a label edit.
    #[doc(hidden)]
    #[must_use]
    pub fn conflicting_character(self, update: &crate::body::TextPropertyUpdate) -> bool {
        let (_, p, part, [_, _, _, text, _]) = self.tags();
        let conflicts = |properties: &crate::body::TextProperties<'_>, part| {
            let Some(font) = &update.font else {
                return properties.has_conflicting_attributes(update);
            };
            let (id, family) = properties.label_fonts();
            family.is_some_and(|v| v != font)
                || id.is_some_and(|id| {
                    self.style
                        .view
                        .label_faces(part)
                        .get(id)
                        .map_or(id, String::as_str)
                        != font
                })
        };
        (!text.is_empty() && conflicts(&crate::body::TextProperties::read(text, p), part))
            || self
                .character_style()
                .is_some_and(|s| conflicts(s.resolved_properties().1, s.part()))
    }

    /// A named character style requires a styles part in this package.
    #[doc(hidden)]
    #[must_use]
    pub fn can_format_label(self) -> bool {
        self.style.view.body.has_label_styles()
            && self
                .character_style()
                .is_none_or(|s| s.part() == StylePart::Common)
    }
}

impl super::ListStyle<'_> {
    /// Whether the full declaration is byte-for-byte the same.
    #[doc(hidden)]
    #[must_use]
    pub fn same_declaration(self, other: Self) -> bool {
        self.declaration() == other.declaration()
    }
}
