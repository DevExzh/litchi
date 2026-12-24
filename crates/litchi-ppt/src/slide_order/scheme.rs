//! The active SlideSchemeColorSchemeAtom follows the drawing. Instance six
//! records on a main master are palette choices, never the active scheme.
use std::collections::HashSet;

use super::{Error, FormattingChange, Refusal, Result, Transaction, records};
use crate::{
    Presentation, RecordType, record_wire as wire,
    theme::{self, Theme},
};

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "theme",
        reason: "the presentation needs a single active color scheme on each master and overriding slide",
    })
}

struct Page<'a> {
    persist: u32,
    bytes: &'a [u8],
    offset: usize,
    package: Option<&'a [u8]>,
}

impl Presentation {
    fn visit_schemes<'a>(
        &'a self,
        masters: &crate::master::Inventory<'_>,
        writing: bool,
        visit: &mut dyn FnMut(Page<'a>) -> Result<()>,
    ) -> Result<()> {
        let owners = masters
            .masters()
            .map(|m| m.identity().persist().id())
            .chain(
                self.slide_directory()
                    .entries()
                    .iter()
                    .map(|s| s.persist_id()),
            );
        // masters() checked the source before this walk. All records below
        // borrow the same immutable stream, so fence it again once at the end.
        for persist in owners {
            let bytes = self.record_bytes_in_snapshot(persist)?;
            let main = match wire::record_type(bytes)? {
                t if t == RecordType::MainMaster.as_u16() => true,
                t if t == RecordType::Slide.as_u16() => false,
                _ => return Err(unsupported()),
            };
            let mut package = None;
            let mut scheme = None;
            let mut atom = None;
            let mut previous = None;
            for child in wire::children(bytes)? {
                let child = child?;
                let kind = wire::record_type(child)?;
                match kind {
                    0x040e | 0x040f if writing => {
                        return Err(Error::Refused(Refusal::UnsupportedElement {
                            element: "theme",
                            reason: "the presentation contains an embedded theme or color mapping. Edit theme colors in PPTX instead",
                        }));
                    },
                    0x040e => {
                        if package.replace(&child[8..]).is_some() {
                            return Err(unsupported());
                        }
                    },
                    0x07f0 if wire::record_instance(child)? == 1 => {
                        if child.len() != 40
                            || wire::record_version(child)? != 0
                            || scheme.replace(child).is_some()
                            || previous != Some(RecordType::PPDrawing.as_u16())
                        {
                            return Err(unsupported());
                        }
                    },
                    t if t == RecordType::SlideAtom.as_u16() => {
                        if previous.is_some() || child.len() != 32 || child[..2] != [2, 0] {
                            return Err(unsupported());
                        }
                        atom = Some(child);
                    },
                    _ => {},
                }
                previous = Some(kind);
            }
            let flags = atom.ok_or_else(unsupported)?[28];
            if !main && flags & 2 != 0 && package.is_none() {
                continue;
            }
            let scheme = scheme.ok_or_else(unsupported)?;
            visit(Page {
                persist,
                bytes,
                offset: scheme.as_ptr() as usize - bytes.as_ptr() as usize + 8,
                package,
            })?;
        }
        self.check_source()?;
        Ok(())
    }

    /// Theme properties shared by all live masters and overriding slides.
    /// Legacy colors use the roles in [`theme::SLIDE_SCHEME_SLOTS`].
    ///
    /// # Errors
    ///
    /// Returns an error for malformed schemes or embedded themes.
    pub fn uniform_theme(&self) -> Result<Option<Theme>> {
        let masters = match self.masters() {
            Ok(masters) => masters,
            // Without a live master inventory retain the original embedded-only lookup.
            Err(crate::Error::Corrupted(_) | crate::Error::InvalidFormat(_)) => {
                return Ok(self.theme()?);
            },
            Err(error) => return Err(error.into()),
        };
        let mut common: Option<Theme> = None;
        let mut packages = HashSet::new();
        let mut last = None;
        self.visit_schemes(&masters, false, &mut |page| {
            let (partial, next) = if let Some(data) = page.package {
                if !packages.insert(data) {
                    return Ok(());
                }
                let Some((kind, part)) = theme::Part::read(&mut last, data)? else {
                    return Ok(());
                };
                (
                    kind == crate::slide_round_trip::ThemeKind::ThemeOverride,
                    part,
                )
            } else {
                (
                    false,
                    Theme {
                        colors: theme::SLIDE_SCHEME_SLOTS.map(|slot| {
                            let i = page.offset + slot as usize * 4;
                            Some([page.bytes[i], page.bytes[i + 1], page.bytes[i + 2]])
                        }),
                        ..Theme::default()
                    },
                )
            };
            if let Some(first) = &mut common {
                first.retain_common(next, partial);
            } else {
                common = Some(next);
            }
            Ok(())
        })?;
        // A binary color override on an individual slide says nothing about
        // fonts. Compare the first title and body levels on main masters only.
        if packages.is_empty()
            && let Some(theme) = common.as_mut()
        {
            self.legacy_fonts(&masters, theme);
        }
        Ok(common)
    }
    fn legacy_fonts(&self, masters: &crate::master::Inventory<'_>, theme: &mut Theme) {
        let Ok(Some(fonts)) = self.base_fonts() else {
            return;
        };
        let mut common: Option<Theme> = None;
        for master in masters.main() {
            let Ok(styles) = master.text_styles() else {
                return;
            };
            let mut next = Theme::default();
            for (kind, role) in [(0, &mut next.major), (1, &mut next.minor)] {
                let mut candidates = styles.iter().filter(|s| s.text_type == kind);
                let Some(first) = candidates.next().and_then(|s| s.levels.first()) else {
                    continue;
                };
                if candidates.next().is_some() {
                    continue;
                }
                let name = |key| {
                    let index = u16::try_from(first.character.get_value(key)?).ok()?;
                    fonts.get(index).map(|font| font.name.clone())
                };
                role.latin = name("font.index");
                role.east_asian = name("asian.font.index");
            }
            if let Some(shared) = &mut common {
                shared.retain_common(next, false)
            } else {
                common = Some(next);
            }
        }
        if let Some(common) = common {
            theme.major = common.major;
            theme.minor = common.minor;
        }
    }
}

impl Transaction {
    pub(crate) fn set_scheme_colors(&mut self, colors: [Option<[u8; 3]>; 8]) -> Result<()> {
        if !self.inserted_records.is_empty() {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "theme",
                reason: "commit pending slide insertions before editing scheme colors",
            }));
        }
        let mut rewrites = Vec::new();
        let mut found = false;
        let presentation = self.working_presentation()?;
        presentation.visit_schemes(&presentation.masters()?, true, &mut |page| {
            found = true;
            let mut after = None;
            for (slot, color) in colors.iter().enumerate() {
                let at = page.offset + 4 * slot;
                if let Some(rgb) = color
                    && page.bytes[at..at + 3] != *rgb
                {
                    after.get_or_insert_with(|| page.bytes.to_vec())[at..at + 3]
                        .copy_from_slice(rgb);
                }
            }
            if let Some(after) = after {
                rewrites.push(records::Rewrite {
                    owner: records::Owner::Persist(page.persist),
                    before: page.bytes.into(),
                    after: after.into(),
                });
            }
            Ok(())
        })?;
        if !found {
            return Err(unsupported());
        }
        self.publish_pages(rewrites)
    }

    pub(super) fn publish_pages(&mut self, rewrites: Vec<records::Rewrite>) -> Result<()> {
        if !rewrites.is_empty() {
            self.require_change_allowed()?;
            self.working = records::publish(&self.working, &rewrites)?;
            self.formatting
                .push(FormattingChange::Element(records::ElementChange {
                    rewrites,
                }));
        }
        Ok(())
    }
}
