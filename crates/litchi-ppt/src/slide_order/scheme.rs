//! The active SlideSchemeColorSchemeAtom follows the drawing. Instance six
//! records on a main master are palette choices, never the active scheme.
use super::{Error, FormattingChange, Refusal, Result, Transaction, records};
use crate::{
    Presentation, RecordType, record_wire as wire,
    theme::{self, Theme},
};

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "theme",
        reason: "editing requires unambiguous slide schemes without round-trip themes or color mappings",
    })
}

struct Page<'a> {
    persist: u32,
    bytes: &'a [u8],
    offset: usize,
    package: Option<&'a [u8]>,
}

impl Presentation {
    fn visit_schemes(
        &self,
        writing: bool,
        visit: &mut dyn FnMut(Page<'_>) -> Result<()>,
    ) -> Result<()> {
        let masters = self.masters()?;
        let owners = masters
            .masters()
            .map(|m| m.identity().persist().id())
            .chain(
                self.slide_directory()
                    .entries()
                    .iter()
                    .map(|s| s.persist_id()),
            );
        for persist in owners {
            let bytes = self.persisted_record_bytes(persist)?;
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
                    0x040e | 0x040f if writing => return Err(unsupported()),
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
        Ok(())
    }

    /// Theme properties shared by all live masters and overriding slides.
    /// Legacy colors use the roles in [`theme::SLIDE_SCHEME_SLOTS`].
    ///
    /// # Errors
    ///
    /// Returns an error for malformed schemes or embedded themes.
    pub fn uniform_theme(&self) -> Result<Option<Theme>> {
        let mut common: Option<Theme> = None;
        self.visit_schemes(false, &mut |page| {
            let next = if let Some(data) = page.package {
                theme::from_package(&crate::slide_round_trip::parse_theme_package(data)?)?
            } else {
                Theme {
                    colors: theme::SLIDE_SCHEME_SLOTS.map(|slot| {
                        let i = page.offset + slot as usize * 4;
                        Some([page.bytes[i], page.bytes[i + 1], page.bytes[i + 2]])
                    }),
                    ..Theme::default()
                }
            };
            if let Some(first) = &mut common {
                for (a, b) in first.colors.iter_mut().zip(next.colors) {
                    if *a != b {
                        *a = None;
                    }
                }
                for (a, b) in [
                    (&mut first.name, next.name),
                    (&mut first.major.latin, next.major.latin),
                    (&mut first.major.east_asian, next.major.east_asian),
                    (&mut first.major.complex, next.major.complex),
                    (&mut first.minor.latin, next.minor.latin),
                    (&mut first.minor.east_asian, next.minor.east_asian),
                    (&mut first.minor.complex, next.minor.complex),
                ] {
                    if *a != b {
                        *a = None;
                    }
                }
            } else {
                common = Some(next);
            }
            Ok(())
        })?;
        Ok(common)
    }
}

impl Transaction {
    pub(crate) fn set_scheme_colors(&mut self, colors: [Option<[u8; 3]>; 8]) -> Result<()> {
        if !self.inserted_records.is_empty() {
            return Err(unsupported());
        }
        let mut rewrites = Vec::new();
        let mut found = false;
        self.working_presentation()?
            .visit_schemes(true, &mut |page| {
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
