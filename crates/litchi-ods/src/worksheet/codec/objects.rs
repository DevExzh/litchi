//! Worksheet features recorded during the worksheet pass.

use super::{Kind, LayoutIndex, WorksheetHandler, XLINK_NAMESPACE};
use crate::model::protection::optional_attribute_resolved;
use litchi_odf_common::{constants, namespace as ns};
use quick_xml::{
    encoding::Decoder,
    events::BytesStart,
    name::{Namespace, NamespaceResolver, ResolveResult},
};

impl WorksheetHandler {
    pub(super) fn cell_attributes(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        covered: bool,
    ) -> litchi_core::Result<super::Attributes> {
        let attrs = super::Attributes::from_resolved::<false>(tag, resolver, decoder, covered)?;
        if attrs.validation
            && let Some(sheet) = self.columns.layout.sheets.last_mut()
        {
            sheet.validation = true;
        }
        Ok(attrs)
    }

    pub(super) fn object_link(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) {
        let local = tag.local_name();
        let (uri, name): (&str, &[u8]) = match local.as_ref() {
            b"conditional-format" => {
                if let Some(sheet) = self.columns.layout.sheets.last_mut() {
                    sheet.conditional = true;
                }
                return;
            },
            b"map" => {
                // Number formats also use maps, with value() conditions.
                if !self.columns.layout.maps {
                    self.columns.layout.maps = optional_attribute_resolved(
                        resolver,
                        decoder,
                        tag,
                        ns::STYLENS.as_bytes(),
                        b"condition",
                    )
                    .ok()
                    .flatten()
                    .is_some_and(|value| {
                        crate::advanced::sheet_features::maps::condition(&value).is_some()
                    });
                }
                return;
            },
            b"custom-shape" | b"rect" | b"ellipse" | b"image" => {
                if self.current_sheet.is_some()
                    && let Some(sheet) = self.columns.layout.sheets.last_mut()
                    && (!sheet.drawings || local.as_ref() == b"image")
                    && let (ResolveResult::Bound(Namespace(uri)), _) =
                        resolver.resolve_element(tag.name())
                    && uri == ns::DRAWNS.as_bytes()
                {
                    // Calc keeps an object preview beside its draw:object. A chart
                    // alone should not initiate a scan for replayable pictures.
                    if local.as_ref() == b"image"
                        && (sheet.objects.is_empty()
                            || !optional_attribute_resolved(
                                resolver,
                                decoder,
                                tag,
                                XLINK_NAMESPACE.as_bytes(),
                                b"href",
                            )
                            .ok()
                            .flatten()
                            .is_some_and(|href| {
                                href.trim_start_matches("./")
                                    .starts_with("ObjectReplacements/")
                            }))
                    {
                        // Alternative representations in the same frame
                        // occupy one picture position.
                        match self.stack.last_mut() {
                            Some(Kind::ImageParent) => return,
                            Some(owner @ Kind::Other) => *owner = Kind::ImageParent,
                            _ => {},
                        }
                        sheet.pictures = sheet.pictures.saturating_add(1);
                    } else {
                        sheet.drawings = true;
                    }
                }
                return;
            },
            b"object" | b"object-ole" => (XLINK_NAMESPACE, b"href"),
            b"document" => (ns::OFFICENS, b"mimetype"),
            _ => return,
        };
        if self.current_sheet.is_none() {
            return;
        }
        let Some(sheet) = self.columns.layout.sheets.last_mut() else {
            return;
        };
        let (ResolveResult::Bound(Namespace(owner)), _) = resolver.resolve_element(tag.name())
        else {
            return;
        };
        let value = optional_attribute_resolved(resolver, decoder, tag, uri.as_bytes(), name)
            .ok()
            .flatten();
        if uri == XLINK_NAMESPACE {
            if owner == ns::DRAWNS.as_bytes() {
                sheet.objects.push(Some(value.unwrap_or_default()));
            }
        } else if owner == uri.as_bytes()
            && value.is_some_and(|media| is_chart(&media))
            && let Some(object) = sheet.objects.last_mut()
        {
            // The inline document takes precedence over its object's link.
            *object = None;
        }
    }
}

impl LayoutIndex {
    /// Whether any cell on this sheet refers to a validation rule.
    #[must_use]
    pub fn has_validations(&self, sheet: usize) -> bool {
        self.sheets.get(sheet).is_some_and(|s| s.validation)
    }

    /// Whether a sheet declares conditional formats and whether the style
    /// prelude can contain additional maps.
    #[must_use]
    pub fn conditional_formats(&self, sheet: usize) -> (bool, bool) {
        (
            self.sheets.get(sheet).is_some_and(|s| s.conditional),
            self.maps,
        )
    }

    /// Next column run boundary relevant to a conditional default.
    pub fn next_column_boundary(&self, sheet: usize, column: usize) -> usize {
        let i = self
            .columns
            .partition_point(|&(s, _, end, ..)| (s, end) <= (sheet, column));
        match self.columns.get(i) {
            Some(&(s, start, end, ..)) if s == sheet => {
                if start > column {
                    start
                } else {
                    end
                }
            },
            _ => usize::MAX,
        }
    }

    pub(crate) fn has_rules(&self) -> bool {
        self.maps || self.sheets.iter().any(|s| s.conditional)
    }

    /// Whether the worksheet contains a drawing shape or image.
    #[must_use]
    pub fn has_drawings(&self, sheet: usize) -> bool {
        self.sheets
            .get(sheet)
            .is_some_and(|s| s.drawings || s.pictures != 0)
    }

    /// Number of picture frames and whether the sheet also contains shapes.
    #[must_use]
    pub fn drawing_counts(&self, sheet: usize) -> (usize, bool) {
        self.sheets
            .get(sheet)
            .map_or((0, false), |s| (s.pictures as usize, s.drawings))
    }

    /// The object links of a sheet in document order, `None` for an inline chart.
    pub(crate) fn object_links(&self, sheet: usize) -> &[Option<String>] {
        self.sheets
            .get(sheet)
            .map_or(&[], |sheet| sheet.objects.as_slice())
    }
}

pub(crate) fn is_chart(media_type: &str) -> bool {
    matches!(
        media_type,
        constants::ODF_CHART | constants::ODF_CHART_TEMPLATE
    )
}
