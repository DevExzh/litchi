//! Embedded objects and drawings recorded during the worksheet pass.

use super::{LayoutIndex, WorksheetHandler, XLINK_NAMESPACE};
use crate::model::protection::optional_attribute_resolved;
use litchi_odf_common::{constants, namespace as ns};
use quick_xml::{
    encoding::Decoder,
    events::BytesStart,
    name::{Namespace, NamespaceResolver, ResolveResult},
};

impl WorksheetHandler {
    pub(super) fn object_link(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) {
        let local = tag.local_name();
        let (uri, name): (&str, &[u8]) = match local.as_ref() {
            b"conditional-format" => {
                if self.current_sheet.is_some()
                    && let Some(sheet) = self.columns.layout.sheets.last_mut()
                    && !sheet.conditional_formats
                    && let (ResolveResult::Bound(Namespace(uri)), _) =
                        resolver.resolve_element(tag.name())
                    && uri == crate::model::conditional_format::CALCEXT_NAMESPACE_URI.as_bytes()
                {
                    sheet.conditional_formats = true;
                }
                return;
            },
            b"custom-shape" | b"rect" | b"ellipse" | b"image" => {
                if self.current_sheet.is_some()
                    && let Some(sheet) = self.columns.layout.sheets.last_mut()
                    && !sheet.drawings
                    && let (ResolveResult::Bound(Namespace(uri)), _) =
                        resolver.resolve_element(tag.name())
                    && uri == ns::DRAWNS.as_bytes()
                {
                    sheet.drawings = true;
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
    /// Whether the worksheet declares Calc conditional formatting.
    #[must_use]
    pub fn has_conditional_formats(&self, sheet: usize) -> bool {
        self.sheets
            .get(sheet)
            .is_some_and(|s| s.conditional_formats)
    }

    /// Whether the worksheet contains a drawing shape or image.
    #[must_use]
    pub fn has_drawings(&self, sheet: usize) -> bool {
        self.sheets.get(sheet).is_some_and(|s| s.drawings)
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
