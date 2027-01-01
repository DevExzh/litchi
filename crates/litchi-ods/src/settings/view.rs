//! The first LibreOffice Calc view in settings.xml. OpenDocument 1.3
//! Part 3 §3.10 defines the config containers, Calc defines their keys.

use std::collections::BTreeMap;

use litchi_odf_common::{Error, XmlStreamLimits, core::ResolvedReader};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
};

const CONFIG: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:config:1.0";
const OFFICE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";

/// Per-sheet view settings. Split positions represent frozen cells only in mode 2.
#[derive(Debug, Default)]
pub struct SheetView {
    /// Zoom percentage.
    pub zoom: Option<u16>,
    /// Whether the grid is visible.
    pub grid: Option<bool>,
    zoom_type: Option<u16>,
    modes: [bool; 2],
    splits: [u32; 2],
}

impl SheetView {
    /// Frozen column and row counts, excluding ordinary (movable) splits.
    pub fn frozen(&self) -> (u32, u32) {
        let [x, y] = std::array::from_fn(|i| if self.modes[i] { self.splits[i] } else { 0 });
        (x, y)
    }
}

/// The active sheet, global display options and sheet overrides of one Calc view.
#[derive(Debug, Default)]
pub struct View {
    /// Exact sheet name.
    pub active: Option<String>,
    /// Row and column headings.
    pub headings: Option<bool>,
    /// Default grid and zoom.
    pub defaults: SheetView,
    names: BTreeMap<String, usize>,
    sheets: Vec<SheetView>,
}

impl View {
    /// Return an explicit percentage only for Calc's percentage zoom mode.
    pub fn zoom(&self, name: &str) -> Option<u16> {
        let sheet = self.sheet(name);
        match sheet.and_then(|v| v.zoom_type).or(self.defaults.zoom_type) {
            None | Some(0) => sheet.and_then(|v| v.zoom).or(self.defaults.zoom),
            _ => None,
        }
    }

    /// Per-sheet overrides, indexed by the exact table name.
    pub fn sheet(&self, name: &str) -> Option<&SheetView> {
        self.sheets.get(*self.names.get(name)?)
    }

    /// Decode a Calc settings.xml part within the caller's XML limits.
    ///
    /// # Errors
    /// Returns an error for malformed XML or a limit violation.
    pub fn parse(xml: &str, limits: XmlStreamLimits) -> Result<Self, Error> {
        // The reader leaves a leading byte order mark out of its positions.
        let xml = xml.strip_prefix('\u{feff}').unwrap_or(xml);
        let mut reader = ResolvedReader::from_xml_document(xml, limits)?;
        let mut view = Self::default();
        let mut sheet = None;
        let mut depth = 0;
        let mut matched = 0;
        let mut item = None;
        loop {
            let start = reader.buffer_position() as usize;
            let (ns, event) = reader.read_resolved_event()?;
            match event {
                Event::Start(tag) => {
                    depth += 1;
                    if depth != matched + 1 {
                        continue;
                    }
                    let config = ns == ResolveResult::Bound(Namespace(CONFIG));
                    let office = ns == ResolveResult::Bound(Namespace(OFFICE));
                    let name = || {
                        crate::model::protection::optional_attribute_resolved(
                            reader.resolver(),
                            reader.decoder(),
                            &tag,
                            CONFIG,
                            b"name",
                        )
                    };
                    match (depth, tag.local_name().as_ref()) {
                        (1, b"document-settings" | b"document") | (2, b"settings") if office => {},
                        (2, b"body") if office => break,
                        (3, b"config-item-set")
                            if config && name()?.as_deref() == Some("ooo:view-settings") => {},
                        (4, b"config-item-map-indexed")
                            if config && name()?.as_deref() == Some("Views") => {},
                        (5, b"config-item-map-entry") if config => {},
                        (6, b"config-item-map-named")
                            if config && name()?.as_deref() == Some("Tables") => {},
                        (7, b"config-item-map-entry") if config => {
                            let Some(name) = name()? else { continue };
                            sheet = Some((name, SheetView::default()));
                        },
                        (6 | 8, b"config-item") if config => {
                            item = name()?.map(|key| (key, reader.buffer_position() as usize));
                        },
                        _ => continue,
                    }
                    matched = depth;
                },
                Event::End(_) => {
                    if depth == matched {
                        if let Some((key, at)) = item.take() {
                            let value = &xml[at..start];
                            let target = match &mut sheet {
                                Some((_, entry)) => entry,
                                None => &mut view.defaults,
                            };
                            match key.as_str() {
                                "ActiveTable" if depth == 6 => {
                                    view.active = quick_xml::escape::unescape(value)
                                        .ok()
                                        .map(|s| s.into_owned())
                                },
                                "HasColumnRowHeaders" if depth == 6 => {
                                    view.headings = value.parse().ok()
                                },
                                "ZoomType" => target.zoom_type = value.parse().ok(),
                                "ZoomValue" => target.zoom = value.parse().ok(),
                                "ShowGrid" => target.grid = value.parse().ok(),
                                "HorizontalSplitMode" => target.modes[0] = value == "2",
                                "VerticalSplitMode" => target.modes[1] = value == "2",
                                "HorizontalSplitPosition" => {
                                    target.splits[0] = value.parse().unwrap_or_default()
                                },
                                "VerticalSplitPosition" => {
                                    target.splits[1] = value.parse().unwrap_or_default()
                                },
                                _ => {},
                            }
                        }
                        if depth == 7
                            && let Some((name, entry)) = sheet.take()
                        {
                            view.names.insert(name, view.sheets.len());
                            view.sheets.push(entry);
                        }
                        if depth == 5 {
                            return Ok(view);
                        }
                        matched -= 1;
                    }
                    depth -= 1;
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(view)
    }
}
