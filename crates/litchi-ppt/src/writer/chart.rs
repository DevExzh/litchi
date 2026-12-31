//! Standalone Graph chart authoring model for PPT slides.
//!
//! A native chart is placed on a slide as an OfficeArt picture-frame shape
//! (MSOSPT 75) whose `ClientData` record carries an `ExObjRefAtom` pointing
//! at an `ExOleEmbedContainer` in the document's `ExObjList` ([MS-PPT] 2.10).
//! The container declares the `MSGraph.Chart` ProgID and references a
//! persisted `ExOleObjStg` record whose payload is a bounded standalone
//! MS-OGRAPH compound file.
//!
//! Everything stays inert: chart data links are never evaluated, no external
//! workbook is opened, and the embedded payload is never activated. The
//! authoring profile is deliberately limited to one primary Graph group with
//! bounded literal datasheet caches.
//!
//! # Example
//!
//! ```rust,no_run
//! use litchi_ppt::builder::{Builder, Chart, ChartKind};
//!
//! let mut writer = Builder::new();
//! let slide = writer.add_slide()?;
//!
//! let mut chart = Chart::new(ChartKind::Bar);
//! chart.set_title("Quarterly sales");
//! chart.set_categories(["Q1", "Q2", "Q3", "Q4"]);
//! chart.add_series(Some("2024"), vec![1.5, 2.0, 2.5, 3.0])?;
//! writer.add_chart(slide, 50, 50, 400, 300, chart)?;
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

use std::sync::Arc;

use litchi_core::unit::emu_i32_to_ppt_master_i16_round;
use litchi_ograph::chart::{
    Ai, Binding, Cache, Count, DataKind, GraphFamily, Link, Model as GraphChart, Owner, Role,
    RowCol, Series, Source, Value,
};
use litchi_ograph::{Limits as GraphLimits, Package as GraphPackage};
use zerocopy::IntoBytes;

use super::core::WriteError;
use super::escher::{Error, EscherBuilder, EscherSpData, ShapeFlags, header_version, record_type};
use super::hyperlink::{HyperlinkCollection, record_type as hyperlink_record_type};
use super::records::RecordBuilder;
use crate::embedded::object::{
    ColorFollow, ContainerKind, Definition, DimensionPolicy, DrawAspect, EmbedPreferences,
    Metadata, ObjectSubtype, ObjectType,
};
use crate::embedded::reference::Reference;
use crate::embedded::storage::{Kind as StorageKind, Storage};

/// MSOSPT value of the `OfficeArt` frame used for OLE objects ([MS-ODRAW]).
const MSOSPT_PICTURE_FRAME: u16 = 75;
/// `RT_ExternalObjectRefAtom` ([MS-PPT] 2.13).
const EX_OBJ_REF_ATOM: u16 = 3009;
/// `ProgID` declared for authored chart objects.
const GRAPH_CHART_PROG_ID: &str = "MSGraph.Chart.8";
/// Maximum categories or values per series (BIFF8 `SERIES` count bound).
const MAX_DATA_POINT_COUNT: usize = 32_767;
/// Maximum generated value columns after the shared category column.
const MAX_SERIES_COUNT: usize = 255;
/// Maximum UTF-16 code units in a category label or title (BIFF8 short string).
const MAX_STRING_UNITS: usize = 255;
/// Maximum number of chart objects authored into one presentation.
///
/// Matches the read-side inventory bound in [`crate::chart`].
pub(crate) const MAX_CHART_OBJECTS: usize = 512;

/// Requested native-chart family.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ChartKind {
    /// Clustered column chart (BIFF `Bar` group).
    #[default]
    Bar,
    /// Line chart (BIFF `Line` group).
    Line,
    /// Pie chart (BIFF `Pie` group).
    Pie,
}

/// One requested data series: an optional name and its values.
#[derive(Debug)]
pub struct ChartSeries {
    /// Series name shown in the legend.
    pub name: Option<String>,
    /// Data points, one per category.
    pub values: Vec<f64>,
}

/// A native-chart request: type, title, shared categories, and data series.
#[derive(Debug)]
pub struct Chart {
    kind: ChartKind,
    preview: Option<super::PictureId>,
    title: Option<String>,
    categories: Vec<String>,
    series: Vec<ChartSeries>,
}

impl Chart {
    /// Create an empty chart of the given kind.
    #[must_use]
    pub fn new(kind: ChartKind) -> Self {
        Self {
            kind,
            preview: None,
            title: None,
            categories: Vec::new(),
            series: Vec::new(),
        }
    }

    /// Returns this chart's requested chart kind.
    #[must_use]
    pub fn kind(&self) -> ChartKind {
        self.kind
    }

    /// Use a registered picture as the visible representation of the OLE frame.
    pub fn set_preview(&mut self, picture: super::PictureId) {
        self.preview = Some(picture);
    }

    pub(super) const fn preview(&self) -> Option<super::PictureId> {
        self.preview
    }

    /// Set the chart title.
    pub fn set_title(&mut self, title: impl Into<String>) {
        self.title = Some(title.into());
    }

    /// Set the category labels shared by every series.
    pub fn set_categories<I, S>(&mut self, categories: I)
    where
        I: IntoIterator<Item = S>,
        S: Into<String>,
    {
        self.categories = categories.into_iter().map(Into::into).collect();
    }

    /// Append a data series. Values must be finite and within BIFF8 bounds.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_series(
        &mut self,
        name: Option<impl Into<String>>,
        values: Vec<f64>,
    ) -> Result<(), WriteError> {
        if values.is_empty() {
            return Err(invalid("chart series must contain at least one value"));
        }
        if values.len() > MAX_DATA_POINT_COUNT {
            return Err(invalid(format!(
                "chart series exceeds {MAX_DATA_POINT_COUNT} values"
            )));
        }
        if values.iter().any(|value| !value.is_finite()) {
            return Err(invalid("chart series values must be finite"));
        }
        let series_name = name.map(Into::into);
        if let Some(name_text) = &series_name {
            check_string_units(name_text, "chart series name")?;
        }
        self.series.push(ChartSeries {
            name: series_name,
            values,
        });
        Ok(())
    }

    pub(super) fn validate(&self) -> Result<(), WriteError> {
        if self.series.is_empty() {
            return Err(invalid("chart must contain at least one series"));
        }
        if self.series.len() > MAX_SERIES_COUNT {
            return Err(invalid(format!("chart exceeds {MAX_SERIES_COUNT} series")));
        }
        if self.categories.is_empty() {
            return Err(invalid("chart must contain at least one category"));
        }
        if self.categories.len() > MAX_DATA_POINT_COUNT {
            return Err(invalid(format!(
                "chart exceeds {MAX_DATA_POINT_COUNT} categories"
            )));
        }
        for category in &self.categories {
            check_string_units(category, "chart category")?;
        }
        for series in &self.series {
            if series.values.len() != self.categories.len() {
                return Err(invalid(
                    "every chart series must contain one value per category",
                ));
            }
        }
        if let Some(title) = &self.title {
            check_string_units(title, "chart title")?;
        }
        Ok(())
    }

    /// Materializes the checked request as a standalone Graph package.
    pub(crate) fn to_graph_package(&self) -> Result<Vec<u8>, WriteError> {
        self.validate()?;
        let limits = GraphLimits::default();
        let data_values = self
            .series
            .len()
            .checked_mul(
                self.categories
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| invalid("chart cache count overflows the checked range"))?,
            )
            .and_then(|value| value.checked_add(self.categories.len()))
            .ok_or_else(|| invalid("chart cache count overflows the checked range"))?;
        if data_values > limits.max_cached_values {
            let observed = u64::try_from(data_values).unwrap_or(u64::MAX);
            let maximum = u64::try_from(limits.max_cached_values).unwrap_or(u64::MAX);
            return Err(litchi_ograph::Error::Limit {
                kind: litchi_ograph::LimitKind::CachedValues,
                observed,
                maximum,
            }
            .into());
        }
        let family = match self.kind {
            ChartKind::Bar => GraphFamily::Bar,
            ChartKind::Line => GraphFamily::Line,
            ChartKind::Pie => GraphFamily::Pie,
        };
        let mut graph = GraphChart::new_graph_authoring(family, limits)?;
        graph.set_title(self.title.clone());
        let category_count = Count::new(
            u16::try_from(self.categories.len())
                .map_err(|_| invalid("chart category count exceeds the Graph range"))?,
        )
        .ok_or_else(|| invalid("chart category count exceeds the Graph range"))?;
        for (series_index, requested) in self.series.iter().enumerate() {
            let row = RowCol::new(
                u16::try_from(series_index + 1)
                    .map_err(|_| invalid("chart series row exceeds the Graph range"))?,
            )
            .ok_or_else(|| invalid("chart series row exceeds the Graph range"))?;
            let series = Series {
                category_kind: DataKind::Text,
                category_count,
                value_count: category_count,
                bubble_count: Count::ZERO,
                owner: Owner::PRIMARY,
                ai: Ai::new(
                    Binding::new(
                        Link::graph(Role::Name, Source::Literal, row),
                        requested.name.clone(),
                    ),
                    Binding::new(Link::graph(Role::Values, Source::Literal, row), None),
                    Binding::new(
                        Link::graph(Role::Categories, Source::Literal, RowCol::ZERO),
                        None,
                    ),
                    Binding::new(
                        Link::graph(Role::Bubbles, Source::Automatic, RowCol::ZERO),
                        None,
                    ),
                )?,
            };
            graph.add_series(series)?;
        }
        for (series_index, requested) in self.series.iter().enumerate() {
            let row = RowCol::new(
                u16::try_from(series_index + 1)
                    .map_err(|_| invalid("chart series row exceeds the Graph range"))?,
            )
            .ok_or_else(|| invalid("chart series row exceeds the Graph range"))?;
            graph.add_cache(Cache::graph(
                row,
                RowCol::ZERO,
                litchi_ograph::chart::cache::Ifmt::new(0),
                requested
                    .name
                    .as_ref()
                    .map_or(Value::Blank, |name| Value::Text(name.clone())),
            ))?;
        }
        for (column, category) in self.categories.iter().enumerate() {
            let column = RowCol::new(
                u16::try_from(column + 1)
                    .map_err(|_| invalid("chart category column exceeds the Graph range"))?,
            )
            .ok_or_else(|| invalid("chart category column exceeds the Graph range"))?;
            graph.add_cache(Cache::graph(
                RowCol::ZERO,
                column,
                litchi_ograph::chart::cache::Ifmt::new(0),
                Value::Text(category.clone()),
            ))?;
        }
        for (series_index, requested) in self.series.iter().enumerate() {
            let row = RowCol::new(
                u16::try_from(series_index + 1)
                    .map_err(|_| invalid("chart series row exceeds the Graph range"))?,
            )
            .ok_or_else(|| invalid("chart series row exceeds the Graph range"))?;
            for (column, value) in requested.values.iter().enumerate() {
                let column = RowCol::new(
                    u16::try_from(column + 1)
                        .map_err(|_| invalid("chart value column exceeds the Graph range"))?,
                )
                .ok_or_else(|| invalid("chart value column exceeds the Graph range"))?;
                graph.add_cache(Cache::graph(
                    row,
                    column,
                    litchi_ograph::chart::cache::Ifmt::new(0),
                    Value::Number(*value),
                ))?;
            }
        }
        let package =
            GraphPackage::from_chart(graph, litchi_ograph::OpenOptions::new().limits(limits))?;
        if self.preview.is_none() {
            return Ok(package.finish().into_bytes());
        }
        // An embedded Graph server needs its OLE identity as well as the standalone Workbook.
        let workbook = package.workbook()?;
        let mut storage = litchi_cfb::OleWriter::new();
        const CLSID: [u8; 16] = [
            0x03, 0x08, 0x02, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46,
        ];
        storage.set_root_clsid(CLSID);
        storage.create_stream(&["Workbook"], workbook.as_bytes())?;
        let mut ole = [0u8; 20];
        ole[..4].copy_from_slice(&0x0200_0001_u32.to_le_bytes());
        storage.create_stream(&["\u{1}Ole"], &ole)?;
        // CompObjHeader and the ANSI and Unicode clipboard fields ([MS-OLEDS] 2.3.8).
        let mut comp = vec![1, 0, 0xfe, 0xff, 3, 10, 0, 0, 0xff, 0xff, 0xff, 0xff];
        comp.extend_from_slice(&CLSID);
        for name in ["Microsoft Graph Chart", "GBiff5", GRAPH_CHART_PROG_ID] {
            comp.extend_from_slice(&((name.len() + 1) as u32).to_le_bytes());
            comp.extend_from_slice(name.as_bytes());
            comp.push(0);
        }
        comp.extend_from_slice(&0x71b2_39f4_u32.to_le_bytes());
        comp.extend_from_slice(&[0; 12]);
        storage.create_stream(&["\u{1}CompObj"], &comp)?;
        let mut output = std::io::Cursor::new(Vec::new());
        storage.write_to(&mut output)?;
        Ok(output.into_inner())
    }
}

/// A chart pinned to a slide rectangle, with its generated workbook payload.
#[derive(Debug, Clone)]
pub(crate) struct PositionedChart {
    /// X position in EMUs.
    pub x: i32,
    /// Y position in EMUs.
    pub y: i32,
    /// Width in EMUs.
    pub width: i32,
    /// Height in EMUs.
    pub height: i32,
    /// Generated standalone Graph package (the `ExOleObjStg` payload).
    pub workbook: Arc<[u8]>,
    pub preview: Option<super::PictureId>,
}

/// An inert arbitrary OLE payload pinned to a slide frame.
#[derive(Debug, Clone)]
pub(crate) struct PositionedOle {
    pub x: i32,
    pub y: i32,
    pub width: i32,
    pub height: i32,
    pub payload: Arc<[u8]>,
    pub subtype: ObjectSubtype,
    pub prog_id: String,
    pub clipboard_name: String,
}

/// Save-time identifiers assigned to one authored OLE object.
#[derive(Debug, Clone, Copy)]
pub(crate) struct OlePlan {
    pub slide: usize,
    pub object: usize,
    pub ex_obj_id: u32,
    pub persist_id: u32,
}

/// Save-time identifiers assigned to one positioned chart.
#[derive(Debug, Clone, Copy)]
pub(crate) struct ChartPlan {
    /// Slide index owning the chart.
    pub slide: usize,
    /// Index of the chart within that slide.
    pub chart: usize,
    /// External-object identifier (`ExOleObjAtom.exObjId`).
    pub ex_obj_id: u32,
    /// Persist identifier of the chart's `ExOleObjStg` record.
    pub persist_id: u32,
}

impl ChartPlan {
    /// The `ExOleEmbedContainer` record declaring this chart object.
    fn embed_container_bytes(&self) -> Result<Vec<u8>, WriteError> {
        // Chart plans are fresh writer input: unlike an opened presentation,
        // they have no retained source profile to propagate.  Use the
        // canonical authoring profile here; source-backed object edits pass
        // their opened profile through `Editor::source_limits`.
        let authoring_limits = crate::SourceLimits::default();
        Definition {
            kind: ContainerKind::Embedded(EmbedPreferences {
                color_follow: ColorFollow::EntireScheme,
                cannot_lock_server: false,
                dimension_policy: DimensionPolicy::Send,
                is_word_table: false,
                unused: 0,
            }),
            object: Metadata {
                draw_aspect: DrawAspect::Content,
                object_type: ObjectType::Embedded,
                id: self.ex_obj_id,
                subtype: ObjectSubtype::Graph,
                persist_id: self.persist_id,
                unused: [0; 4],
            },
            menu_name: Some("Chart".into()),
            program_id: Some(GRAPH_CHART_PROG_ID.to_string()),
            clipboard_name: Some("Microsoft Graph Chart".into()),
            metafile: None,
        }
        .to_record_bytes(&authoring_limits)
        .map_err(|error| invalid(format!("chart object container is invalid: {error}")))
    }
}

impl OlePlan {
    pub(crate) fn embed_container_bytes(
        &self,
        object: &PositionedOle,
    ) -> Result<Vec<u8>, WriteError> {
        Self::definition(
            self.ex_obj_id,
            self.persist_id,
            object.subtype,
            &object.prog_id,
            &object.clipboard_name,
        )
        .to_record_bytes(&crate::SourceLimits::default())
        .map_err(|error| invalid(format!("OLE object container is invalid: {error}")))
    }

    pub(crate) fn definition(
        ex_obj_id: u32,
        persist_id: u32,
        subtype: ObjectSubtype,
        program: &str,
        clipboard: &str,
    ) -> Definition {
        Definition {
            kind: ContainerKind::Embedded(EmbedPreferences {
                color_follow: ColorFollow::EntireScheme,
                cannot_lock_server: false,
                dimension_policy: DimensionPolicy::Send,
                is_word_table: false,
                unused: 0,
            }),
            object: Metadata {
                draw_aspect: DrawAspect::Content,
                object_type: ObjectType::Embedded,
                id: ex_obj_id,
                subtype,
                persist_id,
                unused: [0; 4],
            },
            menu_name: None,
            program_id: Some(program.to_owned()),
            clipboard_name: Some(clipboard.to_owned()),
            metafile: None,
        }
    }
}

pub(crate) fn ole_storage_record(payload: &[u8]) -> Result<Vec<u8>, WriteError> {
    Storage::uncompressed(StorageKind::OleObject, payload.to_vec())
        .map_err(|error| invalid(format!("OLE storage is invalid: {error}")))?
        .to_record_bytes()
        .map_err(|error| invalid(format!("OLE storage record is invalid: {error}")))
}

/// A chart frame shape placed into a slide's drawing at save time.
#[derive(Debug, Clone, Copy)]
pub(crate) struct ChartFrame {
    /// Left edge in EMUs.
    left: i32,
    /// Top edge in EMUs.
    top: i32,
    /// Right edge in EMUs.
    right: i32,
    /// Bottom edge in EMUs.
    bottom: i32,
    /// External-object identifier referenced by the frame's `ExObjRefAtom`.
    ex_obj_id: u32,
    pub(crate) preview: Option<super::PictureId>,
    pub(crate) media: bool,
    pub(super) hidden: bool,
    pub(crate) ole: bool,
    pub(super) position: Option<super::MediaPosition>,
}

impl ChartFrame {
    /// Creates a frame only when both far-edge calculations are representable.
    pub(crate) fn new(
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        ex_obj_id: u32,
    ) -> Result<Self, Error> {
        if ex_obj_id == 0 {
            return Err(std::io::Error::new(
                std::io::ErrorKind::InvalidInput,
                "chart frame external-object ID must be positive",
            ));
        }
        let right = x.checked_add(width).ok_or_else(|| {
            std::io::Error::new(
                std::io::ErrorKind::InvalidInput,
                "chart frame horizontal extent exceeds i32",
            )
        })?;
        let bottom = y.checked_add(height).ok_or_else(|| {
            std::io::Error::new(
                std::io::ErrorKind::InvalidInput,
                "chart frame vertical extent exceeds i32",
            )
        })?;
        Ok(Self {
            left: x,
            top: y,
            right,
            bottom,
            ex_obj_id,
            preview: None,
            media: false,
            hidden: false,
            ole: false,
            position: None,
        })
    }
}

fn invalid(message: impl Into<String>) -> WriteError {
    WriteError::InvalidData(message.into())
}

fn check_string_units(value: &str, context: &str) -> Result<(), WriteError> {
    if value.encode_utf16().count() > MAX_STRING_UNITS {
        return Err(invalid(format!(
            "{context} exceeds {MAX_STRING_UNITS} UTF-16 code units"
        )));
    }
    Ok(())
}

/// Build the document `ExObjList` combining hyperlink and chart objects.
///
/// Returns empty bytes when the presentation has neither, matching the
/// previous hyperlink-only behavior.
#[cfg(test)]
pub(crate) fn build_ex_obj_list(
    hyperlinks: &HyperlinkCollection,
    plans: &[ChartPlan],
) -> Result<Vec<u8>, WriteError> {
    build_ex_obj_list_with_ole(hyperlinks, plans, &[], None)
}

pub(crate) fn build_ex_obj_list_with_ole(
    hyperlinks: &HyperlinkCollection,
    plans: &[ChartPlan],
    ole_records: &[Vec<u8>],
    ole_id_seed: Option<u32>,
) -> Result<Vec<u8>, WriteError> {
    if hyperlinks.is_empty() && plans.is_empty() && ole_records.is_empty() {
        return Ok(Vec::new());
    }
    let id_seed = ole_id_seed
        .or_else(|| plans.last().map(|plan| plan.ex_obj_id))
        .unwrap_or_else(|| hyperlinks.id_seed());
    let mut container = RecordBuilder::new(0x0F, 0, hyperlink_record_type::EX_OBJ_LIST);
    let mut list_atom = RecordBuilder::new(0x00, 0, hyperlink_record_type::EX_OBJ_LIST_ATOM);
    list_atom.write_data(&id_seed.to_le_bytes());
    container.write_child(&list_atom.build()?);
    for record in hyperlinks.build_ex_hyperlink_records()? {
        container.write_child(&record);
    }
    for plan in plans {
        container.write_child(&plan.embed_container_bytes()?);
    }
    for record in ole_records {
        container.write_child(record);
    }
    Ok(container.build()?)
}

/// Build the uncompressed `ExOleObjStg` record persisting a chart workbook.
pub(crate) fn chart_storage_record(
    workbook: &[u8],
    compressed: bool,
) -> Result<Vec<u8>, WriteError> {
    let storage = if compressed {
        use std::io::Write;
        let mut encoder = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::fast());
        encoder.write_all(workbook)?;
        Storage::compressed(
            StorageKind::OleObject,
            u32::try_from(workbook.len())
                .map_err(|_| invalid("Graph storage exceeds the PPT record range"))?,
            encoder.finish()?,
        )
    } else {
        Storage::uncompressed(StorageKind::OleObject, workbook.to_vec())
    };
    storage
        .map_err(|error| invalid(format!("chart storage is invalid: {error}")))?
        .to_record_bytes()
        .map_err(|error| invalid(format!("chart storage record is invalid: {error}")))
}

/// Build the OLE object frame `SpContainer` for one chart.
///
/// Layout per [MS-ODRAW] and POI `HSLFOLEShape`: an `Sp` record with the
/// picture-frame shape type, a `ClientAnchor`, and a `ClientData` record
/// holding the `ExObjRefAtom` and, for media, its click action.
pub(crate) fn build_chart_sp_container(
    frame: &ChartFrame,
    shape_id: u32,
) -> Result<Vec<u8>, Error> {
    let mut container = EscherBuilder::new(header_version::CONTAINER, 0, record_type::SP_CONTAINER);

    let mut sp = EscherBuilder::new(header_version::SP, MSOSPT_PICTURE_FRAME, record_type::SP);
    sp.add_data(
        EscherSpData::with_flags(
            shape_id,
            ShapeFlags::HAVE_ANCHOR
                | ShapeFlags::HAVE_SPT
                | if frame.media && frame.preview.is_some() {
                    ShapeFlags::HAVE_MASTER
                } else if frame.preview.is_some() {
                    ShapeFlags::OLE_SHAPE
                } else {
                    ShapeFlags::empty()
                },
        )
        .as_bytes(),
    );
    container.add_data(&sp.build()?);

    if frame.preview.is_some() || frame.hidden {
        use litchi_odraw::write::Property;
        let count = u16::from(frame.preview.is_some())
            + u16::from(frame.hidden)
            + u16::from(frame.ole && frame.preview.is_some());
        let mut opt = EscherBuilder::new(header_version::OPT, count, record_type::OPT);
        if let Some(blip) = frame.preview {
            opt.add_data(Property::new(0x4104, u32::from(blip)).as_bytes());
            if frame.ole {
                opt.add_data(Property::new(0x010b, frame.ex_obj_id).as_bytes());
            }
        }
        if frame.hidden {
            // fHidden and its use bit in the group shape flags.
            opt.add_data(Property::new(0x03bf, 0x0002_0002).as_bytes());
        }
        container.add_data(&opt.build()?);
    }

    // ClientAnchor with position/size (8-byte short format for PPT shapes).
    let mut anchor = EscherBuilder::new(header_version::SIMPLE, 0, record_type::CLIENT_ANCHOR);
    anchor.add_data(&emu_i32_to_ppt_master_i16_round(frame.top).to_le_bytes());
    anchor.add_data(&emu_i32_to_ppt_master_i16_round(frame.left).to_le_bytes());
    anchor.add_data(&emu_i32_to_ppt_master_i16_round(frame.right).to_le_bytes());
    anchor.add_data(&emu_i32_to_ppt_master_i16_round(frame.bottom).to_le_bytes());
    container.add_data(&anchor.build()?);

    // ClientData wrapping the ExObjRefAtom that ties the frame to the chart.
    let mut reference = RecordBuilder::new(0x00, 0, EX_OBJ_REF_ATOM);
    let object_ref = Reference::new(frame.ex_obj_id).map_err(|error| {
        std::io::Error::new(std::io::ErrorKind::InvalidInput, error.to_string())
    })?;
    let payload = object_ref.to_payload_bytes().map_err(|error| {
        std::io::Error::new(std::io::ErrorKind::InvalidInput, error.to_string())
    })?;
    reference.write_data(&payload);
    let mut client_data =
        EscherBuilder::new(header_version::CONTAINER, 0, record_type::CLIENT_DATA);
    client_data.add_data(&reference.build()?);
    if frame.media {
        let click = crate::Interaction::new(
            crate::InteractionTrigger::Click,
            crate::InteractionAction::Media,
            crate::InteractionLinkTarget::Nil,
        );
        client_data.add_data(&click.to_bytes(&Default::default()).map_err(Error::other)?);
    }
    container.add_data(&client_data.build()?);

    container.build()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn chart_validation_rejects_empty_and_non_finite_data() {
        assert!(Chart::new(ChartKind::Line).validate().is_err());
        let mut chart = Chart::new(ChartKind::Line);
        assert!(chart.add_series(None::<String>, Vec::new()).is_err());
        assert!(chart.add_series(None::<String>, vec![f64::NAN]).is_err());
        chart.set_categories(std::iter::repeat_n("x", MAX_DATA_POINT_COUNT + 1));
        chart.add_series(None::<String>, vec![1.0]).unwrap();
        assert!(chart.validate().is_err());

        let mut overflow_chart = Chart::new(ChartKind::Line);
        for _ in 0..=MAX_SERIES_COUNT {
            overflow_chart
                .add_series(None::<String>, vec![1.0])
                .expect("individual series is valid");
        }
        assert!(overflow_chart.validate().is_err());
    }

    #[test]
    fn ex_obj_list_combines_hyperlinks_and_charts() {
        let hyperlinks = HyperlinkCollection::new();
        assert!(build_ex_obj_list(&hyperlinks, &[]).unwrap().is_empty());

        let plans = [ChartPlan {
            slide: 0,
            chart: 0,
            ex_obj_id: 1,
            persist_id: 7,
        }];
        let bytes = build_ex_obj_list(&hyperlinks, &plans).unwrap();
        let (record, _) =
            crate::records::Record::parse(&bytes, 0, &crate::SourceLimits::default()).unwrap();
        let collection =
            crate::embedded::object::Collection::parse(&record, &crate::SourceLimits::default())
                .unwrap()
                .expect("chart object list");
        assert_eq!(collection.objects.len(), 1);
        let crate::embedded::object::ExternalObject::Object(definition) = &collection.objects[0]
        else {
            panic!("chart plan produces an embedded object");
        };
        assert_eq!(definition.object.id, 1);
        assert_eq!(definition.object.persist_id, 7);
        assert_eq!(definition.object.subtype, ObjectSubtype::Graph);
        assert_eq!(definition.menu_name.as_deref(), Some("Chart"));
        assert_eq!(definition.program_id.as_deref(), Some("MSGraph.Chart.8"));
        assert_eq!(
            definition.clipboard_name.as_deref(),
            Some("Microsoft Graph Chart")
        );
    }

    #[test]
    fn chart_frame_container_exposes_object_reference() {
        use crate::odraw::ShapeExt as _;

        let frame =
            ChartFrame::new(914_400, 914_400, 3_657_600, 2_743_200, 42).expect("valid frame");
        let bytes = build_chart_sp_container(&frame, 1027).unwrap();
        let (record, consumed) =
            litchi_odraw::Record::parse(&bytes, 0, litchi_odraw::Limits::default()).unwrap();
        assert_eq!(consumed, bytes.len());
        let shape = litchi_odraw::shape::Shape::from_record(record, Default::default()).unwrap();
        assert_eq!(shape.external_object_id().unwrap(), Some(42));
    }

    #[test]
    fn chart_frame_rejects_unrepresentable_extents() {
        assert!(ChartFrame::new(i32::MAX, 0, 1, 1, 1).is_err());
        assert!(ChartFrame::new(0, i32::MAX, 1, 1, 1).is_err());
    }
}
