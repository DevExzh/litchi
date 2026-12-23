//! Workbook bindings for the shared embedded chart editor.
use super::{
    Ods,
    features::{Data, Feature},
    node::Node,
    odf_error,
    spec::Kind,
    write::{self, Commit},
};
use crate::{
    Code, Error, Result,
    format::odf_chart::Model,
    node::{Value, spec::GapSpec},
    path::navigate::{Lookup, Select},
    props::Props,
    transaction::SemanticLimits,
};
use litchi_odf_common::{constants, embedded::Source};
use std::sync::Arc;

// A chart and its axis nodes share the same part and model. Each node
// only owns the projection of its own property table.
struct Object {
    path: String,
    xml: String,
    model: Model,
}

pub(crate) struct Chart {
    object: Arc<Object>,
    pub(super) values: Vec<Option<Value<'static>>>,
}
impl Chart {
    pub(super) fn axis_count(&self) -> usize {
        self.object.model.axes().len()
    }

    pub(super) fn title(&self, axis: bool) -> Option<&str> {
        self.values.get(usize::from(axis))?.as_ref()?.as_str()
    }
}
pub(super) fn inline() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "editing inline charts requires a packaged chart object",
    )
}
// Only record locations here. A path lookup should neither inflate nor
// parse any sibling chart, including a malformed one.
pub(super) type Inventory = Box<[(String, Option<String>)]>;

fn discover(file: &Ods) -> Result<Inventory> {
    let mut out = Vec::new();
    if file.flat_bytes().is_none() && file.content_xml()?.contains(":object") {
        let mut objects = file
            .materialized()?
            .workbook()
            .map_err(odf_error)?
            .embedded_objects()
            .map_err(odf_error)?;
        // Keep the objects in their original buffer. Only move the two
        // strings the inventory needs out of each matching object.
        for object in &mut objects {
            if object.part != litchi_odf_common::drawing::Part::Content {
                continue;
            }
            let Some(sheet) = object.frame.as_mut().and_then(|f| f.sheet_name.take()) else {
                continue;
            };
            let path = match &mut object.source {
                Source::PackageSubdocument {
                    content_path,
                    manifest_media_type: Some(media),
                    ..
                } if matches!(
                    media.as_str(),
                    constants::ODF_CHART | constants::ODF_CHART_TEMPLATE
                ) =>
                {
                    Some(std::mem::take(content_path))
                },
                Source::InlineXml { xml, .. } if xml.contains(constants::ODF_CHART) => None,
                _ => continue,
            };
            out.push((sheet, path));
        }
    }
    Ok(out.into_boxed_slice())
}

fn inventory(file: &Ods) -> Result<&Inventory> {
    file.cache()
        .charts
        .get_or_init(|| discover(file))
        .as_ref()
        .map_err(Clone::clone)
}

impl Node<'_> {
    pub(crate) fn dump_omits_charts(&self) -> Result<bool> {
        let entries = inventory(self.file())?;
        if entries.is_empty() {
            return Ok(false);
        }
        let sheet = self.sheet()?;
        Ok(entries.iter().any(|(name, _)| name == &sheet.name))
    }
}

pub(super) fn paths(file: &Ods, sheet: u32) -> Result<impl Iterator<Item = Option<&str>>> {
    let name = &file.worksheets()?[sheet as usize].name;
    Ok(inventory(file)?
        .iter()
        .filter(move |(s, _)| s == name)
        .map(|(_, p)| p.as_deref()))
}

#[inline(never)]
fn chart_feature(file: &Ods, index: usize, path: Option<&str>) -> Result<Feature> {
    let path = path.ok_or_else(inline)?;
    let resource = file
        .materialized()?
        .resource(path)
        .map_err(odf_error)?
        .ok_or_else(|| Error::new(Code::CorruptFile, "missing chart part"))?;
    let xml = std::str::from_utf8(resource.as_bytes())
        .map_err(|_| Error::new(Code::CorruptFile, "invalid chart encoding"))?;
    let model = Model::read(xml, file.odf_options().xml_limits_value())?;
    let values = model.values(xml, None)?;
    Ok(Feature {
        kind: Kind::Chart,
        index: index as u32,
        data: Data::Chart(
            Arc::new(Chart {
                object: Arc::new(Object {
                    path: path.to_owned(),
                    xml: xml.to_owned(),
                    model,
                }),
                values,
            }),
            None,
        ),
    })
}

pub(super) fn lookup<'f>(
    parent: &Node<'f>,
    feature: &Feature,
    select: Select<'_>,
) -> Result<Lookup<Node<'f>, GapSpec>> {
    let Data::Chart(chart, _) = &feature.data else {
        return Ok(Lookup::NotApplicable);
    };
    let roles = chart.object.model.axes();
    let index = match select {
        Select::None => Some(0),
        Select::Ordinal(pos) => Some(pos.get()),
        Select::Last => roles.len().checked_sub(1),
        Select::Identity(ids) => ids.iter().next().and_then(|(_, v)| {
            let name = v.trim();
            let wanted = if name.eq_ignore_ascii_case("x") || name.eq_ignore_ascii_case("cat") {
                "category"
            } else if name.eq_ignore_ascii_case("y") || name.eq_ignore_ascii_case("val") {
                "value"
            } else if name.eq_ignore_ascii_case("z") || name.eq_ignore_ascii_case("ser") {
                "series"
            } else {
                name
            };
            roles.iter().position(|r| r.eq_ignore_ascii_case(wanted))
        }),
        _ => return Ok(Lookup::NotApplicable),
    };
    Ok(
        match axis(
            parent.file(),
            parent.sheet_position(),
            feature,
            index.unwrap_or(usize::MAX),
        )? {
            Some(n) => Lookup::Found(n),
            None => Lookup::Missing,
        },
    )
}

pub(super) fn axis<'f>(
    file: &'f Ods,
    sheet: u32,
    feature: &Feature,
    index: usize,
) -> Result<Option<Node<'f>>> {
    let Data::Chart(chart, _) = &feature.data else {
        return Ok(None);
    };
    if index >= chart.axis_count() {
        return Ok(None);
    }
    let axis = Chart {
        values: chart.object.model.values(&chart.object.xml, Some(index))?,
        object: Arc::clone(&chart.object),
    };
    Ok(Some(Node::new_feature(
        file,
        sheet,
        Feature {
            kind: Kind::Axis,
            index: index as u32,
            data: Data::Chart(Arc::new(axis), Some(feature.index)),
        },
    )))
}

pub(super) fn set(
    file: &Ods,
    f: &Feature,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let Data::Chart(chart, parent) = &f.data else {
        return Err(inline());
    };
    let xml = chart.object.model.edit(
        &chart.object.xml,
        parent.map(|_| f.index as usize),
        props,
        &chart.values,
    )?;
    let mut edit = file.leaf_edit()?;
    let Some(xml) = xml else {
        return write::finish(file, edit, 0, limits);
    };
    edit.replace_chart_content(&chart.object.path, &xml)
        .map_err(|e| match e {
            litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(reason)) => {
                let mut error = Error::new(Code::UnsupportedCapability, reason);
                if let Some((key, _)) = props.iter().next() {
                    error = error.with_property_wire(key.as_str().to_owned());
                }
                error
            },
            other => odf_error(other),
        })?;
    write::finish(file, edit, 1, limits)
}

pub(super) fn list(file: &Ods, sheet: u32) -> Result<Vec<Feature>> {
    let mut out = Vec::new();
    for (index, path) in paths(file, sheet)?.enumerate() {
        out.push(chart_feature(file, index, path)?);
    }
    Ok(out)
}

pub(super) fn lookup_chart(
    file: &Ods,
    sheet: u32,
    index: Option<usize>,
) -> Result<Lookup<Node<'_>, GapSpec>> {
    if file.flat_bytes().is_some() {
        return Err(inline());
    }
    let mut entries = paths(file, sheet)?.enumerate();
    let Some((index, path)) = (match index {
        Some(i) => entries.nth(i),
        None => entries.last(),
    }) else {
        return Ok(Lookup::Missing);
    };
    Ok(Lookup::Found(Node::new_feature(
        file,
        sheet,
        chart_feature(file, index, path)?,
    )))
}
