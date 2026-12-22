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

#[derive(Clone)]
pub(crate) struct Chart {
    path: Arc<str>,
    xml: Arc<str>,
    model: Arc<Model>,
    pub(super) values: Vec<Option<Value<'static>>>,
}
impl Chart {
    pub(super) fn axis_count(&self) -> usize {
        self.model.axes().len()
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
        for object in file
            .materialized()?
            .workbook()
            .map_err(odf_error)?
            .embedded_objects()
            .map_err(odf_error)?
        {
            if object.part != litchi_odf_common::drawing::Part::Content {
                continue;
            }
            let Some(sheet) = object.frame.and_then(|f| f.sheet_name) else {
                continue;
            };
            let path = match object.source {
                Source::PackageSubdocument {
                    content_path,
                    manifest_media_type: Some(media),
                    ..
                } if matches!(
                    media.as_str(),
                    constants::ODF_CHART | constants::ODF_CHART_TEMPLATE
                ) =>
                {
                    Some(content_path)
                },
                Source::InlineXml { xml, .. } if xml.contains(constants::ODF_CHART) => None,
                _ => continue,
            };
            out.push((sheet, path));
        }
    }
    Ok(out.into_boxed_slice())
}

pub(super) fn paths(file: &Ods, sheet: u32) -> Result<Vec<Option<&str>>> {
    let name = &file.worksheets()?[sheet as usize].name;
    let entries = file
        .cache()
        .charts
        .get_or_init(|| discover(file))
        .as_ref()
        .map_err(Clone::clone)?;
    Ok(entries
        .iter()
        .filter(|(s, _)| s == name)
        .map(|(_, p)| p.as_deref())
        .collect())
}

pub(super) fn load(file: &Ods, path: Option<&str>) -> Result<Data> {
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
    Ok(Data::Chart(
        Arc::new(Chart {
            path: path.into(),
            xml: xml.into(),
            model: Arc::new(model),
            values,
        }),
        None,
    ))
}

pub(super) fn lookup<'f>(
    parent: &Node<'f>,
    feature: &Feature,
    select: Select<'_>,
) -> Result<Lookup<Node<'f>, GapSpec>> {
    let Data::Chart(chart, _) = &feature.data else {
        return Ok(Lookup::NotApplicable);
    };
    let roles = chart.model.axes();
    let index = match select {
        Select::None => Some(0),
        Select::Ordinal(pos) => Some(pos.get()),
        Select::Last => roles.len().checked_sub(1),
        Select::Identity(ids) => ids.iter().next().and_then(|(_, v)| {
            let lower = v.trim().to_ascii_lowercase();
            let wanted = match lower.as_str() {
                "x" | "cat" => "category",
                "y" | "val" => "value",
                "z" | "ser" => "series",
                other => other,
            };
            roles.iter().position(|&r| r == wanted)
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
        values: chart.model.values(&chart.xml, Some(index))?,
        ..(**chart).clone()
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
    let xml = chart.model.edit(
        &chart.xml,
        parent.map(|_| f.index as usize),
        props,
        &chart.values,
    )?;
    let mut edit = file.leaf_edit()?;
    let Some(xml) = xml else {
        return write::finish(file, edit, 0, limits);
    };
    edit.replace_chart_content(&chart.path, &xml)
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
    let kind = Kind::Chart;
    let mut items = Vec::new();
    for (index, path) in paths(file, sheet)?.into_iter().enumerate() {
        items.push(Feature {
            kind,
            index: index as u32,
            data: load(file, path)?,
        });
    }
    Ok(items)
}

pub(super) fn lookup_chart(
    file: &Ods,
    sheet: u32,
    index: Option<usize>,
) -> Result<Lookup<Node<'_>, GapSpec>> {
    let kind = Kind::Chart;
    if file.flat_bytes().is_some() {
        return Err(inline());
    }
    let paths = paths(file, sheet)?;
    let Some(index) = index
        .or_else(|| paths.len().checked_sub(1))
        .filter(|&i| i < paths.len())
    else {
        return Ok(Lookup::Missing);
    };
    let data = load(file, paths[index])?;
    Ok(Lookup::Found(Node::new_feature(
        file,
        sheet,
        Feature {
            kind,
            index: index as u32,
            data,
        },
    )))
}
