//! Resolve packaged drawings by their own href, independently of their preview.
mod chart;

use super::{Kind, Node, Odt, OdtOwner, core_error, node::Part, write::refusal};
use crate::{Code, Result, node::Value};
use litchi_odf_common::{
    constants::{ODF_CHART, ODF_CHART_TEMPLATE, ODF_FORMULA, ODF_FORMULA_TEMPLATE},
    package::{is_linked_href, resolve_package_path},
};
use litchi_odt::body::{PartsView, parts::EmbeddedObject};
use std::collections::HashMap;
use std::sync::OnceLock;

struct Resource {
    path: String,
    media: String,
    size: Option<u64>,
    chart: OnceLock<chart::Summary>,
}

impl Resource {
    fn is_chart(&self) -> bool {
        self.size.is_none() && matches!(self.media.as_str(), ODF_CHART | ODF_CHART_TEMPLATE)
    }
}

#[derive(Default)]
pub(super) struct Objects {
    // Each occurrence records the exact object and its shared resource.
    charts: Vec<(usize, usize)>,
    files: Vec<(usize, usize)>,
    resources: Vec<Resource>,
}

impl Objects {
    pub(super) fn record(
        &mut self,
        odt: &Odt,
        known: &mut HashMap<String, usize>,
        object: usize,
        href: &str,
    ) -> Result<bool> {
        if is_linked_href(href) {
            return Ok(false);
        }
        let Ok(path) = resolve_package_path(href.trim_end_matches('/')) else {
            return Ok(false);
        };
        if path.contains('%')
            || matches!(
                path.as_str(),
                "content.xml" | "styles.xml" | "settings.xml" | "meta.xml" | "manifest.rdf"
            )
        {
            return Ok(false);
        }
        let id = if let Some(&id) = known.get(&path) {
            id
        } else {
            let metadata = match odt.owner() {
                OdtOwner::Eager(doc) => doc.object_metadata(&path).map_err(core_error)?,
                #[cfg(any(unix, windows))]
                OdtOwner::Source(doc) => odt.owner().finish(doc.object_metadata(&path))?,
            };
            let Some((media, size)) = metadata else {
                return Ok(false);
            };
            if matches!(media.as_str(), ODF_FORMULA | ODF_FORMULA_TEMPLATE) {
                return Ok(false);
            }
            let id = self.resources.len();
            known.insert(path.clone(), id);
            self.resources.push(Resource {
                path,
                media,
                size,
                chart: OnceLock::new(),
            });
            id
        };
        let list = if self.resources[id].is_chart() {
            &mut self.charts
        } else {
            &mut self.files
        };
        list.push((object, id));
        Ok(true)
    }

    fn list(&self, kind: Kind) -> &[(usize, usize)] {
        if kind == Kind::Chart {
            &self.charts
        } else {
            &self.files
        }
    }

    pub(super) fn count(&self, kind: Kind) -> usize {
        self.list(kind).len()
    }

    fn entry(&self, kind: Kind, i: u32) -> Option<(usize, &Resource)> {
        let &(object, id) = self.list(kind).get(i as usize)?;
        Some((object, self.resources.get(id)?))
    }

    pub(super) fn load(&self, odt: &Odt, i: u32) -> Result<()> {
        if let Some((_, r)) = self.entry(Kind::Chart, i)
            && r.chart.get().is_none()
        {
            // A chart that cannot be read still is a frame that can be
            // listed. As in ODP, it only lacks its own values.
            let summary = odt
                .member(&format!("{}/content.xml", r.path))?
                .and_then(|bytes| {
                    let xml = std::str::from_utf8(&bytes).ok()?;
                    chart::Summary::read(xml, odt.odf_options().xml_limits_value()).ok()
                })
                .unwrap_or_default();
            r.chart.get_or_init(|| summary);
        }
        Ok(())
    }

    pub(super) fn value<'a>(
        &'a self,
        view: PartsView<'a>,
        kind: Kind,
        i: u32,
        key: usize,
    ) -> Option<Value<'a>> {
        let (object, resource) = self.entry(kind, i)?;
        let frame = view.objects().nth(object)?;
        match key {
            0 => frame.name().map(Value::Text),
            1 => super::parts::length(frame.width().as_deref()),
            2 => super::parts::length(frame.height().as_deref()),
            9 if kind == Kind::Chart => frame.frame_node()?.frame_alt().map(Value::Text),
            _ if kind == Kind::Chart => resource.chart.get()?.value(key),
            3 => Some(Value::Text("ole".into())),
            4 if !resource.media.is_empty() => Some(Value::Text(resource.media.as_str().into())),
            5 => i64::try_from(resource.size?).ok().map(Value::Int),
            _ => None,
        }
    }
}

impl Node<'_> {
    fn embedded(&self, i: u32) -> Result<(EmbeddedObject<'_>, &Resource)> {
        let parts = self.odt.parts()?;
        let missing = || refusal(Code::PathNotFound, "the embedded object is gone");
        let (object, resource) = parts.objects.entry(self.kind, i).ok_or_else(missing)?;
        let frame = parts
            .view(self.odt.body()?)
            .objects()
            .nth(object)
            .ok_or_else(missing)?;
        Ok((frame, resource))
    }

    pub(super) fn object_content(&self, i: u32) -> Result<Option<crate::extract::Content>> {
        let (_, resource) = self.embedded(i)?;
        let path = &resource.path;
        let (bytes, name) = if resource.size.is_some() {
            let Some(bytes) = self.odt.member(path)? else {
                return Ok(None);
            };
            (bytes, path.clone())
        } else {
            let bytes = self
                .odt
                .package()?
                .embedded_subdocument(path)
                .map_err(core_error)?;
            let ext = match resource.media.as_str() {
                ODF_CHART | ODF_CHART_TEMPLATE => "odc",
                "application/vnd.oasis.opendocument.spreadsheet" => "ods",
                "application/vnd.oasis.opendocument.text" => "odt",
                "application/vnd.oasis.opendocument.presentation" => "odp",
                "application/vnd.oasis.opendocument.graphics" => "odg",
                _ => "zip",
            };
            (bytes, format!("{path}.{ext}"))
        };
        Ok(Some(crate::extract::Content::new(bytes, Some(&name))))
    }

    pub(super) fn object_frame(&self) -> Result<litchi_odt::body::NodeId> {
        let Some(Part::Object(i)) = self.part() else {
            return Err(refusal(
                Code::UnsupportedCapability,
                "select an embedded object or chart to remove",
            ));
        };
        let (object, _) = self.embedded(i)?;
        let frame = object.frame_node().ok_or_else(|| {
            refusal(
                Code::UnsupportedCapability,
                "the object has no separate frame in the body. Remove it in Writer",
            )
        })?;
        Ok(frame.id())
    }
}
