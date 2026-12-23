//! Chart parts of a worksheet, found from its object links and the manifest.

use super::{FamilyResult, SourceBackedSpreadsheet, Workbook};
use crate::worksheet::codec::objects::is_chart;
use litchi_odf_common::{
    core::Manifest,
    package::{is_linked_href, resolve_package_path},
};

impl Workbook {
    /// The `content.xml` path of each chart on a zero-based sheet, in
    /// document order. An inline chart has no path. Chart parts are not read.
    ///
    /// # Errors
    /// Returns an error when the package metadata is invalid.
    pub fn chart_paths(&self, sheet: usize) -> FamilyResult<Vec<Option<String>>> {
        let links = self.layout_index().object_links(sheet);
        if links.is_empty() {
            return Ok(Vec::new());
        }
        let package = self.inner.package.package().package()?;
        Ok(paths(links, package.manifest()))
    }
}

impl SourceBackedSpreadsheet {
    /// The `content.xml` path of each chart on a zero-based sheet, in
    /// document order. An inline chart has no path. Chart parts are not read.
    ///
    /// # Errors
    /// Returns an error when the backing source has changed.
    pub fn chart_paths(&self, sheet: usize) -> FamilyResult<Vec<Option<String>>> {
        let links = self.layout_index()?.object_links(sheet);
        if links.is_empty() {
            return Ok(Vec::new());
        }
        Ok(paths(links, self.package.manifest()?))
    }
}

// A link that names no package path is not a chart, and must not hide the
// other charts of the sheet.
#[inline(never)]
fn paths(links: &[Option<String>], manifest: &Manifest) -> Vec<Option<String>> {
    let mut out = Vec::new();
    for link in links {
        let Some(href) = link else {
            out.push(None);
            continue;
        };
        if href.is_empty() || is_linked_href(href) {
            continue;
        }
        let Ok(mut path) = resolve_package_path(href) else {
            continue;
        };
        let length = path.len();
        path.push('/');
        if manifest
            .get_media_type(&path)
            .or_else(|| manifest.get_media_type(&path[..length]))
            .is_some_and(is_chart)
        {
            path.push_str("content.xml");
            out.push(Some(path));
        }
    }
    out
}
