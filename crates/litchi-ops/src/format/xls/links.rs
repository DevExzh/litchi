//! Per-snapshot merge and hyperlink ranges for the optional cell properties.
//! A range costs one entry even when it covers the whole worksheet.

use super::Xls;
use crate::node::Value;
use litchi_xls::hyperlinks::{Hyperlink, HyperlinkRange};
use litchi_xls::sheet_features::{Area, edit::MergeIndex};
use std::borrow::Cow;
use std::sync::OnceLock;

#[derive(Default)]
pub(super) struct Links(OnceLock<Box<[OnceLock<Metadata>]>>);

#[derive(Default)]
struct Metadata {
    links: Box<[Entry]>,
    merges: MergeIndex,
}

struct Entry {
    range: HyperlinkRange,
    through_row: u16,
    target: Option<String>,
    tooltip: Option<String>,
}

impl Entry {
    fn start(&self) -> (u16, u8) {
        (self.range.first_row(), self.range.first_column())
    }

    fn from_link(link: &Hyperlink) -> Self {
        let target = match (super::features::link_url(link), link.location()) {
            (Some(url), Some(location)) => Some(format!("{url}#{location}")),
            (Some(url), None) => Some(url.to_owned()),
            (None, Some(location)) => Some(format!("#{location}")),
            (None, None) => None,
        };
        Self {
            range: link.range(),
            through_row: link.range().last_row(),
            target,
            tooltip: link.tooltip().map(str::to_owned),
        }
    }
}

fn read(file: &Xls, index: usize) -> Option<Metadata> {
    let package = file.owner();
    let mut entries = Vec::new();
    let mut ranges = Vec::new();
    if let Some(source) = package.source_workbook() {
        let sheet = source.worksheet_by_index(index).ok()??;
        sheet
            .cell_metadata(
                &mut |link| entries.push(Entry::from_link(link)),
                Some(&mut ranges),
            )
            .ok()?;
    } else {
        let sheet = package.reader_ref().ok()?.xls_worksheet(index).ok()?;
        ranges.extend_from_slice(sheet.merged_cells());
        if package.legacy_version().is_none() {
            entries.extend(sheet.hyperlinks().iter().map(Entry::from_link));
        }
    }
    entries.sort_by_key(Entry::start);
    let mut last = 0;
    for entry in &mut entries {
        last = last.max(entry.range.last_row());
        entry.through_row = last;
    }
    Some(Metadata {
        links: entries.into_boxed_slice(),
        merges: MergeIndex::new(ranges.into_iter().map(Area::from).collect()).unwrap_or_default(),
    })
}

impl Xls {
    fn cell_metadata(&self, sheet: usize) -> Option<&Metadata> {
        // The cell's tab was resolved from this immutable catalog. Key the
        // cache by tab but address the positional reader by worksheet.
        let catalog = self.0.sheet_catalog.get()?;
        let index = catalog.get(sheet)?.parsed_worksheet_index()?;
        let sheets = self
            .0
            .links
            .0
            .get_or_init(|| (0..catalog.len()).map(|_| OnceLock::new()).collect());
        // Hyperlinks are supplemental. A link failure cannot fail an
        // unrelated cell value or change the strict hyperlink node.
        Some(sheets[sheet].get_or_init(|| read(self, index).unwrap_or_default()))
    }

    pub(super) fn cell_merge(&self, sheet: usize, at: (u32, u32)) -> Option<Area> {
        self.cell_metadata(sheet)?
            .merges
            .covering(at.0 as u16, at.1 as u16)
    }

    pub(super) fn cell_link(
        &self,
        sheet: usize,
        at: (u32, u32),
        tooltip: bool,
    ) -> Option<Value<'_>> {
        let links = &self.cell_metadata(sheet)?.links;
        if links.is_empty() {
            return None;
        }
        let row = u16::try_from(at.0).ok()?;
        let col = u8::try_from(at.1).ok()?;
        let begin = links.partition_point(|link| link.through_row < row);
        let entry = links[begin..]
            .iter()
            .take_while(|link| link.start() <= (row, col))
            .find(|link| {
                row <= link.range.last_row()
                    && (link.range.first_column()..=link.range.last_column()).contains(&col)
            })?;
        let text = if tooltip {
            entry.tooltip.as_deref()
        } else {
            entry.target.as_deref()
        }?;
        Some(Value::Text(Cow::Borrowed(text)))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::Arc;

    const MULTIPLE: &[u8] =
        include_bytes!("../../../../../test-data/ole/xls/HyperlinksOnManySheets.xls");

    fn positional(bytes: Vec<u8>) -> crate::File {
        let source = litchi_xls::SourceBackedWorkbook::from_read_at(Arc::new(
            litchi_core::OwnedSource::new(bytes),
        ))
        .unwrap();
        crate::File::Xls(Xls::from_source(source).unwrap())
    }

    fn link(file: &crate::File, path: &str) -> Option<String> {
        file.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "link")
            .map(|p| p.to_string())
    }

    #[test]
    fn only_requested_sheets_get_a_link_index_and_interleaving_keeps_it() {
        let file = positional(MULTIPLE.to_vec());
        let crate::File::Xls(xls) = &file else {
            unreachable!()
        };
        let first = file.get("/sheet[1]/A5").unwrap();
        let mut props = first.view().format().unwrap();
        assert_eq!(props.next().unwrap().key(), "type");
        assert!(xls.0.links.0.get().is_none());
        let address = props.find(|p| p.key() == "link").unwrap().to_string();
        let indexes = xls.0.links.0.get().unwrap();
        let entry = indexes[0].get().unwrap().links.as_ptr();
        assert!(indexes[1].get().is_none());
        assert!(link(&file, "/sheet[2]/A5").is_some());
        assert_eq!(link(&file, "/sheet[1]/A5").unwrap(), address);
        assert!(indexes[1].get().is_some());
        assert_eq!(indexes[0].get().unwrap().links.as_ptr(), entry);
        assert!(indexes[2].get().is_none());
    }

    #[test]
    fn a_malformed_link_is_absent_without_hiding_cells_or_neighboring_links() {
        let mut bytes = MULTIPLE.to_vec();
        // Leave framing intact but overstate the first HLink display string.
        let header = [0xb8, 1, 134, 0, 4, 0, 4, 0, 0, 0, 0, 0];
        let offset = bytes
            .windows(header.len())
            .position(|w| w == header)
            .unwrap();
        bytes[offset + 36..offset + 40].copy_from_slice(&u32::MAX.to_le_bytes());
        let original = positional(MULTIPLE.to_vec());
        let read = |file: &crate::File| {
            file.query("cell")
                .unwrap()
                .map(|node| {
                    let node = node.unwrap();
                    let props = node
                        .view()
                        .format()
                        .unwrap()
                        .filter(|p| !matches!(p.key(), "link" | "tooltip"))
                        .map(|p| p.to_string())
                        .collect::<Vec<_>>();
                    (node.path().to_string(), props)
                })
                .collect::<Vec<_>>()
        };
        for cursor_first in [false, true] {
            let file = positional(bytes.clone());
            if cursor_first {
                assert_eq!(read(&file), read(&original));
            }
            assert!(link(&file, "/sheet[1]/A5").is_none());
            let other = link(&file, "/sheet[1]/A9").unwrap();
            assert_eq!(Some(other), link(&original, "/sheet[1]/A9"));
            assert_eq!(read(&file), read(&original));
            assert!(file.get("/sheet[1]/hyperlink[1]").is_err());
        }
    }
}
