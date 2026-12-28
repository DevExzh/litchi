//! Add shading by table after all required commands have been selected.
use super::{Out, history, warn};
use crate::format::docx::setters::character;
use crate::transaction::SemanticLimits;
use crate::{Key, Props};
use litchi_docx::properties::Shading as Value;

#[derive(Default)]
pub(super) struct Shading {
    tables: Vec<Table>,
    buffered: usize,
}

#[derive(Default)]
struct Table {
    index: usize,
    cells: Vec<(String, Value)>,
    omitted: bool,
}

impl Shading {
    // Save the small typed value as the layout reader visits the cell. No
    // second scan of the table is needed just to recover its colors.
    pub(super) fn note(&mut self, index: usize, path: &str, value: Value) {
        if self.tables.last().is_none_or(|t| t.index != index) {
            self.tables.push(Table {
                index,
                ..Table::default()
            });
        }
        let Some(table) = self.tables.last_mut() else {
            return;
        };
        if table.omitted {
            return;
        }
        // Even an empty table reserves CELL_BYTES per cell in the replay
        // estimate. Each standalone set keeps that table twice.
        let limits = SemanticLimits::default();
        let count = table.cells.len() + 1;
        if self.buffered == limits.max_operations()
            || count * count * (2 * history::CELL_BYTES) > limits.max_snapshot_bytes()
        {
            self.buffered -= table.cells.len();
            table.cells = Vec::new();
            table.omitted = true;
            return;
        }
        table.cells.push((path.to_owned(), value));
        self.buffered += 1;
    }

    pub(super) fn emit(self, out: &mut Out) {
        if self.tables.is_empty() {
            return;
        }
        let mut fits = history::room_for_tables(out);
        for table in self.tables {
            let start = out.items.len();
            for (path, value) in table.cells {
                let props =
                    Props::new().with(Key::wire("shd"), character::shading(value).to_string());
                out.set(&path, props);
            }
            if table.omitted || !fits(&out.items[start..], &mut out.docx_tables.shading_displaced) {
                out.items.truncate(start);
                warn(
                    out,
                    format!(
                        "dump skipped cell shading at /body/tbl[{}] to fit the replay limits",
                        table.index
                    ),
                );
            }
        }
    }
}

#[test]
fn a_larger_story_import_cannot_displace_cell_shading() {
    use crate::tests::{content_type, minimal_ooxml};
    let row = r#"<w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr><w:p/></w:tc></w:tr>"#;
    // The smaller table fits only without the extra block. The larger
    // table exceeds the budget even on its own, so the block can stay.
    for (rows, expected) in [(614, 614), (700, 0)] {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>{}</w:tbl><w:p>{}<w:r><w:t>tag</w:t></w:r></w:p></w:body></w:document>"#,
            row.repeat(rows),
            format!(
                r#"<w:smartTag w:uri="{}" w:element="e"/>"#,
                "a".repeat(4096)
            )
            .repeat(800),
        );
        let file = crate::open_bytes(minimal_ooxml(
            "word/document.xml",
            content_type::DOCX,
            xml.as_bytes(),
            None,
        ))
        .unwrap();
        for selection in [Some(0), Some(usize::MAX)] {
            let dump = file.dump_with(true, selection).unwrap();
            let shaded = dump
                .items()
                .iter()
                .filter_map(|i| i.props.as_ref())
                .filter(|p| p.get(Key::wire("shd")).is_some())
                .count();
            assert_eq!(shaded, expected, "{selection:?}");
            assert_eq!(
                dump.items().last().unwrap().command == "import",
                rows == 700 && selection == Some(usize::MAX)
            );
        }
    }
}
