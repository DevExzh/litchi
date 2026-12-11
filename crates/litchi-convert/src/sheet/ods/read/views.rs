//! Per-workbook and per-sheet display settings in Calc's configuration maps.

use super::*;
use std::collections::HashMap;

struct Fields<'a>(HashMap<&'a str, Node<'a, 'a>>);

impl<'a> Fields<'a> {
    fn new(parent: Node<'a, 'a>) -> Self {
        Self(
            parent
                .children()
                .filter(|n| n.has_tag_name((CONFIGNS, "config-item")))
                .filter_map(|n| Some((n.raw.attribute((CONFIGNS, "name"))?, n)))
                .collect(),
        )
    }

    fn field(&self, key: &str, types: &[&str]) -> Option<Node<'a, 'a>> {
        self.0.get(key).copied().filter(|n| {
            n.raw
                .attribute((CONFIGNS, "type"))
                .is_some_and(|v| types.contains(&v))
        })
    }

    fn accept(n: Node<'a, 'a>) {
        n.consumed();
        n.attribute((CONFIGNS, "name"));
        n.attribute((CONFIGNS, "type"));
    }

    fn number(&self, key: &str) -> Option<u32> {
        let n = self.field(key, &["short", "int", "long"])?;
        let value = n.text()?.parse().ok()?;
        Self::accept(n);
        Some(value)
    }

    fn flag(&self, key: &str) -> Option<bool> {
        let n = self.field(key, &["boolean"])?;
        let v = match n.text()? {
            "true" | "1" => true,
            "false" | "0" => false,
            _ => return None,
        };
        Self::accept(n);
        Some(v)
    }

    fn display(&self, sheets: &mut [Sheet]) {
        let grid = self.flag("ShowGrid");
        let headers = self.flag("HasColumnRowHeaders");
        let zeros = self.flag("ShowZeroValues");
        let formulas = self.flag("ShowFormulas");
        let zoom = self
            .field("ZoomValue", &["int", "short", "long"])
            .and_then(|n| {
                let zoom = n
                    .text()?
                    .parse::<u16>()
                    .ok()
                    .filter(|z| (10..=400).contains(z))?;
                Self::accept(n);
                Some(zoom)
            });
        for sheet in sheets {
            let v = &mut sheet.view;
            if let Some(grid) = grid {
                v.gridlines = grid;
            }
            if let Some(headers) = headers {
                v.headers = headers;
            }
            if let Some(zeros) = zeros {
                v.zeros = zeros;
            }
            if let Some(formulas) = formulas {
                v.formulas = formulas;
            }
            if zoom.is_some() {
                v.zoom = zoom;
            }
        }
    }
}

pub(super) fn read(
    doc: &crate::shared::odf::read::Document<'_>,
    book: &mut Workbook,
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    for config in doc.descendants().filter(|n| {
        n.has_tag_name((CONFIGNS, "config-item-set"))
            && n.raw.attribute((CONFIGNS, "name")) == Some("ooo:configuration-settings")
    }) {
        config.consumed().attribute((CONFIGNS, "name"));
        Fields::new(config).display(&mut book.sheets);
    }
    if let Some(views) = doc.descendants().find(|n| {
        n.has_tag_name((CONFIGNS, "config-item-map-indexed"))
            && n.raw.attribute((CONFIGNS, "name")) == Some("Views")
    }) && let Some(view) = child(views, CONFIGNS, "config-item-map-entry")
    {
        views.consumed().attribute((CONFIGNS, "name"));
        if let Some(set) = views.parent().filter(|p| {
            p.has_tag_name((CONFIGNS, "config-item-set"))
                && p.raw.attribute((CONFIGNS, "name")) == Some("ooo:view-settings")
        }) {
            set.consumed().attribute((CONFIGNS, "name"));
        }
        let fields = Fields::new(view);
        fields.display(&mut book.sheets);
        if let Some(active) = fields.field("ActiveTable", &["string"])
            && let Some(i) = book
                .sheets
                .iter()
                .position(|s| Some(s.name.as_str()) == active.text())
        {
            Fields::accept(active);
            book.active_sheet = i;
        }
        if let Some(tabs) = view.children().find(|n| {
            n.has_tag_name((CONFIGNS, "config-item-map-named"))
                && n.raw.attribute((CONFIGNS, "name")) == Some("Tables")
        }) {
            tabs.consumed().attribute((CONFIGNS, "name"));
            for tab in tabs
                .children()
                .filter(|n| n.has_tag_name((CONFIGNS, "config-item-map-entry")))
            {
                let Some((i, s)) =
                    book.sheets.iter_mut().enumerate().find(|(_, s)| {
                        Some(s.name.as_str()) == tab.raw.attribute((CONFIGNS, "name"))
                    })
                else {
                    continue;
                };
                tab.consumed().attribute((CONFIGNS, "name"));
                let f = Fields::new(tab);
                f.display(std::slice::from_mut(s));
                let (h, v) = (
                    f.number("HorizontalSplitMode").unwrap_or(0),
                    f.number("VerticalSplitMode").unwrap_or(0),
                );
                if h == 2 || v == 2 {
                    s.view.pane = Some(Pane::Frozen {
                        rows: if v == 2 {
                            f.number("VerticalSplitPosition").unwrap_or(0)
                        } else {
                            0
                        },
                        columns: if h == 2 {
                            f.number("HorizontalSplitPosition").unwrap_or(0)
                        } else {
                            0
                        },
                        top_row: f.number("PositionBottom").unwrap_or(0),
                        left_column: f.number("PositionRight").unwrap_or(0),
                    });
                }
                if !matches!(h, 0 | 2) || !matches!(v, 0 | 2) {
                    rec.dropped(
                        Category::SheetViews,
                        Location::Sheet { sheet: i },
                        Reason::NotYetSupported,
                    )?;
                }
                s.view.top_row = f.number("PositionTop").unwrap_or(0);
                s.view.left_column = f.number("PositionLeft").unwrap_or(0);
                let (x, y) = (f.number("CursorPositionX"), f.number("CursorPositionY"));
                if x.is_some() || y.is_some() {
                    s.view.active_cell = Some((y.unwrap_or(0), x.unwrap_or(0)));
                }
                s.view.selected = i == book.active_sheet;
            }
        }
    }
    for (i, s) in book.sheets.iter().enumerate() {
        let v = &s.view;
        if target == FileFormat::Xlsb
            && (!v.headers
                || !v.gridlines
                || !v.zeros
                || v.formulas
                || v.zoom.is_some_and(|z| z != 100)
                || v.top_row != 0
                || v.left_column != 0
                || v.active_cell.is_some_and(|c| c != (0, 0))
                || book.active_sheet != 0)
        {
            rec.degraded(
                Category::SheetViews,
                Location::Sheet { sheet: i },
                Reason::NotYetSupported,
            )?;
        }
    }
    Ok(())
}
