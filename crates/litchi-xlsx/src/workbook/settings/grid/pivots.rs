//! A PivotTable occupies its own worksheet and reads a separate cache source.
//! Only a shift through one of those regions needs a pivot edit.
use super::{Shift, unsupported};
use crate::{Rect, Result, pivot::reader::reports};
use litchi_sheet::formula::{Expr, SheetScope, Target, text};

impl Shift<'_> {
    fn check_pivot(self, range: Rect, reason: &'static str) -> Result<()> {
        if self.intact(range, reason).map_err(unsupported)? {
            return Err(unsupported(reason));
        }
        Ok(())
    }

    pub(super) fn pivot_location(self, bytes: &[u8]) -> Result<()> {
        let bad = || unsupported("cannot read pivot table location");
        let (area, _) = reports::extent(bytes).map_err(|_| bad())?;
        self.check_pivot(
            Rect::from_a1(&area).map_err(|_| bad())?,
            "cell shift intersects a pivot table location",
        )
    }

    pub(super) fn pivot_source(self, bytes: &[u8]) -> Result<()> {
        let bad = || unsupported("cannot resolve pivot source");
        let ctx = self.context.ok_or_else(bad)?;
        let cache = reports::cache_metadata(bytes).map_err(|_| bad())?;
        if cache.linked {
            return Ok(());
        }
        if !cache.worksheet {
            return Err(bad());
        }
        let selected = ctx.catalog[ctx.index];
        let reason = "cell shift intersects a pivot source";
        let check = |sheet: &str, range: Rect| {
            if !ctx
                .catalog
                .iter()
                .any(|s| crate::sheet::equivalent(s, sheet))
            {
                return Err(bad());
            }
            if crate::sheet::equivalent(selected, sheet) {
                self.check_pivot(range, reason)
            } else {
                Ok(())
            }
        };
        if let Some(reference) = cache.source_ref {
            return check(
                cache.source_worksheet.as_deref().ok_or_else(bad)?,
                Rect::from_a1(&reference).map_err(|_| bad())?,
            );
        }
        let name = cache.source_name.as_deref().ok_or_else(bad)?;
        let mut found = false;
        for entry in ctx
            .book
            .defined_names()
            .iter()
            .filter(|n| crate::sheet::equivalent(&n.name, name))
        {
            let Expr::Reference(ref r) = text::parse(&entry.reference).map_err(|_| bad())? else {
                return Err(bad());
            };
            let SheetScope::Sheet(sheet) = &r.scope else {
                return Err(bad());
            };
            let (a, b) = match r.target {
                Target::Cell(a) => (a, a),
                Target::Area(a, b) => (a, b),
                _ => return Err(bad()),
            };
            if !a.row_absolute || !a.column_absolute || !b.row_absolute || !b.column_absolute {
                return Err(bad());
            }
            check(
                sheet,
                Rect::at(a.row, a.column, b.row + 1, b.column + 1).map_err(|_| bad())?,
            )?;
            found = true;
        }
        if !found {
            for ws in ctx.book.sheets() {
                for part in ws.tables().map_err(|_| bad())? {
                    let table = part.table();
                    if crate::sheet::equivalent(&table.display_name, name)
                        || crate::sheet::equivalent(&table.name, name)
                    {
                        check(ws.name(), table.range().map_err(|_| bad())?)?;
                        found = true;
                    }
                }
            }
        }
        found.then_some(()).ok_or_else(bad)
    }
}

#[test]
fn named_cache_source_is_bound_to_its_actual_sheet() {
    let package = crate::Package::from_bytes(include_bytes!(
        "../../../../../../test-data/ooxml/defined-names/chart-usershape.xlsx"
    ))
    .unwrap();
    let book = package.workbook_ref();
    let check = |index, name: &str| {
        let context = super::markup::Context {
            book,
            index,
            catalog: vec!["Data", "Other"],
        };
        let shift = Shift {
            context: Some(&context),
            live: &[],
            cuts: &[],
            band: Some(Rect::from_a1("A1").unwrap()),
            first_cut: 0,
            at: 0,
            count: 1,
            rows: true,
            insert: false,
        };
        let xml = format!(
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource name="{name}"/></cacheSource></pivotCacheDefinition>"#
        );
        shift.pivot_source(xml.as_bytes())
    };
    assert!(check(0, "Label").is_ok());
    assert!(check(1, "Label").is_err());
    assert!(check(1, "Missing").is_err());
}
