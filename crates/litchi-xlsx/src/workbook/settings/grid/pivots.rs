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
        reports::cache_sources(bytes, &mut |cache| self.cache_range(cache)).map_err(|e| match e {
            crate::Error::Refused(_) => e,
            _ => unsupported("cannot read pivot cache source"),
        })
    }

    fn cache_range(self, cache: &reports::Cache) -> Result<()> {
        let bad = || unsupported("cannot resolve pivot cache source");
        let ctx = self.context.ok_or_else(bad)?;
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
        if let Some(reference) = &cache.source_ref {
            let sheet = cache.source_worksheet.as_deref().ok_or_else(bad)?;
            if !crate::sheet::equivalent(sheet, selected) {
                return Ok(());
            }
            let (r, c, s, d) = text::parse_range(reference).ok_or_else(bad)?;
            // A cell shift leaves whole rows and columns in place.
            if (r == 0 && s + 1 == litchi_sheet::ROWS) || (c == 0 && d + 1 == litchi_sheet::COLUMNS)
            {
                return Ok(());
            }
            return self.check_pivot(Rect::at(r, c, s + 1, d + 1).map_err(|_| bad())?, reason);
        }
        let name = cache.source_name.as_deref().ok_or_else(bad)?;
        let mut found = false;
        for entry in ctx
            .book
            .defined_names()
            .iter()
            .filter(|n| crate::sheet::equivalent(&n.name, name))
        {
            let expr = text::parse(&entry.reference).map_err(|_| bad())?;
            let Expr::Reference(ref r) = expr else {
                // A name computed exclusively from other sheets, e.g.
                // OFFSET(Other!$A$1,...), cannot address this grid.
                let mut remote = false;
                let mut unknown = false;
                expr.walk(&mut |node| match node {
                    Expr::Reference(r) => match &r.scope {
                        SheetScope::Sheet(name) if !crate::sheet::equivalent(name, selected) => {
                            remote = true
                        },
                        _ => unknown = true,
                    },
                    Expr::Name(_)
                    | Expr::Structured(_)
                    | Expr::Call(litchi_sheet::formula::Function::Custom(_), _) => unknown = true,
                    _ => {},
                });
                if !remote
                    || unknown
                    || crate::raw::formula::has_dynamic_reference(&entry.reference)
                {
                    return Err(bad());
                }
                found = true;
                continue;
            };
            let SheetScope::Sheet(sheet) = &r.scope else {
                return Err(bad());
            };
            let (a, b) = match r.target {
                Target::Cell(a) => (a, a),
                Target::Area(a, b) => (a, b),
                Target::Columns(..) | Target::Rows(..) => {
                    found = true;
                    continue;
                },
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
            order: None,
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

#[test]
fn pivot_cache_checks_each_local_consolidation_source() {
    let package = crate::Package::from_bytes(include_bytes!(
        "../../../../../../test-data/ooxml/defined-names/chart-usershape.xlsx"
    ))
    .unwrap();
    let ctx = super::markup::Context {
        order: None,
        book: package.workbook_ref(),
        index: 0,
        catalog: vec!["Data", "Other"],
    };
    let shift = Shift {
        context: Some(&ctx),
        live: &[],
        cuts: &[],
        band: Some(Rect::from_a1("B3").unwrap()),
        first_cut: 2,
        at: 2,
        count: 1,
        rows: true,
        insert: false,
    };
    let check = |kind: &str, source: &str| {
        let xml = format!(
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="{kind}">{source}</cacheSource></pivotCacheDefinition>"#
        );
        shift.pivot_source(xml.as_bytes())
    };
    for kind in ["external", "scenario"] {
        check(kind, "").unwrap();
    }
    for area in ["A:C", "1:6"] {
        check(
            "worksheet",
            &format!(r#"<worksheetSource ref="{area}" sheet="Data"/>"#),
        )
        .unwrap();
    }
    let parts = r#"<consolidation><rangeSets count="2"><rangeSet ref="A1:B9" sheet="Other"/><rangeSet ref="C1:D6" sheet="Data"/></rangeSets></consolidation>"#;
    check("consolidation", parts).unwrap();
    for bad in ["A1:C6", "?"] {
        assert!(check("consolidation", &parts.replace("C1:D6", bad)).is_err());
    }
    assert!(check("consolidation", "").is_err());
}

#[test]
fn computed_cache_name_must_have_only_remote_inputs() {
    let package = crate::Package::from_bytes(include_bytes!(
        "../../../../../../test-data/ooxml/defined-names/chart-usershape.xlsx"
    ))
    .unwrap();
    let mut edit = package.edit_opc().unwrap();
    edit.update(|opc| {
        let part = opc.get_part_mut(&litchi_opc::PackURI::new("/xl/workbook.xml")?)?;
        let xml = std::str::from_utf8(part.blob())
            .unwrap()
            .replace("Other!$A$1", "OFFSET(Other!$A$1,0,0,COUNTA(Other!$A:$A),3)");
        part.set_blob(xml.into_bytes());
        Ok(())
    })
    .unwrap();
    let package = edit.commit().unwrap().into_package();
    for index in 0..2 {
        let ctx = super::markup::Context {
            order: None,
            book: package.workbook_ref(),
            index,
            catalog: vec!["Data", "Other"],
        };
        let shift = Shift {
            context: Some(&ctx),
            live: &[],
            cuts: &[],
            band: Some(Rect::from_a1("B3").unwrap()),
            first_cut: 2,
            at: 2,
            count: 1,
            rows: true,
            insert: false,
        };
        let source=br#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource name="Label"/></cacheSource></pivotCacheDefinition>"#;
        assert_eq!(shift.pivot_source(source).is_ok(), index == 0);
    }
}
