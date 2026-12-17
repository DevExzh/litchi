//! Rich text formatting and table-cell edits read back through the scene
//! and the shared DrawingML text-body reader.

use litchi_core::Position;
use litchi_drawingml::text::Alignment;

use litchi_drawingml::geom::Preset;

use super::{CellFill, Rgb, ShapeFill, TextAssignment, TextProperties, TextTarget};
use crate::{Error, Package, Result};

fn deck() -> Result<Package> {
    let mut builder = crate::builder::Builder::new()?;
    builder
        .presentation()?
        .add_slide()?
        .add_text_box("alpha", 0, 0, 914_400, 914_400);
    let package = builder.build()?;
    let mut edit = package.edit()?;
    edit.add_table(
        0usize,
        &[
            vec!["a1".to_owned(), "b1".to_owned()],
            vec!["a2".to_owned(), "b2".to_owned()],
        ],
        (0, 1_000_000, 2_000_000, 600_000),
    )?;
    Ok(edit.commit()?.into_package())
}

fn slide_xml(package: &Package) -> Result<Vec<u8>> {
    let mut edit = package.edit()?;
    let part = edit.slides()?[0].part_name().clone();
    Ok(package.opc()?.get_part(&part)?.blob().to_vec())
}

fn at(index: usize) -> Position {
    Position::new(index)
}

fn run(paragraph: usize, run: usize) -> TextTarget {
    TextTarget::Run {
        shape: at(0),
        paragraph: at(paragraph),
        run: at(run),
    }
}

fn apply(package: &Package, edits: &[TextAssignment<'_>]) -> Result<(Package, usize)> {
    let mut edit = package.edit()?;
    let changed = edit.set_text_properties(0usize, edits)?;
    Ok((edit.commit()?.into_package(), changed))
}

fn contains(haystack: &[u8], needle: &str) -> bool {
    haystack
        .windows(needle.len())
        .any(|window| window == needle.as_bytes())
}

#[test]
fn run_formatting_round_trips() -> Result<()> {
    let package = deck()?;
    let properties = TextProperties::default()
        .with_bold(Some(true))
        .with_italic(Some(true))
        .with_size(Some(2_400))
        .with_color(Some(Rgb([0x1F, 0x4E, 0x79])))
        .with_font(Some("Georgia"));
    let (after, changed) = apply(&package, &[TextAssignment::new(run(0, 0), properties)])?;
    assert_eq!(changed, 1);
    let xml = slide_xml(&after)?;
    for needle in [
        "b=\"1\"",
        "i=\"1\"",
        "sz=\"2400\"",
        "<a:srgbClr val=\"1F4E79\"/>",
        "<a:latin typeface=\"Georgia\"/>",
        "<a:ea typeface=\"Georgia\"/>",
        "<a:cs typeface=\"Georgia\"/>",
    ] {
        assert!(contains(&xml, needle), "{needle}");
    }
    // Clearing restores the absence of local properties.
    let clear = TextProperties::default()
        .with_bold(None)
        .with_size(None)
        .with_color(None)
        .with_font(None);
    let (cleared, _) = apply(&after, &[TextAssignment::new(run(0, 0), clear)])?;
    let xml = slide_xml(&cleared)?;
    assert!(!contains(&xml, "b=\"1\""));
    assert!(!contains(&xml, "srgbClr val=\"1F4E79\""));
    assert!(!contains(&xml, "Georgia"));
    assert!(contains(&xml, "i=\"1\""));
    Ok(())
}

#[test]
fn table_cells_refuse_text_frame_wrap() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    for wrap in [Some(litchi_drawingml::text::Wrap::None), None] {
        let properties = TextProperties::default().with_text_frame(super::TextFrameFormat {
            wrap: Some(wrap),
            ..Default::default()
        });
        let error = edit
            .set_text_properties(0usize, &[TextAssignment::new(target, properties)])
            .expect_err("cell wrapping is read-only");
        assert_eq!(
            error.refusal().unwrap().kind(),
            litchi_core::edit::RefusalKind::UnsupportedProperty
        );
    }
    assert_eq!(
        slide_xml(&edit.commit()?.into_package())?,
        slide_xml(&package)?
    );
    Ok(())
}

#[test]
fn paragraph_text_and_alignment() -> Result<()> {
    let package = deck()?;
    let target = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    let properties = TextProperties::default()
        .with_text("one\ntwo")
        .with_align(Some(Alignment::Center));
    let (after, changed) = apply(&package, &[TextAssignment::new(target, properties)])?;
    assert_eq!(changed, 1);
    let scene_xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&scene_xml, crate::shape::Limits::DEFAULT)?;
    assert_eq!(scene.at(0)?.text(), Some("one\ntwo"));
    assert!(contains(&scene_xml, "algn=\"ctr\""));
    // An exact repeat changes nothing.
    let (_, unchanged) = apply(&after, &[TextAssignment::new(target, properties)])?;
    assert_eq!(unchanged, 0);
    Ok(())
}

#[test]
fn run_text_keeps_properties() -> Result<()> {
    let package = deck()?;
    let bold = TextProperties::default().with_bold(Some(true));
    let (bolded, _) = apply(&package, &[TextAssignment::new(run(0, 0), bold)])?;
    let text = TextProperties::default().with_text("x < y & z");
    let (after, _) = apply(&bolded, &[TextAssignment::new(run(0, 0), text)])?;
    let xml = slide_xml(&after)?;
    assert!(contains(&xml, "x &lt; y &amp; z"));
    assert!(contains(&xml, "b=\"1\""));
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    assert_eq!(scene.at(0)?.text(), Some("x < y & z"));
    Ok(())
}

#[test]
fn cell_text_and_fill() -> Result<()> {
    let package = deck()?;
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(1),
        column: at(0),
    };
    let properties = TextProperties::default()
        .with_text("changed")
        .with_fill(Some(CellFill::Rgb(Rgb([0xFF, 0xEE, 0x00]))))
        .with_bold(Some(true));
    let (after, changed) = apply(&package, &[TextAssignment::new(target, properties)])?;
    assert_eq!(changed, 1);
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    let frame = scene.at(1)?.xml()?.to_vec();
    let table = crate::table::Table::from_graphic_frame(&frame)?;
    let cell = table.cell(1, 0)?.expect("cell");
    assert_eq!(cell.text()?, "changed");
    assert_eq!(cell.fill()?, Some([0xFF, 0xEE, 0x00]));
    assert_eq!(table.cell(0, 0)?.expect("cell").fill()?, None);
    let clear = TextProperties::default().with_fill(None);
    let (cleared, _) = apply(&after, &[TextAssignment::new(target, clear)])?;
    let xml = slide_xml(&cleared)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    let frame = scene.at(1)?.xml()?.to_vec();
    let table = crate::table::Table::from_graphic_frame(&frame)?;
    assert_eq!(table.cell(1, 0)?.expect("cell").fill()?, None);
    Ok(())
}

#[test]
fn refusals_leave_the_edit_unchanged() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    let bad = [
        TextAssignment::new(run(0, 9), TextProperties::default().with_bold(Some(true))),
        TextAssignment::new(run(0, 0), TextProperties::default().with_size(Some(5))),
        TextAssignment::new(run(0, 0), TextProperties::default().with_text("a\nb")),
        TextAssignment::new(run(0, 0), TextProperties::default()),
        TextAssignment::new(
            TextTarget::Shape { shape: at(0) },
            TextProperties::default().with_fill(Some(CellFill::Rgb(Rgb([0, 0, 0])))),
        ),
        TextAssignment::new(
            TextTarget::Cell {
                shape: at(0),
                row: at(0),
                column: at(0),
            },
            TextProperties::default().with_bold(Some(true)),
        ),
    ];
    for item in bad {
        assert!(
            edit.set_text_properties(0usize, &[item]).is_err(),
            "{item:?}"
        );
    }
    let commit = edit.commit()?;
    assert!(!commit.diagnostics().changed());
    assert!(matches!(
        package.edit()?.set_text_properties(
            0usize,
            &[TextAssignment::new(
                run(3, 0),
                TextProperties::default().with_bold(Some(true))
            )]
        ),
        Err(Error::IndexOutOfBounds { .. })
    ));
    Ok(())
}

#[test]
fn source_owner_matches_eager_owner() -> Result<()> {
    use std::sync::Arc;
    let bytes = deck()?.to_bytes()?;
    let properties = TextProperties::default().with_bold(Some(true));
    let edits = [
        TextAssignment::new(run(0, 0), properties),
        TextAssignment::new(
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
            properties.with_align(Some(Alignment::Right)),
        ),
    ];
    let eager = Package::from_bytes(&bytes)?;
    let (eager, _) = apply(&eager, &edits)?;
    let source =
        crate::source::Package::from_read_at(Arc::new(litchi_core::OwnedSource::new(bytes)))?;
    let mut edit = source.edit()?;
    assert_eq!(edit.set_text_properties(Position::new(0), &edits)?, 2);
    let (after, patch) = edit.commit()?.into_parts();
    assert!(!patch.is_noop());
    let reopened = Package::from_bytes(&after.to_bytes()?)?;
    assert_eq!(slide_xml(&reopened)?, slide_xml(&eager)?);
    assert_eq!(
        after.apply(&patch.inverse())?.into_package().to_bytes()?,
        source.to_bytes()?
    );
    Ok(())
}

fn shape_target() -> TextTarget {
    TextTarget::Shape { shape: at(0) }
}

#[test]
fn shape_fill_and_geometry_round_trip() -> Result<()> {
    let package = deck()?;
    let before = slide_xml(&package)?;
    assert!(contains(&before, "<a:prstGeom prst=\"rect\">"));
    let properties = TextProperties::default()
        .with_shape_fill(Some(ShapeFill::Solid(Rgb([0x1E, 0x3A, 0x5F]))))
        .with_geometry(Preset::Ellipse)
        .with_bold(Some(true));
    let (after, changed) = apply(&package, &[TextAssignment::new(shape_target(), properties)])?;
    assert_eq!(changed, 1);
    let xml = slide_xml(&after)?;
    assert!(contains(
        &xml,
        "<a:prstGeom prst=\"ellipse\"><a:avLst/></a:prstGeom>"
    ));
    assert!(contains(
        &xml,
        "<a:solidFill><a:srgbClr val=\"1E3A5F\"/></a:solidFill></p:spPr>"
    ));
    assert!(
        !contains(&xml, "<a:noFill/></p:spPr>"),
        "the old fill is replaced"
    );
    assert!(contains(&xml, "b=\"1\""));
    // Schema order: geometry before fill, both after the transform.
    let find = |needle: &[u8]| xml.windows(needle.len()).position(|w| w == needle);
    let xfrm = find(b"</a:xfrm>").expect("transform");
    let geometry = find(b"<a:prstGeom").expect("geometry");
    let fill = find(b"<a:solidFill><a:srgbClr val=\"1E3A5F\"").expect("fill");
    assert!(xfrm < geometry && geometry < fill);

    // The same assignments again change nothing.
    let (_, unchanged) = apply(&after, &[TextAssignment::new(shape_target(), properties)])?;
    assert_eq!(unchanged, 0);

    // `None` writes `a:noFill`; removal deletes the local fill choice.
    let none = TextProperties::default().with_shape_fill(Some(ShapeFill::None));
    let (hidden, _) = apply(&after, &[TextAssignment::new(shape_target(), none)])?;
    assert!(contains(&slide_xml(&hidden)?, "<a:noFill/></p:spPr>"));
    let cleared = TextProperties::default().with_shape_fill(None);
    let (cleared, _) = apply(&hidden, &[TextAssignment::new(shape_target(), cleared)])?;
    let xml = slide_xml(&cleared)?;
    assert!(!contains(&xml, "<a:noFill/></p:spPr>"));
    assert!(contains(&xml, "</a:prstGeom></p:spPr>"));
    Ok(())
}

#[test]
fn shape_properties_refuse_other_targets() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    let fill = TextProperties::default().with_shape_fill(Some(ShapeFill::None));
    let geometry = TextProperties::default().with_geometry(Preset::Star5);
    for item in [
        TextAssignment::new(run(0, 0), fill),
        TextAssignment::new(
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
            geometry,
        ),
        // The table frame has no shape properties of its own.
        TextAssignment::new(TextTarget::Shape { shape: at(1) }, geometry),
    ] {
        assert!(
            edit.set_text_properties(0usize, &[item]).is_err(),
            "{item:?}"
        );
    }
    assert!(!edit.commit()?.diagnostics().changed());
    Ok(())
}

#[test]
fn source_owner_writes_shape_properties_like_the_eager_owner() -> Result<()> {
    use std::sync::Arc;
    let bytes = deck()?.to_bytes()?;
    let edits = [TextAssignment::new(
        shape_target(),
        TextProperties::default()
            .with_shape_fill(Some(ShapeFill::Solid(Rgb([0xFF, 0x00, 0x00]))))
            .with_geometry(Preset::RoundRect),
    )];
    let eager = Package::from_bytes(&bytes)?;
    let (eager, _) = apply(&eager, &edits)?;
    let source =
        crate::source::Package::from_read_at(Arc::new(litchi_core::OwnedSource::new(bytes)))?;
    let mut edit = source.edit()?;
    assert_eq!(edit.set_text_properties(Position::new(0), &edits)?, 1);
    let (after, patch) = edit.commit()?.into_parts();
    let reopened = Package::from_bytes(&after.to_bytes()?)?;
    assert_eq!(slide_xml(&reopened)?, slide_xml(&eager)?);
    assert_eq!(
        after.apply(&patch.inverse())?.into_package().to_bytes()?,
        source.to_bytes()?
    );
    Ok(())
}

#[test]
fn run_spans_split_runs_and_format_only_the_span() -> Result<()> {
    let package = deck()?;
    let span = |start, end| TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start,
        end,
    };
    // "alpha" → "al" + bold "pha"; the parts keep the run's markup.
    let bold = TextProperties::default().with_bold(Some(true));
    let (after, changed) = apply(&package, &[TextAssignment::new(span(2, 5), bold)])?;
    assert_eq!(changed, 1);
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    assert_eq!(scene.at(0)?.text(), Some("alpha"));
    assert!(
        contains(&xml, ">al</a:t></a:r><a:r><a:rPr"),
        "{}",
        String::from_utf8_lossy(&xml)
    );
    assert!(contains(&xml, "b=\"1\""));
    // A middle span with replacement text: three runs.
    let text = TextProperties::default()
        .with_text("L & P")
        .with_italic(Some(true));
    let (after, _) = apply(&package, &[TextAssignment::new(span(1, 4), text)])?;
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    assert_eq!(scene.at(0)?.text(), Some("aL & Pa"));
    assert!(contains(&xml, "L &amp; P"));
    // Edits apply in order: later spans address the runs a split made.
    let (after, changed) = apply(
        &package,
        &[
            TextAssignment::new(span(3, 4), bold),
            TextAssignment::new(
                span(0, 1),
                TextProperties::default().with_italic(Some(true)),
            ),
        ],
    )?;
    assert_eq!(changed, 2);
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    assert_eq!(scene.at(0)?.text(), Some("alpha"));
    // Empty, out-of-range and off-boundary spans are refused.
    for (start, end) in [(2, 2), (4, 9)] {
        assert!(apply(&package, &[TextAssignment::new(span(start, end), bold)]).is_err());
    }
    Ok(())
}

/// A field's cached result takes run text; one without an `a:t` gains one after
/// its properties.
#[test]
fn field_results_take_run_text() -> Result<()> {
    let text = TextProperties::default().with_text("7");
    let field =
        br#"<a:fld id="{1}" type="slidenum"><a:rPr lang="en-US"/><a:t>&lt;#&gt;</a:t></a:fld>"#;
    let rewritten = super::text_format::rewrite_run(field, &text, Some("7"))?;
    assert_eq!(
        rewritten,
        br#"<a:fld id="{1}" type="slidenum"><a:rPr lang="en-US"/><a:t>7</a:t></a:fld>"#
    );
    let bare = br#"<a:fld id="{1}" type="slidenum"><a:rPr lang="en-US"/></a:fld>"#;
    let rewritten = super::text_format::rewrite_run(bare, &text, Some("7"))?;
    assert_eq!(
        rewritten,
        br#"<a:fld id="{1}" type="slidenum"><a:rPr lang="en-US"/><a:t>7</a:t></a:fld>"#
    );
    assert!(super::text_format::rewrite_run(b"<a:br/>", &text, Some("7")).is_err());
    Ok(())
}

/// Table-cell runs take run text and spans as shape runs do, and the cell's
/// text body reads with the positions they address.
#[test]
fn cell_runs_and_spans_edit_one_run() -> Result<()> {
    let package = deck()?;
    let cell = |run| TextTarget::CellRun {
        shape: at(1),
        row: at(1),
        column: at(1),
        paragraph: at(0),
        run: at(run),
    };
    let text = TextProperties::default().with_text("B2");
    let (after, changed) = apply(&package, &[TextAssignment::new(cell(0), text)])?;
    assert_eq!(changed, 1);
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    let frame = scene.at(1)?.xml()?.to_vec();
    let table = crate::table::Table::from_graphic_frame(&frame)?;
    assert_eq!(table.cell(1, 1)?.expect("cell").text()?, "B2");
    assert_eq!(table.cell(0, 1)?.expect("cell").text()?, "b1");
    let body = table.cell(1, 1)?.expect("cell").text_body()?.expect("body");
    assert_eq!(body.paragraphs[0].runs[0].text, "B2");
    // A span splits the cell's run and formats only itself.
    let span = TextTarget::CellRunSpan {
        shape: at(1),
        row: at(0),
        column: at(0),
        paragraph: at(0),
        run: at(0),
        start: 1,
        end: 2,
    };
    let bold = TextProperties::default()
        .with_text("ONE")
        .with_bold(Some(true));
    let (after, _) = apply(&package, &[TextAssignment::new(span, bold)])?;
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    let frame = scene.at(1)?.xml()?.to_vec();
    let table = crate::table::Table::from_graphic_frame(&frame)?;
    let body = table.cell(0, 0)?.expect("cell").text_body()?.expect("body");
    let runs: Vec<&str> = body.paragraphs[0]
        .runs
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert_eq!(runs, ["a", "ONE"]);
    // Out-of-range runs, line breaks and a non-table shape are refused.
    assert!(apply(&package, &[TextAssignment::new(cell(4), text)]).is_err());
    let broken = TextProperties::default().with_text("a\nb");
    assert!(apply(&package, &[TextAssignment::new(cell(0), broken)]).is_err());
    let not_a_table = TextTarget::CellRun {
        shape: at(0),
        row: at(0),
        column: at(0),
        paragraph: at(0),
        run: at(0),
    };
    assert!(apply(&package, &[TextAssignment::new(not_a_table, text)]).is_err());
    Ok(())
}

/// A notes page's shapes take the same run edits as a slide's.
#[test]
fn notes_pages_take_run_edits() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    assert!(edit.set_notes_text(0usize, "Speaker draft")?);
    let package = edit.commit()?.into_package();
    let notes = package.notes()?.expect("notes");
    let note = notes.slides().first().expect("note").clone();
    let scene = crate::shape::Scene::read(note.xml(), crate::shape::Limits::DEFAULT)?;
    let (index, _) = (0..scene.len())
        .map(|index| (index, scene.at(index)))
        .find(|(_, shape)| {
            shape
                .as_ref()
                .is_ok_and(|shape| shape.text() == Some("Speaker draft"))
        })
        .expect("the notes body");
    let span = TextTarget::RunSpan {
        shape: at(index),
        paragraph: at(0),
        run: at(0),
        start: 8,
        end: 13,
    };
    let mut edit = package.edit()?;
    let changed = edit.set_notes_text_properties(
        0usize,
        &[TextAssignment::new(
            span,
            TextProperties::default()
                .with_text("final")
                .with_italic(Some(true)),
        )],
    )?;
    assert_eq!(changed, 1);
    let (after, patch) = edit.commit()?.into_parts();
    let notes_text = |package: &Package| -> Result<Option<String>> {
        let notes = package.notes()?.expect("notes");
        let note = notes.slides().first().expect("note");
        let scene = crate::shape::Scene::read(note.xml(), crate::shape::Limits::DEFAULT)?;
        Ok(scene.at(index)?.text().map(str::to_owned))
    };
    assert_eq!(notes_text(&after)?.as_deref(), Some("Speaker final"));
    assert_eq!(
        notes_text(&after.apply(&patch.inverse())?.into_package())?.as_deref(),
        Some("Speaker draft")
    );
    // A slide without notes refuses.
    let mut edit = deck()?.edit()?;
    assert!(
        edit.set_notes_text_properties(
            0usize,
            &[TextAssignment::new(
                span,
                TextProperties::default().with_bold(Some(true))
            )]
        )
        .is_err()
    );
    Ok(())
}

#[test]
fn cell_theme_fill_anchor_and_insets_round_trip() -> Result<()> {
    use super::CellMargin;
    use litchi_drawingml::color::Scheme;
    use litchi_drawingml::text::Anchor;
    let package = deck()?;
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(1),
    };
    let properties = TextProperties::default()
        .with_fill(Some(CellFill::Scheme(Scheme::Accent1)))
        .with_cell_anchor(Some(Anchor::Center))
        .with_cell_margin(CellMargin::Left, Some(91_440))
        .with_cell_margin(CellMargin::Bottom, Some(45_720));
    let (after, changed) = apply(&package, &[TextAssignment::new(target, properties)])?;
    assert_eq!(changed, 1);
    let read = |package: &Package| -> Result<crate::table::CellProperties> {
        let xml = slide_xml(package)?;
        let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
        let frame = scene.at(1)?.xml()?.to_vec();
        let table = crate::table::Table::from_graphic_frame(&frame)?;
        table.cell(0, 1)?.expect("cell").properties()
    };
    let cell = read(&after)?;
    assert_eq!(cell.fill, Some(CellFill::Scheme(Scheme::Accent1)));
    assert_eq!(cell.anchor, Some(Anchor::Center));
    assert_eq!(cell.margins, [Some(91_440), None, None, Some(45_720)]);
    assert!(contains(
        &slide_xml(&after)?,
        "<a:schemeClr val=\"accent1\"/>"
    ));
    // An exact repeat changes nothing; `none` writes an explicit no-fill.
    let (_, unchanged) = apply(&after, &[TextAssignment::new(target, properties)])?;
    assert_eq!(unchanged, 0);
    let none = TextProperties::default()
        .with_fill(Some(CellFill::None))
        .with_cell_anchor(None)
        .with_cell_margin(CellMargin::Left, None);
    let (cleared, _) = apply(&after, &[TextAssignment::new(target, none)])?;
    let cell = read(&cleared)?;
    assert_eq!(cell.fill, Some(CellFill::None));
    assert_eq!(cell.anchor, None);
    assert_eq!(cell.margins, [None, None, None, Some(45_720)]);
    // Cell-only properties refuse other targets.
    let mut edit = package.edit()?;
    assert!(
        edit.set_text_properties(
            0usize,
            &[TextAssignment::new(
                run(0, 0),
                TextProperties::default().with_cell_anchor(Some(Anchor::Top))
            )]
        )
        .is_err()
    );
    Ok(())
}

#[test]
fn underline_and_strike_round_trip() -> Result<()> {
    use litchi_drawingml::text::{Strike, Underline};
    let package = deck()?;
    let properties = TextProperties::default()
        .with_underline(Some(Underline::Double))
        .with_strike(Some(Strike::Single));
    let (after, _) = apply(&package, &[TextAssignment::new(run(0, 0), properties)])?;
    let xml = slide_xml(&after)?;
    assert!(contains(&xml, "u=\"dbl\""));
    assert!(contains(&xml, "strike=\"sngStrike\""));
    let clear = TextProperties::default()
        .with_underline(None)
        .with_strike(None);
    let (cleared, _) = apply(&after, &[TextAssignment::new(run(0, 0), clear)])?;
    assert_eq!(slide_xml(&cleared)?, slide_xml(&package)?);
    Ok(())
}

#[test]
fn row_cell_counts_match_the_row_reader() -> Result<()> {
    let package = deck()?;
    let xml = slide_xml(&package)?;
    let scene = crate::shape::owned::Scene::read(xml, crate::shape::Limits::DEFAULT)?;
    let handle = scene
        .shape(1_usize)
        .map_err(|_| Error::Invalid("selector".into()))?
        .expect("table frame");
    let table = handle.table()?;
    let counts = table.row_cell_counts()?;
    let rows: Vec<usize> = table
        .rows()?
        .into_iter()
        .map(|row| row.cell_count())
        .collect();
    assert_eq!(counts, rows);
    assert_eq!(counts, [2, 2]);
    Ok(())
}

#[test]
fn cell_contents_match_the_cell_readers() -> Result<()> {
    let package = deck()?;
    let xml = slide_xml(&package)?;
    let scene = crate::shape::owned::Scene::read(xml, crate::shape::Limits::DEFAULT)?;
    let handle = scene
        .shape(1_usize)
        .map_err(|_| Error::Invalid("selector".into()))?
        .expect("table frame");
    let table = handle.table()?;
    let mut expected = Vec::new();
    for row in table.rows()? {
        let mut cells = Vec::new();
        for cell in row.cells()? {
            cells.push((cell.properties()?, cell.text_body()?));
        }
        expected.push(cells);
    }
    assert_eq!(table.cell_contents()?, expected);
    assert!(expected[0][0].1.is_some());
    Ok(())
}

#[test]
fn chunked_text_edits_equal_one_call_per_chunk() -> Result<()> {
    let package = deck()?;
    let bold = TextProperties::default().with_bold(Some(true));
    let italic = TextProperties::default().with_italic(Some(true));
    let first = [TextAssignment::new(run(0, 0), bold)];
    let second = [
        TextAssignment::new(run(0, 0), italic),
        TextAssignment::new(
            TextTarget::Cell {
                shape: at(1),
                row: at(0),
                column: at(0),
            },
            bold,
        ),
    ];
    let mut one = package.edit()?;
    one.set_text_properties(0usize, &first)?;
    one.set_text_properties(0usize, &second)?;
    let expected = slide_xml(&one.commit()?.into_package())?;
    let mut chunked = package.edit()?;
    assert_eq!(
        chunked.set_text_property_chunks(0usize, &[&first[..], &second[..]])?,
        3
    );
    assert_eq!(slide_xml(&chunked.commit()?.into_package())?, expected);
    let mut empty = package.edit()?;
    assert_eq!(empty.set_text_property_chunks(0usize, &[])?, 0);
    let too_many = vec![TextAssignment::new(run(0, 0), bold); 257];
    assert!(
        empty
            .set_text_property_chunks(0usize, &[&too_many])
            .is_err()
    );
    Ok(())
}

#[test]
fn batched_paragraph_and_cell_edits_equal_one_edit_at_a_time() -> Result<()> {
    // Paragraph, run and cell edits of one shape are staged on their own spans
    // and spliced once; the result is the sequential one.
    let package = deck()?;
    let paragraph = |index: usize| TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(index),
    };
    let cell = |row: usize, column: usize| TextTarget::CellParagraph {
        shape: at(1),
        row: at(row),
        column: at(column),
        paragraph: at(0),
    };
    let edits = [
        TextAssignment::new(run(0, 0), TextProperties::default().with_bold(Some(true))),
        TextAssignment::new(
            paragraph(0),
            TextProperties::default().with_align(Some(Alignment::Center)),
        ),
        // A whole-shape edit after the paragraph edits sees them.
        TextAssignment::new(
            TextTarget::Shape { shape: at(0) },
            TextProperties::default().with_italic(Some(true)),
        ),
        TextAssignment::new(run(0, 0), TextProperties::default().with_size(Some(2_000))),
        TextAssignment::new(cell(0, 0), TextProperties::default().with_bold(Some(true))),
        TextAssignment::new(cell(1, 1), TextProperties::default().with_text("changed")),
        TextAssignment::new(
            cell(0, 0),
            TextProperties::default().with_italic(Some(true)),
        ),
    ];
    let (batched, changed) = apply(&package, &edits)?;
    assert_eq!(changed, edits.len());
    let mut sequential = package;
    for edit in &edits {
        sequential = apply(&sequential, std::slice::from_ref(edit))?.0;
    }
    assert_eq!(slide_xml(&batched)?, slide_xml(&sequential)?);
    Ok(())
}

#[test]
fn per_edit_changes_equal_one_edit_at_a_time() -> Result<()> {
    // The per-edit changes of a chunked batch are the changes its edits report
    // applied one after the other, on both owners.
    let package = deck()?;
    let cell = |row: usize, column: usize| TextTarget::Cell {
        shape: at(1),
        row: at(row),
        column: at(column),
    };
    let cell_paragraph = |row: usize, column: usize| TextTarget::CellParagraph {
        shape: at(1),
        row: at(row),
        column: at(column),
        paragraph: at(0),
    };
    let bold = TextProperties::default().with_bold(Some(true));
    let fill = TextProperties::default().with_fill(Some(CellFill::Rgb(Rgb([0xFF, 0xEE, 0xCC]))));
    let edits = [
        TextAssignment::new(cell(0, 0), bold),
        // The same change again: no bytes change.
        TextAssignment::new(cell(0, 0), bold),
        TextAssignment::new(cell(0, 1), fill),
        TextAssignment::new(
            cell_paragraph(1, 0),
            TextProperties::default().with_align(Some(Alignment::Center)),
        ),
        TextAssignment::new(
            cell_paragraph(1, 1),
            TextProperties::default().with_text("b2"),
        ),
        TextAssignment::new(run(0, 0), TextProperties::default().with_italic(Some(true))),
    ];
    let mut expected = Vec::new();
    let mut sequential = deck()?;
    for edit in &edits {
        let (after, changed) = apply(&sequential, std::slice::from_ref(edit))?;
        expected.push(changed == 1);
        sequential = after;
    }
    assert_eq!(expected, [true, false, true, true, false, true]);
    let chunks: Vec<&[TextAssignment<'_>]> = edits.chunks(2).collect();
    let mut batched = package.edit()?;
    assert_eq!(
        batched.set_text_property_chunks_per_edit(0usize, &chunks)?,
        expected
    );
    assert_eq!(
        slide_xml(&batched.commit()?.into_package())?,
        slide_xml(&sequential)?
    );
    let mut empty = package.edit()?;
    assert!(
        empty
            .set_text_property_chunks_per_edit(0usize, &[])?
            .is_empty()
    );

    let source = crate::source::Package::from_read_at(std::sync::Arc::new(
        litchi_core::OwnedSource::new(deck()?.to_bytes()?),
    ))?;
    let mut edit = source.edit()?;
    assert_eq!(
        edit.set_text_property_chunks_per_edit(at(0), &chunks)?,
        expected
    );
    let mut counted = source.edit()?;
    assert_eq!(counted.set_text_property_chunks(at(0), &chunks)?, 4);
    Ok(())
}

#[test]
fn notes_chunks_equal_one_call_per_chunk() -> Result<()> {
    // One notes-part pass for every chunk.
    let package = deck()?;
    let mut edit = package.edit()?;
    assert!(edit.set_notes_text(0usize, "one")?);
    let package = edit.commit()?.into_package();
    let notes = package.notes()?.expect("notes");
    let note = notes.slides().first().expect("note").clone();
    let scene = crate::shape::Scene::read(note.xml(), crate::shape::Limits::DEFAULT)?;
    let body = (0..scene.len())
        .find(|index| {
            scene
                .at(*index)
                .is_ok_and(|shape| shape.text().is_some_and(|text| text.starts_with("one")))
        })
        .expect("the notes body");
    let paragraph = |index: usize| TextTarget::Paragraph {
        shape: at(body),
        paragraph: at(index),
    };
    let notes_run = TextTarget::Run {
        shape: at(body),
        paragraph: at(0),
        run: at(0),
    };
    let edits = [
        TextAssignment::new(
            paragraph(0),
            TextProperties::default().with_align(Some(Alignment::Right)),
        ),
        TextAssignment::new(notes_run, TextProperties::default().with_bold(Some(true))),
        TextAssignment::new(
            paragraph(0),
            TextProperties::default().with_italic(Some(true)),
        ),
        TextAssignment::new(notes_run, TextProperties::default().with_bold(Some(true))),
        TextAssignment::new(paragraph(0), TextProperties::default().with_text("one two")),
        // Unchanged after the edit before it.
        TextAssignment::new(paragraph(0), TextProperties::default().with_text("one two")),
    ];
    let chunks: Vec<&[TextAssignment<'_>]> = edits.chunks(2).collect();
    let notes_xml = |package: &Package| -> Result<Vec<u8>> {
        let notes = package.notes()?.expect("notes");
        Ok(notes.slides().first().expect("note").xml().to_vec())
    };
    let mut one = package.edit()?;
    let mut changed = 0;
    for chunk in &chunks {
        changed += one.set_notes_text_properties(0usize, chunk)?;
    }
    let expected = notes_xml(&one.commit()?.into_package())?;
    let mut chunked = package.edit()?;
    assert_eq!(
        chunked.set_notes_text_property_chunks(0usize, &chunks)?,
        changed
    );
    assert_eq!(notes_xml(&chunked.commit()?.into_package())?, expected);
    // Each edit's change, as one call per edit applied in order reports it.
    let mut sequential = package.edit()?;
    let mut changes = Vec::new();
    for edit in &edits {
        changes
            .push(sequential.set_notes_text_properties(0usize, std::slice::from_ref(edit))? == 1);
    }
    assert_eq!(changes.last(), Some(&false));
    let mut reported = package.edit()?;
    assert_eq!(
        reported.set_notes_text_property_chunks_per_edit(0usize, &chunks)?,
        changes
    );
    // A slide without notes refuses.
    let mut edit = deck()?.edit()?;
    assert!(
        edit.set_notes_text_property_chunks(0usize, &chunks)
            .is_err()
    );
    Ok(())
}

#[test]
fn text_indexes_of_the_corpus_equal_the_readers() -> Result<()> {
    // Every table of the tracked PPTX corpus.
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let mut pending = vec![root];
    let (mut tables, mut scanned, mut bodies) = (0usize, 0usize, 0usize);
    while let Some(directory) = pending.pop() {
        for entry in std::fs::read_dir(&directory)? {
            let path = entry?.path();
            if path.is_dir() {
                pending.push(path);
                continue;
            }
            if path.extension().is_none_or(|extension| extension != "pptx") {
                continue;
            }
            let Ok(package) = Package::from_bytes(&std::fs::read(&path)?) else {
                continue;
            };
            let Ok(mut edit) = package.edit() else {
                continue;
            };
            let opc = package.opc()?;
            let Ok(slides) = edit.slides() else {
                continue;
            };
            for slide in slides {
                let xml = opc.get_part(slide.part_name())?.blob().to_vec();
                let Ok(scene) =
                    crate::shape::owned::Scene::read(xml, crate::shape::Limits::DEFAULT)
                else {
                    continue;
                };
                for position in 0..scene.len() {
                    let Ok(Some(handle)) = scene.shape(position) else {
                        continue;
                    };
                    let common = handle.view().common();
                    if let Ok(Some(body)) = common.text_body() {
                        bodies += 1;
                        let expected = crate::table::CellTextIndex::from_body(&body)?;
                        let index = common.text_index()?.expect("a body");
                        assert_eq!(common.read_text_index()?.as_ref(), Some(&index));
                        assert_eq!(index.paragraph_count(), body.paragraphs.len());
                        for (paragraph, item) in body.paragraphs.iter().enumerate() {
                            let runs = item.runs.iter().filter(|run| run.is_text()).count();
                            for ordinal in 0..=runs {
                                assert_eq!(
                                    index.text_run(paragraph, ordinal),
                                    expected.text_run(0, 0, paragraph, ordinal),
                                    "{} {position}",
                                    path.display()
                                );
                            }
                        }
                    }
                    let Ok(table) = handle.table() else {
                        continue;
                    };
                    tables += 1;
                    scanned += usize::from(table.scan_cell_text_index()?.is_some());
                    assert_eq!(handle.cell_text_index()?, table.cell_text_index()?);
                    assert_eq!(
                        table.cell_text_index()?,
                        crate::table::CellTextIndex::from_cells(table)?,
                        "{} {position}",
                        path.display()
                    );
                }
            }
        }
    }
    assert!(
        tables >= 5 && scanned >= 5 && bodies >= 100,
        "{tables} {scanned} {bodies}"
    );
    Ok(())
}

#[test]
fn a_litchi_table_frame_is_indexed_in_one_pass() -> Result<()> {
    // A frame declaring its namespaces on its root (as `add_table` writes it)
    // takes the one-pass frame index.
    let xml = slide_xml(&deck()?)?;
    let start = memchr::memmem::find(&xml, b"<p:graphicFrame").expect("a frame");
    let end = start
        + memchr::memmem::find(&xml[start..], b"</p:graphicFrame>").expect("its end")
        + b"</p:graphicFrame>".len();
    let index = crate::table::shape::scan_frame_cell_text_index(&xml[start..end], &xml, start)?
        .expect("the one-pass index");
    let scene = crate::shape::owned::Scene::read(xml, crate::shape::Limits::DEFAULT)?;
    let handle = scene
        .shape(1_usize)
        .map_err(|_| Error::Invalid("selector".into()))?
        .expect("table frame");
    assert_eq!(index, handle.table()?.cell_text_index()?);
    assert_eq!(index, handle.cell_text_index()?);
    assert_eq!(index.paragraph_count(1, 1), Some(1));
    Ok(())
}

#[test]
fn strict_percentages_keep_their_units_in_text_frames_and_picture_effects() -> Result<()> {
    use super::{CharacterFormat, DrawingFormat, ParagraphFormat, TextFrameFormat};
    use litchi_drawingml::text::{Autofit, body::Spacing};
    let mut edit = deck()?.edit()?;
    let image = crate::media_parts::Resource::new(
        "/ppt/media/image1.png",
        "image/png",
        vec![137, 80, 78, 71],
    );
    edit.add_picture(0usize, "Picture", &image, (0, 0, 914400, 914400))?;
    let slide = slide_xml(&edit.commit()?.into_package())?;
    let strict = String::from_utf8(slide)
        .unwrap()
        .replace(
            "http://schemas.openxmlformats.org/presentationml/2006/main",
            "http://purl.oclc.org/ooxml/presentationml/main",
        )
        .replace(
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://purl.oclc.org/ooxml/drawingml/main",
        )
        .replace(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
        );
    let format = TextProperties::default()
        .with_character_format(CharacterFormat {
            baseline: Some(Some(-12_345)),
            ..Default::default()
        })
        .with_paragraph_format(ParagraphFormat {
            line_spacing: Some(Some(Spacing::Percent(125_000))),
            ..Default::default()
        })
        .with_text_frame(TextFrameFormat {
            autofit: Some(Some(Autofit::Normal)),
            font_scale: Some(Some(80_000)),
            line_reduction: Some(Some(15_500)),
            ..Default::default()
        })
        .with_drawing_format(DrawingFormat {
            miter_limit: Some(800_000),
            ..Default::default()
        });
    let image = TextProperties::default().with_drawing_format(DrawingFormat {
        crop: [Some(10_500), None, None, None],
        opacity: Some(60_000),
        brightness: Some(-15_000),
        contrast: Some(10_000),
        ..Default::default()
    });
    let (output, changes) = super::stage_text_properties_with_limits(
        strict.as_bytes(),
        &[
            TextAssignment::new(TextTarget::Shape { shape: at(0) }, format),
            TextAssignment::new(TextTarget::Shape { shape: at(2) }, image),
        ],
        1 << 20,
        1 << 20,
        crate::shape::Limits::DEFAULT,
    )?;
    assert_eq!(changes, 2);
    let output = output.unwrap();
    for wire in [
        "baseline=\"-12.345%\"",
        "val=\"125%\"",
        "fontScale=\"80%\"",
        "lnSpcReduction=\"15.5%\"",
        "lim=\"800%\"",
        "l=\"10.5%\"",
        "amt=\"60%\"",
        "bright=\"-15%\"",
        "contrast=\"10%\"",
    ] {
        assert!(contains(&output, wire), "{wire}");
    }
    let scene = crate::shape::Scene::read(&output, crate::shape::Limits::DEFAULT)?;
    use crate::shape::appearance::{Appearance, Attribute};
    let shape_format = Appearance::of_shape(scene.at(0)?)?;
    assert!(
        shape_format
            .attributes
            .contains(&Attribute::FontScale(80.0))
    );
    assert!(
        shape_format
            .attributes
            .contains(&Attribute::LineReduction(15.5))
    );
    assert!(
        shape_format
            .attributes
            .contains(&Attribute::MiterLimit(800_000))
    );
    let picture = Appearance::of_shape(scene.at(2)?)?;
    assert_eq!(
        picture.crop,
        Some([Some(10.5), Some(0.0), Some(0.0), Some(0.0)])
    );
    for adjustment in [
        Attribute::Opacity(0.6),
        Attribute::Brightness(-15.0),
        Attribute::Contrast(10.0),
    ] {
        assert!(picture.attributes.contains(&adjustment));
    }
    let body = scene.at(0)?.common().text_body()?.unwrap();
    assert_eq!(
        body.paragraphs[0].runs[0].properties.baseline,
        Some(-12_345)
    );
    Ok(())
}

#[test]
fn outline_uses_drawing_namespace_at_the_insertion_point() -> Result<()> {
    use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
    let dml = "http://schemas.openxmlformats.org/drawingml/2006/main";
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    for (open, close) in [
        (format!("<xfrm xmlns=\"{dml}\">"), "</xfrm>"),
        (format!("<draw:xfrm xmlns:draw=\"{dml}\">"), "</draw:xfrm>"),
    ] {
        let xml = source
            .replacen("<a:xfrm>", &open, 1)
            .replacen("</a:xfrm>", close, 1);
        assert_ne!(xml, source);
        let format = super::DrawingFormat {
            line_width: Some(50_800),
            ..Default::default()
        };
        let (out, _) = super::stage_text_properties_with_limits(
            xml.as_bytes(),
            &[TextAssignment::new(
                shape_target(),
                TextProperties::default().with_drawing_format(format),
            )],
            1 << 20,
            1 << 20,
            crate::shape::Limits::DEFAULT,
        )?;
        let out = out.unwrap();
        let mut reader = NsReader::from_reader(out.as_slice());
        loop {
            match reader.read_resolved_event().unwrap() {
                (ns, Event::Start(tag) | Event::Empty(tag))
                    if tag.local_name().as_ref() == b"ln" =>
                {
                    assert!(matches!(ns, ResolveResult::Bound(n) if n.as_ref() == dml.as_bytes()));
                    break;
                },
                (_, Event::Eof) => panic!("outline missing"),
                _ => {},
            }
        }
    }
    Ok(())
}

#[test]
fn groups_refuse_outline_and_geometry_assignments_atomically() -> Result<()> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ooxml/pptx/shapes.pptx");
    let package = Package::open(path)?;
    for property in [
        TextProperties::default().with_drawing_format(super::DrawingFormat {
            line_width: Some(50_800),
            ..Default::default()
        }),
        TextProperties::default().with_geometry(Preset::Ellipse),
    ] {
        let mut edit = package.edit()?;
        let error = edit
            .set_text_properties(2usize, &[TextAssignment::new(shape_target(), property)])
            .expect_err("group shape properties cannot contain outlines or geometry");
        assert_eq!(
            error.refusal().unwrap().kind(),
            litchi_core::edit::RefusalKind::UnsupportedProperty
        );
        assert!(edit.commit()?.into_parts().1.is_noop());
    }
    Ok(())
}

#[test]
fn clearing_the_list_also_clears_its_local_bullet_font() -> Result<()> {
    let package = deck()?;
    for list in [
        super::ListStyle::Numbered(litchi_drawingml::text::AutoNumber::ArabicPeriod),
        super::ListStyle::Character('•'),
    ] {
        let assignment = |value| {
            TextAssignment::new(
                shape_target(),
                TextProperties::default().with_paragraph_format(super::ParagraphFormat {
                    list: Some(value),
                    ..Default::default()
                }),
            )
        };
        let (numbered, _) = apply(&package, &[assignment(Some(list))])?;
        let (hidden, _) = apply(&numbered, &[assignment(Some(super::ListStyle::None))])?;
        let (restored, _) = apply(&hidden, &[assignment(None)])?;
        assert!(!contains(&slide_xml(&restored)?, "buFont"));
        let (cleared, _) = apply(&numbered, &[assignment(None)])?;
        let xml = slide_xml(&cleared)?;
        assert!(
            !contains(&xml, "buFont"),
            "the inherited list supplies its own font"
        );
    }
    Ok(())
}

#[test]
fn cell_frame_settings_change_the_cell_properties() -> Result<()> {
    let package = deck()?;
    let cell = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let props = |frame| TextAssignment::new(cell, TextProperties::default().with_text_frame(frame));
    let (changed, _) = apply(
        &package,
        &[props(super::TextFrameFormat {
            anchor: Some(Some(litchi_drawingml::text::Anchor::Bottom)),
            insets: Some(Some([914_400, 228_600, 457_200, 685_800])),
            ..Default::default()
        })],
    )?;
    let xml = slide_xml(&changed)?;
    let mut reader = quick_xml::Reader::from_reader(xml.as_slice());
    loop {
        use quick_xml::events::Event;
        match reader.read_event().unwrap() {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"tcPr" => {
                for (name, expected) in [
                    ("anchor", "b"),
                    ("marL", "914400"),
                    ("marT", "228600"),
                    ("marR", "457200"),
                    ("marB", "685800"),
                ] {
                    assert_eq!(
                        e.try_get_attribute(name)
                            .unwrap()
                            .as_ref()
                            .map(|a| a.value.as_ref()),
                        Some(expected.as_bytes()),
                        "{name}"
                    );
                }
                break;
            },
            Event::Eof => panic!("cell properties missing"),
            _ => {},
        }
    }
    let mut edit = package.edit()?;
    let error = edit
        .set_text_properties(
            0usize,
            &[props(super::TextFrameFormat {
                autofit: Some(Some(litchi_drawingml::text::Autofit::Shape)),
                ..Default::default()
            })],
        )
        .expect_err("cell autofit is unsupported");
    assert_eq!(
        error.refusal().unwrap().kind(),
        litchi_core::edit::RefusalKind::UnsupportedProperty
    );
    assert!(edit.commit()?.into_parts().1.is_noop());
    Ok(())
}

#[test]
fn table_frame_requires_an_unchanged_grid_extent() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    let bounds =
        |w| super::ShapePropertiesReplacement::new(at(1)).with_bounds((100, 1_000_000, w, 600_000));
    let error = edit
        .set_shape_properties(0usize, &[bounds(914_400)])
        .expect_err("a frame cannot resize its table grid");
    assert_eq!(
        error.refusal().unwrap().kind(),
        litchi_core::edit::RefusalKind::UnsupportedProperty
    );
    assert_eq!(edit.set_shape_properties(0usize, &[bounds(2_000_000)])?, 1);
    Ok(())
}

#[test]
fn a_run_refuses_paragraph_alignment_before_applying_its_color() -> Result<()> {
    let mut edit = deck()?.edit()?;
    let props = TextProperties::default()
        .with_color(Some(Rgb([255, 0, 0])))
        .with_align(Some(Alignment::Center));
    let error = edit
        .set_text_properties(0usize, &[TextAssignment::new(run(0, 0), props)])
        .expect_err("alignment is a paragraph property");
    assert_eq!(
        error.refusal().unwrap().kind(),
        litchi_core::edit::RefusalKind::UnsupportedProperty
    );
    assert!(edit.commit()?.into_parts().1.is_noop());
    Ok(())
}

#[test]
fn cell_edits_skip_foreign_table_rows_and_cells() -> Result<()> {
    use super::text_format::{
        TextBody, TextChange, stage_text_properties_with_limits, stage_text_structure_with_limits,
    };
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let table = source
        .find("<a:tbl>")
        .unwrap_or_else(|| source.find("<a:tbl ").unwrap());
    let foreign = r#"<v:tbl xmlns:v="urn:vendor"><v:tr><v:tc><v:tcPr/></v:tc></v:tr></v:tbl>"#;
    let mut xml = source.clone();
    xml.insert_str(table, foreign);
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let edit = TextAssignment::new(
        target,
        TextProperties::default().with_cell_anchor(Some(litchi_drawingml::text::Anchor::Bottom)),
    );
    assert!(matches!(
        stage_text_properties_with_limits(
            xml.as_bytes(),
            &[edit],
            4096,
            1 << 22,
            Default::default()
        ),
        Err(Error::Refused(_))
    ));
    let foreign = r#"<v:other xmlns:v="urn:vendor"><v:tr><v:tc><v:tcPr/></v:tc></v:tr></v:other>"#;
    let mut xml = source;
    xml.insert_str(table, foreign);
    let (after, _) = stage_text_properties_with_limits(
        xml.as_bytes(),
        &[edit],
        4096,
        1 << 22,
        Default::default(),
    )?;
    assert!(contains(&after.unwrap(), foreign));
    let change = TextChange::InsertRun {
        paragraph: 0,
        position: 0,
        properties: TextProperties::default().with_text("inserted"),
    };
    let body = TextBody::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let (after, _) = stage_text_structure_with_limits(
        xml.as_bytes(),
        body,
        &change,
        4096,
        1 << 22,
        Default::default(),
    )?;
    assert!(contains(&after, foreign));
    assert!(contains(&after, "inserted"));
    Ok(())
}

#[test]
fn aliased_border_modifier_is_resolved_from_the_slide() -> Result<()> {
    use crate::table::{CellBorder, CellEdge};
    let xml = String::from_utf8(slide_xml(&deck()?)?).unwrap()
        .replacen("<p:sld ", r#"<p:sld xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main" "#, 1)
        .replacen("<a:tcPr/>", r#"<a:tcPr><a:lnL w="38100"><a:solidFill><a:srgbClr val="FF0000"><q:shade val="0%"/></a:srgbClr></a:solidFill><a:prstDash val="solid"/></a:lnL></a:tcPr>"#, 1);
    let edges = [(
        CellEdge::Left,
        Some(CellBorder::Stroke {
            width: 38100,
            dash: litchi_drawingml::line::PresetDash::Solid,
            color: Rgb([255, 0, 0]),
        }),
    )];
    let edit = TextAssignment::new(
        TextTarget::Cell {
            shape: at(1),
            row: at(0),
            column: at(0),
        },
        TextProperties::default().with_cell_borders(&edges),
    );
    let (after, changed) = super::text_format::stage_text_properties_with_limits(
        xml.as_bytes(),
        &[edit],
        4096,
        1 << 22,
        Default::default(),
    )?;
    assert_eq!(changed, 1);
    assert!(!contains(&after.unwrap(), "q:shade"));
    Ok(())
}

#[test]
fn equivalent_grid_cell_insets_and_flat_paint_preserve_source() -> Result<()> {
    let xml = String::from_utf8(slide_xml(&deck()?)?).unwrap().replacen(
        "<a:tcPr/>",
        r#"<a:tcPr marL="&#49;in"><a:solidFill><a:srgbClr val="aabbcc"/></a:solidFill></a:tcPr>"#,
        1,
    );
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let props = TextProperties::default()
        .with_cell_margin(super::CellMargin::Left, Some(914400))
        .with_fill(Some(CellFill::Rgb(Rgb([0xaa, 0xbb, 0xcc]))));
    let edit = TextAssignment::new(target, props);
    let (after, changed) = super::text_format::stage_text_properties_with_limits(
        xml.as_bytes(),
        &[edit],
        4096,
        1 << 22,
        Default::default(),
    )?;
    assert_eq!((after, changed), (None, 0));
    Ok(())
}

#[test]
fn cell_properties_leave_foreign_namesakes_intact() -> Result<()> {
    let foreign = r#"<v:tcPr xmlns:v="urn:vendor"><v:lnL/></v:tcPr>"#;
    let paint = r#"<v:solidFill xmlns:v="urn:vendor"/>"#;
    let xml = String::from_utf8(slide_xml(&deck()?)?).unwrap().replacen(
        "<a:tcPr/>",
        &format!("{foreign}<a:tcPr>{paint}</a:tcPr>"),
        1,
    );
    let edit = TextAssignment::new(
        TextTarget::Cell {
            shape: at(1),
            row: at(0),
            column: at(0),
        },
        TextProperties::default().with_fill(Some(CellFill::Rgb(Rgb([1, 2, 3])))),
    );
    assert!(matches!(
        super::stage_text_properties_with_limits(
            xml.as_bytes(),
            &[edit],
            4096,
            1 << 22,
            Default::default()
        ),
        Err(Error::Refused(_))
    ));
    let xml = xml
        .replace("v:tcPr", "v:custom")
        .replace("v:solidFill", "v:paint");
    let foreign = r#"<v:custom xmlns:v="urn:vendor"><v:lnL/></v:custom>"#;
    let paint = r#"<v:paint xmlns:v="urn:vendor"/>"#;
    let (after, _) = super::stage_text_properties_with_limits(
        xml.as_bytes(),
        &[edit],
        4096,
        1 << 22,
        Default::default(),
    )?;
    let after = after.unwrap();
    assert!(contains(&after, foreign) && contains(&after, paint));
    assert!(contains(&after, r#"<a:srgbClr val="010203"/>"#));
    Ok(())
}

#[test]
fn text_with_formatting_resolves_every_reused_template() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let encoded = "http://schemas.openxmlformats.org/drawingml/2006/ma&#105;n";
    let decoys = [
        format!(r#"<a:r><f:rPr xmlns:f="{encoded}" lang="fr-CA"><f:ea typeface="Decoy"/></f:rPr>"#),
        r#"<a:r><f:rPr xmlns:f="urn:vendor" lang="fr-CA"/>"#.to_owned(),
    ];
    let character = super::CharacterFormat {
        east_asian: Some(Some("NewFace")),
        ..Default::default()
    };
    for decoy in &decoys {
        let xml = source.replacen("<a:r>", decoy, 1);
        assert_ne!(xml, source);
        for target in [
            TextTarget::Shape { shape: at(0) },
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
        ] {
            for properties in [
                TextProperties::default().with_character_format(character),
                TextProperties::default()
                    .with_character_format(character)
                    .with_text("CHANGE"),
                TextProperties::default()
                    .with_bold(Some(true))
                    .with_text("CHANGE"),
            ] {
                let result = super::stage_text_properties_with_limits(
                    xml.as_bytes(),
                    &[TextAssignment::new(target, properties)],
                    1 << 20,
                    1 << 20,
                    crate::shape::Limits::DEFAULT,
                );
                assert!(
                    matches!(result, Err(Error::Refused(_))),
                    "{decoy} {target:?}"
                );
            }
        }
    }
    // A paragraph bound through a reference is the first paragraph for a
    // reader that decodes it, so it is the one addressed.
    let xml = source.replacen(
        "<a:p>",
        &format!(r#"<f:p xmlns:f="{encoded}"><a:r><a:t>KEEP</a:t></a:r></f:p><a:p>"#),
        1,
    );
    let result = super::stage_text_properties_with_limits(
        xml.as_bytes(),
        &[TextAssignment::new(
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
            TextProperties::default().with_text("CHANGE"),
        )],
        1 << 20,
        1 << 20,
        crate::shape::Limits::DEFAULT,
    )?;
    let after = String::from_utf8(result.0.unwrap()).unwrap();
    assert!(
        after.contains(&format!(
            r#"<f:p xmlns:f="{encoded}"><f:r><f:t>CHANGE</f:t></f:r></f:p><a:p>"#
        )),
        "{after}"
    );
    Ok(())
}

fn stage(xml: &str, edits: &[TextAssignment<'_>]) -> Result<String> {
    let (output, _) = super::stage_text_properties_with_limits(
        xml.as_bytes(),
        edits,
        1 << 20,
        1 << 20,
        crate::shape::Limits::DEFAULT,
    )?;
    Ok(String::from_utf8(output.unwrap_or_else(|| xml.as_bytes().to_vec())).unwrap())
}

fn refusal(result: Result<String>) -> litchi_core::edit::RefusalKind {
    match result {
        Err(Error::Refused(refusal)) => refusal.kind(),
        other => panic!("expected a refusal, got {other:?}"),
    }
}

#[test]
fn replacement_text_refuses_character_and_paragraph_formatting() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let character = super::CharacterFormat {
        east_asian: Some(Some("NewFace")),
        ..Default::default()
    };
    let paragraph = super::ParagraphFormat {
        list: Some(Some(super::ListStyle::Character('*'))),
        ..Default::default()
    };
    let paragraph_target = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    for target in [
        TextTarget::Shape { shape: at(0) },
        paragraph_target,
        run(0, 0),
    ] {
        for text in ["", "CHANGE"] {
            let edits = [TextAssignment::new(
                target,
                TextProperties::default()
                    .with_character_format(character)
                    .with_text(text),
            )];
            assert_eq!(
                refusal(stage(&source, &edits)),
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "{target:?} {text:?}"
            );
        }
    }
    for target in [TextTarget::Shape { shape: at(0) }, paragraph_target] {
        let edits = [TextAssignment::new(
            target,
            TextProperties::default()
                .with_paragraph_format(paragraph)
                .with_text("CHANGE"),
        )];
        assert_eq!(
            refusal(stage(&source, &edits)),
            litchi_core::edit::RefusalKind::UnsupportedProperty
        );
    }
    // The original run properties still combine with replacement text, and
    // each new format applies on its own.
    let edits = [TextAssignment::new(
        paragraph_target,
        TextProperties::default()
            .with_bold(Some(true))
            .with_text("CHANGE"),
    )];
    let after = stage(&source, &edits)?;
    assert!(after.contains(">CHANGE<") && after.contains(r#" b="1""#));
    let edits = [TextAssignment::new(
        paragraph_target,
        TextProperties::default().with_character_format(character),
    )];
    assert!(stage(&source, &edits)?.contains(r#"typeface="NewFace""#));
    Ok(())
}

#[test]
fn plain_text_keeps_property_blocks_it_does_not_read() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let encoded = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    // A run property block in an encoded binding is not visible to
    // navigation, but plain text neither reads nor discards it in place.
    let block =
        format!(r#"<f:rPr xmlns:f="{encoded}" lang="de-DE"><f:ea typeface="KEEP"/></f:rPr>"#);
    let start = source.find("<a:r>").unwrap();
    let end = source[start..].find("<a:t>").unwrap() + start;
    let xml = format!("{}<a:r>{block}{}", &source[..start], &source[end..]);
    let after = stage(
        &xml,
        &[TextAssignment::new(
            run(0, 0),
            TextProperties::default().with_text("Review"),
        )],
    )?;
    assert!(
        after.contains(&format!("<a:r>{block}<a:t>Review</a:t></a:r>")),
        "{after}"
    );
    // Whole-body replacement copies the template with its own declaration
    // spelled as before.
    let after = stage(
        &xml,
        &[TextAssignment::new(
            TextTarget::Shape { shape: at(0) },
            TextProperties::default().with_text("Second"),
        )],
    )?;
    assert!(
        after.contains(&format!("{block}<a:t>Second</a:t>")),
        "{after}"
    );
    // A declaration moved from the run keeps its lexical spelling, so the
    // moved template stays invisible to later edits.
    let xml = format!(
        r#"{}<a:r xmlns:f="{encoded}"><a:rPr lang="en-US"><f:ea typeface="KEEP"/></a:rPr>{}"#,
        &source[..start],
        &source[end..]
    );
    let after = stage(
        &xml,
        &[TextAssignment::new(
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
            TextProperties::default().with_text("Second"),
        )],
    )?;
    assert!(
        after.contains(&format!(
            r#"<a:rPr xmlns:f="{encoded}" lang="en-US"><f:ea typeface="KEEP"/></a:rPr><a:t>Second</a:t>"#
        )),
        "{after}"
    );
    // Two run property blocks leave the template ambiguous.
    let xml = format!("{}<a:r><a:rPr/>{block}{}", &source[..start], &source[end..]);
    let result = stage(
        &xml,
        &[TextAssignment::new(
            TextTarget::Shape { shape: at(0) },
            TextProperties::default().with_text("Second"),
        )],
    );
    assert!(matches!(result, Err(Error::Refused(_))));
    Ok(())
}

#[test]
fn run_edits_do_not_read_foreign_paragraph_properties() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let foreign = r#"<v:pPr xmlns:v="urn:vendor"><v:t>KEEPME</v:t></v:pPr>"#;
    let xml = source.replacen("<a:p>", &format!("<a:p>{foreign}"), 1);
    let after = stage(
        &xml,
        &[TextAssignment::new(
            run(0, 0),
            TextProperties::default().with_bold(Some(true)),
        )],
    )?;
    assert!(
        after.contains(foreign) && after.contains(r#" b="1""#),
        "{after}"
    );
    // Paragraph formatting still requires an unambiguous owner.
    let result = stage(
        &xml,
        &[TextAssignment::new(
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
            TextProperties::default().with_align(Some(Alignment::Center)),
        )],
    );
    assert!(matches!(result, Err(Error::Refused(_))));
    Ok(())
}

#[test]
fn run_ordinals_skip_foreign_children_but_not_foreign_runs() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let start = source.find("<a:r>").unwrap();
    let end = source[start..].find("</a:r>").unwrap() + start + "</a:r>".len();
    let first = &source[start..end];
    let mut runs = String::new();
    for i in 0..64 {
        runs.push_str(&format!(r#"<v:x xmlns:v="urn:vendor">{i}</v:x>"#));
        runs.push_str(first);
    }
    let xml = format!("{}{runs}{}", &source[..start], &source[end..]);
    let after = stage(
        &xml,
        &[TextAssignment::new(
            run(0, 63),
            TextProperties::default().with_text("LAST"),
        )],
    )?;
    assert_eq!(after.matches(">LAST<").count(), 1);
    assert!(after.ends_with(&xml[xml.rfind("</a:r>").unwrap() + 6..]));
    assert!(after.contains(r#"<v:x xmlns:v="urn:vendor">63</v:x>"#));
    // A run in another namespace before the target would shift its ordinal.
    let xml = format!(
        r#"{}<v:r xmlns:v="urn:vendor"><v:t>X</v:t></v:r>{runs}{}"#,
        &source[..start],
        &source[end..]
    );
    let result = stage(
        &xml,
        &[TextAssignment::new(
            run(0, 1),
            TextProperties::default().with_text("LAST"),
        )],
    );
    assert!(matches!(result, Err(Error::Refused(_))));
    Ok(())
}

#[test]
fn a_split_after_replacement_checks_the_original_run_markup() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let span = TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start: 0,
        end: 2,
    };
    let edits = [
        TextAssignment::new(run(0, 0), TextProperties::default().with_text("ZZ ok")),
        TextAssignment::new(span, TextProperties::default().with_bold(Some(true))),
    ];
    let after = stage(&source, &edits)?;
    assert!(after.contains(">ZZ<") && after.contains("> ok<"), "{after}");
    // The replacement must not discard the comment the split would refuse.
    let xml = source.replacen(">alpha<", "><!--KEEP-->alpha<", 1);
    assert_ne!(xml, source);
    assert_eq!(
        refusal(stage(&xml, &edits)),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
    // Without a split the replacement behaves as before.
    let after = stage(&xml, &edits[..1])?;
    assert!(after.contains(">ZZ ok<"));
    Ok(())
}

#[test]
fn replacement_text_refuses_frame_drawing_and_border_formatting() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let wrap = super::TextFrameFormat {
        wrap: Some(None),
        ..Default::default()
    };
    let insets = super::TextFrameFormat {
        insets: Some(Some([1750, 1400, 1100, 1000])),
        ..Default::default()
    };
    let rotation = super::DrawingFormat {
        rotation: Some(5_400_000),
        ..Default::default()
    };
    let borders = [(
        crate::table::CellEdge::Left,
        Some(crate::table::CellBorder::NoFill),
    )];
    let shape = TextTarget::Shape { shape: at(0) };
    let cell = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let cases = [
        (shape, TextProperties::default().with_text_frame(wrap)),
        (
            shape,
            TextProperties::default().with_drawing_format(rotation),
        ),
        (cell, TextProperties::default().with_text_frame(insets)),
        (cell, TextProperties::default().with_cell_borders(&borders)),
    ];
    for (target, properties) in cases {
        for text in ["", "CHANGE"] {
            let edits = [TextAssignment::new(target, properties.with_text(text))];
            assert_eq!(
                refusal(stage(&source, &edits)),
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                "{target:?} {properties:?} {text:?}"
            );
        }
        // Each format still applies on its own.
        stage(&source, &[TextAssignment::new(target, properties)])?;
    }
    Ok(())
}

#[test]
fn checked_replacement_text_refuses_markup_it_would_discard() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let xml = source.replacen(">alpha<", "><!--KEEP-->alpha<", 1);
    assert_ne!(xml, source);
    for text in ["", "ZZ"] {
        let checked = [TextAssignment::new(
            run(0, 0),
            TextProperties::default()
                .with_text(text)
                .with_plain_run_markup(),
        )];
        assert_eq!(
            refusal(stage(&xml, &checked)),
            litchi_core::edit::RefusalKind::UnsupportedContent
        );
        assert!(stage(&source, &checked)?.contains(&format!(">{text}<")));
    }
    Ok(())
}

#[test]
fn a_split_never_repeats_identities_extensions_or_foreign_markup() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let span = TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start: 0,
        end: 2,
    };
    let edits = [TextAssignment::new(
        span,
        TextProperties::default().with_bold(Some(true)),
    )];
    let start = source.find("<a:r>").unwrap();
    let end = source[start..].find("<a:t>").unwrap() + start;
    for run in [
        r#"<a:r><a:rPr lang="en-US"><a:extLst><a:ext uri="urn:x"><v:x xmlns:v="urn:vendor" xml:id="ONE"/></a:ext></a:extLst></a:rPr>"#,
        r#"<a:r><a:rPr lang="en-US" xml:id="ONE"/>"#,
        r#"<a:r xml:id="ONE"><a:rPr lang="en-US"/>"#,
        r#"<a:r><a:rPr lang="en-US" xmlns:v="urn:vendor" v:x="1"/>"#,
        r#"<a:r><a:rPr lang="en-US"><v:x xmlns:v="urn:vendor"/></a:rPr>"#,
    ] {
        let xml = format!("{}{run}{}", &source[..start], &source[end..]);
        assert_eq!(
            refusal(stage(&xml, &edits)),
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "{run}"
        );
    }
    // Ordinary properties, a hyperlink and a preserved space are repeated.
    let run = r#"<a:r><a:rPr lang="en-US" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/><a:hlinkClick r:id="rId9"/></a:rPr>"#;
    let xml = format!("{}{run}{}", &source[..start], &source[end..]);
    let after = stage(&xml, &edits)?;
    assert_eq!(after.matches(r#"r:id="rId9""#).count(), 2, "{after}");
    Ok(())
}

#[test]
fn attribute_and_text_edits_accept_a_unique_encoded_owner() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let start = source.find("<a:r>").unwrap();
    let end = source[start..].find("</a:r>").unwrap() + start;
    let replace = |run: &str| format!("{}{run}{}", &source[..start], &source[end..]);
    let typeface = replace(&format!(
        r#"<a:r xmlns:f="{ENCODED}"><a:rPr lang="en-US" b="1"><f:ea typeface="KEEP"/></a:rPr><a:t>alpha</a:t>"#
    ));
    for value in [true, false] {
        let after = stage(
            &typeface,
            &[TextAssignment::new(
                run(0, 0),
                TextProperties::default().with_bold(Some(value)),
            )],
        )?;
        let expected = if value { r#" b="1""# } else { r#" b="0""# };
        assert!(
            after.contains(&format!(r#"{expected}><f:ea typeface="KEEP"/>"#)),
            "{after}"
        );
    }
    let font = super::CharacterFormat {
        east_asian: Some(Some("NewFace")),
        ..Default::default()
    };
    // The typeface slot holds the decoded typeface: it is replaced in place.
    let after = stage(
        &typeface,
        &[TextAssignment::new(
            run(0, 0),
            TextProperties::default().with_character_format(font),
        )],
    )?;
    assert!(after.contains(r#"<f:ea typeface="NewFace"/>"#), "{after}");
    assert!(!after.contains("KEEP"), "{after}");
    let text = replace(&format!(
        r#"<a:r><a:rPr lang="en-US"/><f:t xmlns:f="{ENCODED}">alpha</f:t>"#
    ));
    let after = stage(
        &text,
        &[TextAssignment::new(
            run(0, 0),
            TextProperties::default().with_text("Review"),
        )],
    )?;
    assert!(after.contains(&format!(r#"<f:t xmlns:f="{ENCODED}">Review</f:t>"#)));
    // Run formatting reads neither the text element nor the paragraph
    // properties.
    for (xml, target) in [
        (text.clone(), run(0, 0)),
        (
            source.replacen(
                "<a:p>",
                &format!(r#"<a:p><f:pPr xmlns:f="{ENCODED}" algn="r"/>"#),
                1,
            ),
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
        ),
    ] {
        let after = stage(
            &xml,
            &[TextAssignment::new(
                target,
                TextProperties::default().with_bold(Some(true)),
            )],
        )?;
        assert!(after.contains(r#" b="1""#), "{after}");
        assert_eq!(after.matches(ENCODED).count(), 1, "{after}");
    }
    let competing = replace(&format!(
        r#"<a:r><a:rPr lang="en-US"/><a:t>alpha</a:t><f:t xmlns:f="{ENCODED}">X</f:t>"#
    ));
    let result = stage(
        &competing,
        &[TextAssignment::new(
            run(0, 0),
            TextProperties::default().with_text("Review"),
        )],
    );
    assert!(matches!(result, Err(Error::Refused(_))));
    Ok(())
}

/// The slide XML with the deck's first paragraph replaced by `paragraphs`.
fn with_paragraphs(paragraphs: &str) -> Result<String> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let start = source.find("<a:p>").unwrap();
    let end = source[start..].find("</a:p>").unwrap() + start + "</a:p>".len();
    Ok(format!(
        "{}{paragraphs}{}",
        &source[..start],
        &source[end..]
    ))
}

#[test]
fn foreign_namesakes_are_never_edit_targets() -> Result<()> {
    let xml = with_paragraphs(
        r#"<a:p><a:r><g:rPr xmlns:g="urn:non-drawing" lang="fr-CA"/><a:t>alpha</a:t></a:r></a:p>"#,
    )?;
    for target in [
        run(0, 0),
        TextTarget::Paragraph {
            shape: at(0),
            paragraph: at(0),
        },
    ] {
        let after = stage(
            &xml,
            &[TextAssignment::new(
                target,
                TextProperties::default().with_bold(Some(true)),
            )],
        )?;
        // The vendor element stays as it is; the run gains its own block.
        assert!(
            after.contains(r#"<a:rPr b="1"/><g:rPr xmlns:g="urn:non-drawing" lang="fr-CA"/>"#),
            "{after}"
        );
    }
    Ok(())
}

#[test]
fn formatting_every_run_reaches_runs_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://sche&#109;as.openxmlformats.org/drawingml/2006/main";
    let bold = TextProperties::default().with_bold(Some(true));
    let paragraph = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    let xml = with_paragraphs(&format!(
        r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r><g:r xmlns:g="{ENCODED}"><g:t>beta</g:t></g:r><q:r xmlns:q="urn:vendor"><q:t>gamma</q:t></q:r></a:p>"#
    ))?;
    for target in [paragraph, shape_target()] {
        let after = stage(&xml, &[TextAssignment::new(target, bold)])?;
        assert!(after.contains(r#"<a:rPr lang="en-US" b="1"/>"#), "{after}");
        assert!(
            after.contains(&format!(
                r#"<g:r xmlns:g="{ENCODED}"><g:rPr b="1"/><g:t>beta</g:t>"#
            )),
            "{after}"
        );
        // A run in a genuinely foreign namespace is not one.
        assert!(after.contains(r#"<q:r xmlns:q="urn:vendor"><q:t>gamma</q:t></q:r>"#));
    }
    // A paragraph bound through a reference is one of the shape's.
    let xml = with_paragraphs(&format!(
        r#"<g:p xmlns:g="{ENCODED}"><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r></g:p>"#
    ))?;
    let after = stage(&xml, &[TextAssignment::new(shape_target(), bold)])?;
    assert!(after.contains(r#"<a:rPr lang="en-US" b="1"/>"#), "{after}");
    // Reapplying the value it already has leaves the slide as it is.
    let bolded = with_paragraphs(&format!(
        r#"<a:p><g:r xmlns:g="{ENCODED}"><a:rPr lang="en-US" b="1"/><a:t>alpha</a:t></g:r></a:p>"#
    ))?;
    assert_eq!(
        stage(&bolded, &[TextAssignment::new(shape_target(), bold)])?,
        bolded
    );
    Ok(())
}

#[test]
fn plain_run_markup_checks_field_results_and_refuses_broader_targets() -> Result<()> {
    let checked = TextProperties::default()
        .with_text("Edited")
        .with_plain_run_markup();
    for (field, kept) in [
        (r#"<a:t>Learn<!--Once-->ing</a:t>"#, false),
        (r#"<a:t>Learn<?pi x?>ing</a:t>"#, false),
        (r#"<a:t><![CDATA[Learning]]></a:t>"#, true),
        (r#"<a:t>Learning &amp; more</a:t>"#, true),
    ] {
        let xml = with_paragraphs(&format!(
            r#"<a:p><a:fld id="{{B0F1B3F4-0000-4000-8000-000000000001}}" type="slidenum"><a:rPr lang="en-US"/>{field}</a:fld></a:p>"#
        ))?;
        let result = stage(&xml, &[TextAssignment::new(run(0, 0), checked)]);
        if kept {
            assert!(result?.contains("<a:t>Edited</a:t>"));
        } else {
            assert_eq!(
                refusal(result),
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "{field}"
            );
            // Without the check the cached result is replaced as before.
            let plain = TextProperties::default().with_text("Edited");
            assert!(
                stage(&xml, &[TextAssignment::new(run(0, 0), plain)])?
                    .contains("<a:t>Edited</a:t>")
            );
        }
    }
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    for target in [
        shape_target(),
        TextTarget::Paragraph {
            shape: at(0),
            paragraph: at(0),
        },
    ] {
        assert_eq!(
            refusal(stage(&source, &[TextAssignment::new(target, checked)])),
            litchi_core::edit::RefusalKind::UnsupportedTarget
        );
    }
    Ok(())
}

#[test]
fn a_split_repeats_only_recognized_formatting() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let span = |end| TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start: 0,
        end,
    };
    let bold = TextProperties::default().with_bold(Some(true));
    let paragraph = |run: &str| with_paragraphs(&format!("<a:p>{run}</a:p>"));
    // A span covering the whole text writes one run, so its identity stays
    // single.
    let extension = paragraph(
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst><a:ext uri="urn:x"><v:x xmlns:v="urn:vendor" xml:id="ONE"/></a:ext></a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#,
    )?;
    let after = stage(&extension, &[TextAssignment::new(span(5), bold)])?;
    assert_eq!(after.matches(r#"xml:id="ONE""#).count(), 1, "{after}");
    assert!(after.contains(r#" b="1""#), "{after}");
    assert_eq!(
        refusal(stage(&extension, &[TextAssignment::new(span(2), bold)])),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
    // Unrecognized attributes and children, identities, relationship
    // attributes an element does not define and extensions are not
    // repeated, at any depth.
    for run in [
        r#"<a:r><a:rPr lang="fr-CA" id="ONE"/><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA" bmk="ONE"/><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:future/></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:effectDag><a:cont><a:future name="ONE"/></a:cont></a:effectDag></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:solidFill><a:srgbClr val="112233"/><a:future/></a:solidFill></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:latin typeface="X" r:unknown="ONE"/></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst><a:ext uri="urn:x"><v:x xmlns:v="urn:vendor"/></a:ext></a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst><a:ext uri="urn:x" v:k="1" xmlns:v="urn:vendor"/></a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst><v:ext xmlns:v="urn:vendor" uri="urn:x"/></a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst><a:ext uri="urn:x">text</a:ext></a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#,
    ] {
        assert_eq!(
            refusal(stage(
                &paragraph(run)?,
                &[TextAssignment::new(span(2), bold)]
            )),
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "{run}"
        );
    }
    // An extension entry with only its `uri` and no content carries
    // nothing, and is repeated however it is spelled empty.
    for ext in [
        r#"<a:ext uri="urn:x"/>"#,
        r#"<a:ext uri="urn:x"></a:ext>"#,
        r#"<a:ext uri="urn:x"> &#32; </a:ext>"#,
    ] {
        let run = format!(
            r#"<a:r><a:rPr lang="fr-CA"><a:extLst>{ext}</a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#
        );
        let after = stage(&paragraph(&run)?, &[TextAssignment::new(span(2), bold)])?;
        assert_eq!(after.matches(ext).count(), 2, "{after}");
    }
    // Character data sections are decoded text, and a property block bound
    // through a reference is recognized formatting.
    let cdata = paragraph(r#"<a:r><a:rPr lang="fr-CA"/><a:t><![CDATA[al&pha]]></a:t></a:r>"#)?;
    let after = stage(&cdata, &[TextAssignment::new(span(2), bold)])?;
    assert!(
        after.contains(r#"<a:rPr lang="fr-CA" b="1"/><a:t>al</a:t>"#),
        "{after}"
    );
    assert!(after.contains("<a:t>&amp;pha</a:t>"), "{after}");
    let encoded = paragraph(&format!(
        r#"<a:r><g:rPr xmlns:g="{ENCODED}" lang="fr-CA"/><a:t>alpha</a:t></a:r>"#
    ))?;
    let after = stage(&encoded, &[TextAssignment::new(span(2), bold)])?;
    assert!(
        after.contains(&format!(
            r#"<g:rPr xmlns:g="{ENCODED}" lang="fr-CA" b="1"/><a:t>al</a:t>"#
        )),
        "{after}"
    );
    assert_eq!(after.matches("<g:rPr").count(), 2, "{after}");
    Ok(())
}

#[test]
fn a_split_keeps_comments_once_and_repeats_valid_empty_or_referencing_formatting() -> Result<()> {
    let span = |start, end| TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start,
        end,
    };
    let bold = TextProperties::default().with_bold(Some(true));
    let paragraph = |run: &str| with_paragraphs(&format!("<a:p>{run}</a:p>"));
    // The first part keeps a comment or processing instruction; the others
    // are written without it.
    for (marker, start, end) in [
        ("<!--ONE-->", 2, 5),
        ("<?pi ONE?>", 2, 5),
        ("<!--ONE-->", 0, 2),
    ] {
        let xml = paragraph(&format!(
            r#"<a:r><a:rPr lang="fr-CA">{marker}</a:rPr><a:t>alpha</a:t></a:r>"#
        ))?;
        let after = stage(&xml, &[TextAssignment::new(span(start, end), bold)])?;
        assert_eq!(after.matches(marker).count(), 1, "{after}");
        let first = after.find("<a:r>").unwrap();
        let second = after[first + 1..].find("<a:r>").unwrap() + first + 1;
        assert!(after[first..second].contains(marker), "{after}");
    }
    // An empty extension list carries nothing, and an effect reference names
    // a container of its own property block.
    for run in [
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst/></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst><!--ONE--></a:extLst></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:effectDag><a:effect ref="fill"/></a:effectDag></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:effectDag><a:cont name="in"><a:blur rad="12700"/></a:cont><a:effect ref="in"/></a:effectDag></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:hlinkClick r:id="rId9"/></a:rPr><a:t>alpha</a:t></a:r>"#,
    ] {
        let after = stage(&paragraph(run)?, &[TextAssignment::new(span(2, 5), bold)])?;
        assert!(after.contains("<a:t>al</a:t>"), "{after}");
        assert!(after.contains(r#"b="1""#), "{after}");
    }
    Ok(())
}

#[test]
fn a_split_keeps_nested_markup_once_in_document_order() -> Result<()> {
    let span = |start, end| TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start,
        end,
    };
    let bold = TextProperties::default().with_bold(Some(true));
    // Markup inside the property block precedes markup after it, although
    // the guard reaches the outer gap first.
    for (inner, outer) in [
        ("<!--INNER-->", "<!--OUTER-->"),
        ("<?pi INNER?>", "<?pi OUTER?>"),
        ("<!--INNER-->", "<?pi OUTER?>"),
    ] {
        let xml = with_paragraphs(&format!(
            r#"<a:p><a:r><a:rPr lang="fr-CA">{inner}<a:solidFill>{inner}<a:srgbClr val="FF0000"/></a:solidFill></a:rPr>{outer}<a:t>alpha</a:t></a:r></a:p>"#
        ))?;
        for (start, end) in [(0, 2), (2, 4), (3, 5)] {
            let after = stage(&xml, &[TextAssignment::new(span(start, end), bold)])?;
            assert_eq!(after.matches(inner).count(), 2, "{after}");
            assert_eq!(after.matches(outer).count(), 1, "{after}");
            let parts = 1 + usize::from(start > 0) + usize::from(end < 5);
            assert_eq!(
                after.matches(r#"<a:srgbClr val="FF0000"/>"#).count(),
                parts,
                "{after}"
            );
        }
    }
    Ok(())
}

#[test]
fn a_split_refuses_an_empty_extension_list_with_attributes() -> Result<()> {
    let span = TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start: 2,
        end: 5,
    };
    let bold = TextProperties::default().with_bold(Some(true));
    for run in [
        r#"<a:r><a:rPr lang="fr-CA"><a:extLst xml:id="ONLY"/></a:rPr><a:t>alpha</a:t></a:r>"#,
        r#"<a:r><a:rPr lang="fr-CA"><a:hlinkClick r:id="rId9"><a:extLst xmlns:v="urn:v" v:key="ONLY"></a:extLst></a:hlinkClick></a:rPr><a:t>alpha</a:t></a:r>"#,
    ] {
        let xml = with_paragraphs(&format!("<a:p>{run}</a:p>"))?;
        let err = stage(&xml, &[TextAssignment::new(span, bold)]).unwrap_err();
        assert!(err.to_string().contains("cannot split"), "{err}");
    }
    // A namespace declaration is not an attribute of the list.
    let xml = with_paragraphs(
        r#"<a:p><a:r><a:rPr lang="fr-CA"><a:extLst xmlns:v="urn:v"/></a:rPr><a:t>alpha</a:t></a:r></a:p>"#,
    )?;
    let after = stage(&xml, &[TextAssignment::new(span, bold)])?;
    assert!(after.contains("<a:t>al</a:t>"), "{after}");
    Ok(())
}

#[test]
fn a_split_repeats_picture_effects_encoded_relationships_and_named_graphs() -> Result<()> {
    const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationship&#x73;";
    let span = TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start: 2,
        end: 5,
    };
    let bold = TextProperties::default().with_bold(Some(true));
    for (run, repeated) in [
        (
            r#"<a:r><a:rPr lang="fr-CA"><a:blipFill><a:blip r:embed="rId9"><a:alphaModFix amt="50000"/><a:lum bright="10000"/></a:blip><a:stretch/></a:blipFill></a:rPr><a:t>alpha</a:t></a:r>"#.to_owned(),
            r#"<a:alphaModFix amt="50000"/>"#,
        ),
        (
            format!(r#"<a:r><a:rPr lang="fr-CA"><a:blipFill><a:blip xmlns:q="{RELS}" q:embed="rId9"/></a:blipFill></a:rPr><a:t>alpha</a:t></a:r>"#),
            r#"q:embed="rId9""#,
        ),
        (
            format!(r#"<a:r><a:rPr lang="fr-CA"><a:hlinkClick xmlns:q="{RELS}" q:id="rId9"/></a:rPr><a:t>alpha</a:t></a:r>"#),
            r#"q:id="rId9""#,
        ),
        (
            r#"<a:r><a:rPr lang="fr-CA"><a:effectDag name="graph" type="tree"><a:blur rad="12700"/></a:effectDag></a:rPr><a:t>alpha</a:t></a:r>"#.to_owned(),
            r#"name="graph""#,
        ),
    ] {
        let xml = with_paragraphs(&format!("<a:p>{run}</a:p>"))?;
        let after = stage(&xml, &[TextAssignment::new(span, bold)])?;
        assert!(after.contains("<a:t>al</a:t>"), "{after}");
        assert_eq!(after.matches(repeated).count(), 2, "{after}");
    }
    Ok(())
}

#[test]
fn whole_shape_replacement_replaces_paragraphs_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let shape = TextTarget::Shape { shape: at(0) };
    let bold = TextProperties::default().with_bold(Some(true));
    let text = TextProperties::default().with_text("Replaced");
    for body in [
        format!(
            r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r></a:p><g:p xmlns:g="{ENCODED}"><g:r><g:rPr lang="en-US"/><g:t>Wide</g:t></g:r></g:p>"#
        ),
        format!(
            r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r><g:r xmlns:g="{ENCODED}"><a:rPr lang="de-DE"/><a:t>Wide</a:t></g:r></a:p>"#
        ),
    ] {
        let xml = with_paragraphs(&body)?;
        for (edits, bolded) in [
            (vec![TextAssignment::new(shape, text)], false),
            (
                vec![TextAssignment::new(shape, text.with_bold(Some(true)))],
                true,
            ),
            (
                vec![
                    TextAssignment::new(shape, bold),
                    TextAssignment::new(shape, text),
                ],
                true,
            ),
            (
                vec![
                    TextAssignment::new(shape, text),
                    TextAssignment::new(shape, bold),
                ],
                true,
            ),
        ] {
            let after = stage(&xml, &edits)?;
            assert!(
                !after.contains("Wide") && !after.contains("alpha"),
                "{after}"
            );
            assert_eq!(after.matches("<a:t>Replaced</a:t>").count(), 1, "{after}");
            let run = &after[after.find("Replaced").unwrap() - 60..];
            assert_eq!(run[..60].contains(r#"b="1""#), bolded, "{after}");
        }
    }
    // Formatting alone reaches both paragraphs.
    let xml = with_paragraphs(&format!(
        r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r></a:p><g:p xmlns:g="{ENCODED}"><g:r><g:rPr lang="en-US"/><g:t>Wide</g:t></g:r></g:p>"#
    ))?;
    let after = stage(&xml, &[TextAssignment::new(shape, bold)])?;
    assert!(after.contains(r#"<g:rPr lang="en-US" b="1"/>"#), "{after}");
    Ok(())
}

#[test]
fn replacement_takes_the_first_run_bound_through_a_reference_as_template() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let first = format!(
        r#"<g:r xmlns:g="{ENCODED}"><g:rPr lang="de-DE" sz="2600" i="1"><g:extLst><g:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></g:ext></g:extLst></g:rPr><g:t>Extra</g:t></g:r>"#
    );
    let xml = with_paragraphs(&format!(
        r#"<a:p>{first}<a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p>"#
    ))?;
    let paragraph = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    let shape = TextTarget::Shape { shape: at(0) };
    for target in [paragraph, shape] {
        for properties in [
            TextProperties::default().with_text("Replaced"),
            TextProperties::default()
                .with_text("Replaced")
                .with_bold(Some(true)),
        ] {
            let after = stage(&xml, &[TextAssignment::new(target, properties)])?;
            assert!(
                !after.contains("Extra") && !after.contains(">One<"),
                "{after}"
            );
            assert_eq!(after.matches(r#"xml:id="Once22""#).count(), 1, "{after}");
            assert!(
                after.contains(&format!(
                    r#"<g:rPr xmlns:g="{ENCODED}" lang="de-DE" sz="2600" i="1""#
                )),
                "{after}"
            );
        }
        // Several lines would repeat the identity.
        let lines = TextProperties::default()
            .with_text("One\nTwo")
            .with_bold(Some(true));
        let err = stage(&xml, &[TextAssignment::new(target, lines)]).unwrap_err();
        assert!(err.to_string().contains("several lines"), "{err}");
    }
    Ok(())
}

#[test]
fn whole_shape_replacement_declares_a_paragraph_namespace_once_and_stays_durable() -> Result<()> {
    use std::sync::Arc;
    let xml = with_paragraphs(
        r#"<a:p xmlns:f="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><f:rPr lang="fr-CA"><f:ea typeface="KEEP20"/></f:rPr><a:t>One</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>"#,
    )?;
    let mut package = deck()?;
    let part = package.edit()?.slides()?[0].part_name().clone();
    Arc::make_mut(&mut package.opc)
        .get_part_mut(&part)?
        .set_blob(xml.into_bytes());
    let source = crate::source::Package::from_read_at(Arc::new(litchi_core::OwnedSource::new(
        package.to_bytes()?,
    )))?;
    let mut edit = source.edit()?;
    let replace = TextProperties::default().with_text("Second");
    edit.set_text_properties(
        Position::new(0),
        &[TextAssignment::new(
            TextTarget::Shape { shape: at(0) },
            replace,
        )],
    )?;
    let (after, patch) = edit.commit()?.into_parts();
    patch.to_bytes()?;
    let slide = String::from_utf8(slide_xml(&Package::from_bytes(&after.to_bytes()?)?)?).unwrap();
    assert_eq!(slide.matches("xmlns:f=").count(), 1, "{slide}");
    assert!(
        slide.contains(r#"<f:rPr lang="fr-CA"><f:ea typeface="KEEP20"/></f:rPr><a:t>Second</a:t>"#),
        "{slide}"
    );
    Ok(())
}

#[test]
fn replacement_lines_repeat_a_bookmark_link_of_the_replaced_run() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    for first in [
        r#"<a:r><a:rPr lang="de-DE" bmk="MARK25"/><a:t>Extra</a:t></a:r>"#.to_string(),
        format!(
            r#"<g:r xmlns:g="{ENCODED}"><g:rPr lang="de-DE" bmk="MARK25"/><g:t>Extra</g:t></g:r>"#
        ),
    ] {
        let xml = with_paragraphs(&format!(
            r#"<a:p>{first}<a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p>"#
        ))?;
        let target = TextTarget::Paragraph {
            shape: at(0),
            paragraph: at(0),
        };
        let lines = TextProperties::default()
            .with_text("One\nTwo")
            .with_bold(Some(true));
        let after = stage(&xml, &[TextAssignment::new(target, lines)])?;
        // The two runs and the break between them.
        assert_eq!(after.matches(r#"bmk="MARK25""#).count(), 3, "{after}");
        assert!(
            after.contains(">One<") && after.contains(">Two<"),
            "{after}"
        );
        assert!(!after.contains("Extra"), "{after}");
    }
    Ok(())
}

#[test]
fn whole_cell_formatting_reaches_runs_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let cell = source.find("<a:tc>").unwrap();
    let start = source[cell..].find("<a:p>").unwrap() + cell;
    let end = source[start..].find("</a:p>").unwrap() + start + "</a:p>".len();
    let xml = format!(
        r#"{}<a:p><a:r><a:rPr lang="en-US"/><a:t>one</a:t></a:r><g:r xmlns:g="{ENCODED}"><g:rPr lang="en-US"/><g:t>two</g:t></g:r></a:p>{}"#,
        &source[..start],
        &source[end..]
    );
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let bold = TextProperties::default().with_bold(Some(true));
    let after = stage(&xml, &[TextAssignment::new(target, bold)])?;
    assert!(
        after.contains(r#"<a:rPr lang="en-US" b="1"/><a:t>one</a:t>"#),
        "{after}"
    );
    assert!(
        after.contains(r#"<g:rPr lang="en-US" b="1"/><g:t>two</g:t>"#),
        "{after}"
    );
    Ok(())
}

#[test]
fn a_colour_replaces_a_fill_that_declares_its_own_namespace() -> Result<()> {
    for uri in [
        "http://schemas.openxmlformats.org/drawingml/2006/main",
        "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n",
    ] {
        let xml = with_paragraphs(&format!(
            r#"<a:p><a:r><a:rPr lang="en-US"><q:solidFill xmlns:q="{uri}"><a:srgbClr val="BB6633"/></q:solidFill></a:rPr><a:t>alpha</a:t></a:r></a:p>"#
        ))?;
        let colour = TextProperties::default().with_color(Some(Rgb([0x11, 0x22, 0x33])));
        let after = stage(&xml, &[TextAssignment::new(run(0, 0), colour)])?;
        assert!(!after.contains("BB6633"), "{after}");
        assert_eq!(after.matches(r#"val="112233""#).count(), 1, "{after}");
        assert_eq!(after.matches("solidFill").count(), 2, "{after}");
    }
    // A declaration still used by content that passes through is kept.
    let xml = with_paragraphs(
        r#"<a:p><a:r><a:rPr lang="en-US"><q:solidFill xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:v="urn:v"><a:srgbClr val="BB6633"><v:keep/></a:srgbClr></q:solidFill></a:rPr><a:t>alpha</a:t></a:r></a:p>"#,
    )?;
    let colour = TextProperties::default().with_color(Some(Rgb([0x11, 0x22, 0x33])));
    assert!(stage(&xml, &[TextAssignment::new(run(0, 0), colour)]).is_err());
    Ok(())
}

#[test]
fn paragraph_replacement_removes_runs_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let literal = r#"<a:r><a:rPr lang="en-US"/><a:t>Learning</a:t></a:r>"#;
    let encoded = format!(r#"<g:r xmlns:g="{ENCODED}"><g:rPr lang="de-DE"/><g:t>Wide</g:t></g:r>"#);
    let paragraph = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    for runs in [
        format!("{literal}{encoded}"),
        format!("{encoded}{literal}"),
        format!("{literal}{encoded}{literal}"),
        encoded.clone(),
    ] {
        let xml = with_paragraphs(&format!("<a:p>{runs}</a:p>"))?;
        for properties in [
            TextProperties::default().with_text("Edited"),
            TextProperties::default()
                .with_text("Edited")
                .with_bold(Some(true)),
            TextProperties::default().with_text(""),
        ] {
            let after = stage(&xml, &[TextAssignment::new(paragraph, properties)])?;
            let body = &after[after.find("<a:p>").unwrap()..];
            let body = &body[..body.find("</a:p>").unwrap()];
            assert!(!body.contains("Wide"), "{runs}: {body}");
            assert!(!body.contains("Learning"), "{runs}: {body}");
            assert_eq!(
                body.contains("Edited"),
                properties.text() != Some(""),
                "{runs}: {body}"
            );
        }
    }
    Ok(())
}

#[test]
fn cell_fills_replace_paints_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let cell = source.find("<a:tc>").unwrap();
    let end = source[cell..].find("</a:tc>").unwrap() + cell;
    let body_end = source[cell..end].find("</a:txBody>").unwrap() + cell + "</a:txBody>".len();
    let target = TextTarget::Cell {
        shape: at(1),
        row: at(0),
        column: at(0),
    };
    let green = TextProperties::default().with_fill(Some(CellFill::Rgb(Rgb([0, 0xFF, 0]))));
    for (inner, expected) in [
        (
            r#"<g:solidFill><g:srgbClr val="AA0000"/></g:solidFill>"#,
            r#"<g:solidFill><g:srgbClr val="00FF00"/></g:solidFill></g:tcPr>"#,
        ),
        (
            r#"<g:lnL w="12700"><g:solidFill><g:srgbClr val="00AA00"/></g:solidFill></g:lnL>"#,
            r#"</g:lnL><g:solidFill><g:srgbClr val="00FF00"/></g:solidFill></g:tcPr>"#,
        ),
    ] {
        let xml = format!(
            r#"{}<g:tcPr xmlns:g="{ENCODED}" marL="25400">{inner}</g:tcPr>{}"#,
            &source[..body_end],
            &source[end..]
        );
        let after = stage(&xml, &[TextAssignment::new(target, green)])?;
        let cell = &after[after.find("<a:tc>").unwrap()..];
        let cell = &cell[..cell.find("</a:tc>").unwrap()];
        assert!(cell.contains(expected), "{cell}");
        assert!(!cell.contains("AA0000"), "{cell}");
        // The same paint again changes nothing.
        let again = stage(&after, &[TextAssignment::new(target, green)])?;
        assert_eq!(again, after);
    }
    Ok(())
}

#[test]
fn cell_margins_edit_properties_bound_through_a_reference() -> Result<()> {
    let source = String::from_utf8(slide_xml(&deck()?)?).unwrap();
    let cell = source.find("<a:tc>").unwrap();
    let end = source[cell..].find("</a:tc>").unwrap() + cell;
    let body_end = source[cell..end].find("</a:txBody>").unwrap() + cell + "</a:txBody>".len();
    for uri in [
        "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n",
        "http://schemas.openxmlformats.org/drawingml/2006/main",
    ] {
        let xml = format!(
            r#"{}<q:tcPr xmlns:q="{uri}" marL="25400"/>{}"#,
            &source[..body_end],
            &source[end..]
        );
        let target = TextTarget::Cell {
            shape: at(1),
            row: at(0),
            column: at(0),
        };
        let margin =
            TextProperties::default().with_cell_margin(super::CellMargin::Left, Some(50800));
        let after = stage(&xml, &[TextAssignment::new(target, margin)])?;
        let cell = &after[after.find("<a:tc>").unwrap()..];
        let cell = &cell[..cell.find("</a:tc>").unwrap()];
        assert!(
            cell.contains(&format!(r#"<q:tcPr xmlns:q="{uri}" marL="50800"/>"#)),
            "{cell}"
        );
        assert_eq!(cell.matches("tcPr").count(), 1, "{cell}");
    }
    Ok(())
}

#[test]
fn a_split_keeps_a_leading_byte_order_mark_as_text() -> Result<()> {
    let span = TextTarget::RunSpan {
        shape: at(0),
        paragraph: at(0),
        run: at(0),
        start: '\u{feff}'.len_utf8(),
        end: '\u{feff}'.len_utf8() + 5,
    };
    let bold = TextProperties::default().with_bold(Some(true));
    let xml = with_paragraphs(
        "<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>\u{feff}<![CDATA[Learning]]></a:t></a:r></a:p>",
    )?;
    let after = stage(&xml, &[TextAssignment::new(span, bold)])?;
    assert!(
        after.contains(
            "<a:t>\u{feff}</a:t></a:r><a:r><a:rPr lang=\"en-US\" b=\"1\"/><a:t>Learn</a:t>"
        ),
        "{after}"
    );
    assert!(after.contains("<a:t>ing</a:t>"), "{after}");
    Ok(())
}

#[test]
fn new_run_properties_are_ordered_among_children_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let edit = |properties| [TextAssignment::new(run(0, 0), properties)];
    for landmark in ["extLst", "rtl", "hlinkMouseOver"] {
        let xml = with_paragraphs(&format!(
            r#"<a:p><a:r><a:rPr lang="en-US"><g:{landmark} xmlns:g="{ENCODED}"/></a:rPr><a:t>alpha</a:t></a:r></a:p>"#
        ))?;
        for properties in [
            TextProperties::default().with_character_format(super::CharacterFormat {
                east_asian: Some(Some("Face")),
                ..super::CharacterFormat::default()
            }),
            TextProperties::default().with_latin(Some("Face")),
        ] {
            let after = stage(&xml, &edit(properties))?;
            let inserted = after.find(r#"typeface="Face""#).expect("inserted font");
            let landmark_at = after.find(&format!("<g:{landmark}")).unwrap();
            assert!(inserted < landmark_at, "{after}");
        }
    }
    // A slot held by a lexical child and a decoded one stays ambiguous.
    let xml = with_paragraphs(&format!(
        r#"<a:p><a:r><a:rPr lang="en-US"><a:ea typeface="Old"/><g:ea xmlns:g="{ENCODED}" typeface="Old"/></a:rPr><a:t>alpha</a:t></a:r></a:p>"#
    ))?;
    let east_asian = TextProperties::default().with_character_format(super::CharacterFormat {
        east_asian: Some(Some("Face")),
        ..super::CharacterFormat::default()
    });
    assert!(stage(&xml, &edit(east_asian)).is_err());
    Ok(())
}

#[test]
fn generated_formatting_reads_through_its_decoded_owner() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let color = TextProperties::default().with_color(Some(Rgb([0x22, 0x88, 0xAA])));
    // A run bound through a reference takes generated children in its own
    // prefix, and so does a property block bound through one.
    for xml in [
        format!(
            r#"<a:p><g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR"/><g:t>beta</g:t></g:r><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r></a:p>"#
        ),
        format!(
            r#"<a:p><a:r><q:rPr xmlns:q="{ENCODED}" lang="de-DE"><q:ea typeface="Old"/></q:rPr><a:t>alpha</a:t></a:r></a:p>"#
        ),
    ] {
        let xml = with_paragraphs(&xml)?;
        let after = stage(&xml, &[TextAssignment::new(shape_target(), color)])?;
        // Every property block, lexical or decoded, carries the colour.
        let blocks = after.matches("rPr ").count();
        assert_eq!(after.matches(r#"val="2288AA""#).count(), blocks, "{after}");
    }
    Ok(())
}

#[test]
fn paragraph_text_and_formatting_read_their_slots_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://sche&#109;as.openxmlformats.org/drawingml/2006/main";
    let paragraph = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    let edit = TextProperties::default()
        .with_text("Edited")
        .with_bold(Some(true));
    for (xml, expected) in [
        (
            format!(
                r#"<a:p><a:r><a:rPr lang="en-US"/><g:t xmlns:g="{ENCODED}">alpha</g:t></a:r></a:p>"#
            ),
            r#"<a:rPr lang="en-US" b="1"/><a:t>Edited</a:t>"#.to_owned(),
        ),
        (
            format!(
                r#"<a:p><a:r><g:rPr xmlns:g="{ENCODED}" lang="en-US"/><a:t>alpha</a:t></a:r></a:p>"#
            ),
            format!(r#"<g:rPr xmlns:g="{ENCODED}" lang="en-US" b="1"/><a:t>Edited</a:t>"#),
        ),
        (
            format!(
                r#"<a:p><g:pPr xmlns:g="{ENCODED}" algn="ctr"/><a:r><a:rPr lang="en-US"/><a:t>alpha</a:t></a:r></a:p>"#
            ),
            format!(
                r#"<g:pPr xmlns:g="{ENCODED}" algn="ctr"/><a:r><a:rPr lang="en-US" b="1"/><a:t>Edited</a:t>"#
            ),
        ),
    ] {
        let after = stage(
            &with_paragraphs(&xml)?,
            &[TextAssignment::new(paragraph, edit)],
        )?;
        assert!(after.contains(&expected), "{after}");
        assert!(!after.contains("alpha"), "{after}");
    }
    Ok(())
}

/// `with_paragraphs` with `declarations` on the first text body.
fn with_body_paragraphs(declarations: &str, paragraphs: &str) -> Result<String> {
    let xml = with_paragraphs(paragraphs)?;
    let at = xml.find("<p:txBody").unwrap() + "<p:txBody".len();
    Ok(format!("{}{declarations}{}", &xml[..at], &xml[at..]))
}

/// The expanded names in the first shape's text body of `xml`.
fn body_names(xml: &str) -> Vec<String> {
    let start = xml.find("<p:txBody").unwrap();
    let end = xml[start..].find("</p:txBody>").unwrap() + start + "</p:txBody>".len();
    let scope = super::expanded::scopes_at(xml.as_bytes(), &[start]).unwrap();
    super::expanded::names(&xml.as_bytes()[start..end], &scope[0])
        .unwrap()
        .iter()
        .map(ToString::to_string)
        .collect()
}

#[test]
fn whole_shape_replacement_keeps_the_inherited_namespaces_of_its_templates() -> Result<()> {
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    for (declarations, first, second, kept) in [
        // The template's prefix is bound on the body; the paragraph new
        // paragraphs copy binds it to another namespace.
        (
            format!(r#" xmlns:q="{DML}""#),
            r#"<a:r><q:rPr lang="en-US"></q:rPr><a:t>One</a:t></a:r>"#,
            r#"<a:p xmlns:q="urn:unrelated">"#,
            "drawingml/2006/main}rPr",
        ),
        // A vendor extension's prefix is rebound the same way.
        (
            r#" xmlns:v="urn:vendor""#.to_owned(),
            r#"<a:r><a:rPr lang="en-US"><a:extLst><a:ext uri="urn:ext"><v:tag/></a:ext></a:extLst></a:rPr><a:t>One</a:t></a:r>"#,
            r#"<a:p xmlns:v="urn:other">"#,
            "urn:vendor}tag",
        ),
    ] {
        let xml = with_body_paragraphs(
            &declarations,
            &format!(
                r#"<g:p xmlns:g="{ENCODED_DML}">{first}</g:p>{second}<a:r><a:rPr lang="en-US"/><a:t>Two</a:t></a:r></a:p>"#
            ),
        )?;
        for properties in [
            TextProperties::default().with_text("Replaced"),
            TextProperties::default()
                .with_text("Replaced")
                .with_bold(Some(true)),
        ] {
            let after = stage(
                &xml,
                &[TextAssignment::new(
                    TextTarget::Shape { shape: at(0) },
                    properties,
                )],
            )?;
            let names = body_names(&after);
            assert!(names.iter().any(|name| name.ends_with(kept)), "{after}");
            assert!(
                !names
                    .iter()
                    .any(|name| name.contains("unrelated") || name.contains("other")),
                "{after}"
            );
        }
    }
    Ok(())
}

const ENCODED_DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";

#[test]
fn carriage_returns_before_a_line_break_count_the_lines_they_write() -> Result<()> {
    let xml = with_paragraphs(
        r#"<a:p><a:r><a:rPr lang="de-DE"><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></a:ext></a:extLst></a:rPr><a:t>First</a:t></a:r></a:p>"#,
    )?;
    for target in [
        TextTarget::Paragraph {
            shape: at(0),
            paragraph: at(0),
        },
        TextTarget::Shape { shape: at(0) },
    ] {
        for text in ["\r\r\n\r\r", "A\n\r\r\n"] {
            let lines = TextProperties::default()
                .with_text(text)
                .with_bold(Some(true));
            let result = stage(&xml, &[TextAssignment::new(target, lines)]);
            assert_eq!(
                refusal(result),
                litchi_core::edit::RefusalKind::UnsupportedContent
            );
        }
    }
    Ok(())
}

#[test]
fn replacement_lines_keep_the_template_comments_once() -> Result<()> {
    for run in [
        r#"<a:r><a:rPr lang="de-DE"><!--Marker--><a:latin typeface="Keep"/></a:rPr><a:t>First</a:t></a:r>"#.to_owned(),
        format!(
            r#"<g:r xmlns:g="{ENCODED_DML}"><g:rPr lang="de-DE"><!--Marker--><g:latin typeface="Keep"/></g:rPr><g:t>First</g:t></g:r>"#
        ),
    ] {
        let xml = with_paragraphs(&format!(
            r#"<a:p><a:pPr algn="ctr"><!--Para--></a:pPr>{run}<a:endParaRPr lang="de-DE"><!--End--></a:endParaRPr></a:p>"#
        ))?;
        for target in [
            TextTarget::Paragraph {
                shape: at(0),
                paragraph: at(0),
            },
            TextTarget::Shape { shape: at(0) },
        ] {
            let lines = TextProperties::default()
                .with_text("Alpha\nOmega")
                .with_bold(Some(true));
            let after = stage(&xml, &[TextAssignment::new(target, lines)])?;
            for note in ["<!--Marker-->", "<!--Para-->", "<!--End-->"] {
                assert_eq!(after.matches(note).count(), 1, "{note} {after}");
            }
            assert!(after.matches(r#"typeface="Keep""#).count() >= 2, "{after}");
        }
    }
    Ok(())
}

#[test]
fn replacement_lines_repeat_formatting_spaced_with_encoded_whitespace() -> Result<()> {
    for gap in ["&#x20;", "&#32;", "&#xA;", "<![CDATA[ ]]>"] {
        let xml = with_paragraphs(&format!(
            r#"<a:p><a:r><a:rPr lang="en-US">{gap}<a:latin typeface="Cascadia"/></a:rPr><a:t>Original</a:t></a:r></a:p>"#
        ))?;
        let target = TextTarget::Paragraph {
            shape: at(0),
            paragraph: at(0),
        };
        let lines = TextProperties::default().with_text("Alpha\nOmega");
        let after = stage(&xml, &[TextAssignment::new(target, lines)])?;
        // Both runs and the break between them.
        assert_eq!(
            after.matches(r#"typeface="Cascadia""#).count(),
            3,
            "{after}"
        );
    }
    // Text spelled with a reference is still refused.
    let xml = with_paragraphs(
        r#"<a:p><a:r><a:rPr lang="en-US">&#x41;<a:latin typeface="Cascadia"/></a:rPr><a:t>Original</a:t></a:r></a:p>"#,
    )?;
    let lines = TextProperties::default().with_text("Alpha\nOmega");
    let target = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    assert_eq!(
        refusal(stage(&xml, &[TextAssignment::new(target, lines)])),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
    Ok(())
}

#[test]
fn new_paragraphs_refuse_to_repeat_an_identity_of_the_paragraph_properties() -> Result<()> {
    let xml = with_paragraphs(
        r#"<a:p><a:pPr><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Para9"/></a:ext></a:extLst></a:pPr><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p>"#,
    )?;
    let target = TextTarget::Shape { shape: at(0) };
    let after = stage(
        &xml,
        &[TextAssignment::new(
            target,
            TextProperties::default().with_text("Single"),
        )],
    )?;
    assert_eq!(after.matches("Para9").count(), 1, "{after}");
    assert_eq!(
        refusal(stage(
            &xml,
            &[TextAssignment::new(
                target,
                TextProperties::default().with_text("A\nB")
            )],
        )),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
    Ok(())
}

#[test]
fn paragraph_and_run_edits_reach_markup_bound_through_a_reference() -> Result<()> {
    const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
    let paragraph = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(0),
    };
    let second = TextTarget::Paragraph {
        shape: at(0),
        paragraph: at(1),
    };
    // A paragraph bound through the text body's declaration is the first
    // paragraph, as a decoding reader counts it.
    let declared = with_paragraphs(
        r#"<q:p><q:pPr algn="ctr"/><q:r><q:rPr lang="fr-FR" b="1"/><q:t>One</q:t></q:r><q:endParaRPr lang="ja-JP"/></q:p><a:p><a:r><a:rPr lang="de-DE"/><a:t>Two</a:t></a:r></a:p>"#,
    )?;
    assert!(declared.contains("<p:txBody>"), "{declared}");
    let declared = declared.replacen(
        "<p:txBody>",
        &format!(r#"<p:txBody xmlns:q="{ENCODED}">"#),
        1,
    );
    let after = stage(
        &declared,
        &[TextAssignment::new(
            paragraph,
            TextProperties::default().with_text("A"),
        )],
    )?;
    assert!(
        after.contains(r#"<q:p><q:pPr algn="ctr"/><q:r><q:rPr lang="fr-FR" b="1"/><q:t>A</q:t></q:r><q:endParaRPr lang="ja-JP"/></q:p><a:p><a:r><a:rPr lang="de-DE"/><a:t>Two</a:t></a:r></a:p>"#),
        "{after}"
    );
    let after = stage(
        &declared,
        &[TextAssignment::new(
            paragraph,
            TextProperties::default().with_text("A\nB"),
        )],
    )?;
    assert!(
        after.contains(r#"<q:t>A</q:t></q:r><q:br><q:rPr lang="fr-FR" b="1"/></q:br><q:r><q:rPr lang="fr-FR" b="1"/><q:t>B</q:t></q:r><q:endParaRPr lang="ja-JP"/></q:p><a:p><a:r><a:rPr lang="de-DE"/><a:t>Two</a:t>"#),
        "{after}"
    );
    let after = stage(
        &declared,
        &[TextAssignment::new(
            second,
            TextProperties::default().with_text("Changed"),
        )],
    )?;
    assert!(
        after.contains(r#"<q:t>One</q:t></q:r><q:endParaRPr lang="ja-JP"/></q:p><a:p><a:r><a:rPr lang="de-DE"/><a:t>Changed</a:t>"#),
        "{after}"
    );
    for (target, properties, expected) in [
        (
            run(0, 0),
            TextProperties::default()
                .with_kind_position()
                .with_text("Run"),
            r#"<q:r><q:rPr lang="fr-FR" b="1"/><q:t>Run</q:t></q:r>"#,
        ),
        (
            run(0, 0),
            TextProperties::default()
                .with_kind_position()
                .with_italic(Some(true)),
            r#"<q:r><q:rPr lang="fr-FR" b="1" i="1"/><q:t>One</q:t></q:r>"#,
        ),
        (
            paragraph,
            TextProperties::default().with_italic(Some(true)),
            r#"<q:r><q:rPr lang="fr-FR" b="1" i="1"/><q:t>One</q:t></q:r>"#,
        ),
    ] {
        let after = stage(&declared, &[TextAssignment::new(target, properties)])?;
        assert!(after.contains(expected), "{after}");
        assert!(
            after.contains(r#"<a:rPr lang="de-DE"/><a:t>Two</a:t>"#),
            "{after}"
        );
    }
    // A run bound through its own declaration is the paragraph's first run.
    let own = with_paragraphs(&format!(
        r#"<a:p><g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR" sz="2200"/><g:t>Deep</g:t></g:r><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p>"#
    ))?;
    for (target, properties, expected) in [
        (
            run(0, 0),
            TextProperties::default()
                .with_kind_position()
                .with_text("Changed"),
            format!(
                r#"<g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR" sz="2200"/><g:t>Changed</g:t></g:r><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r>"#
            ),
        ),
        (
            run(0, 0),
            TextProperties::default()
                .with_kind_position()
                .with_bold(Some(true)),
            format!(
                r#"<g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR" sz="2200" b="1"/><g:t>Deep</g:t></g:r><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r>"#
            ),
        ),
        (
            run(0, 1),
            TextProperties::default()
                .with_kind_position()
                .with_text("Changed"),
            format!(
                r#"<g:r xmlns:g="{ENCODED}"><g:rPr lang="fr-FR" sz="2200"/><g:t>Deep</g:t></g:r><a:r><a:rPr lang="en-US"/><a:t>Changed</a:t></a:r>"#
            ),
        ),
    ] {
        let after = stage(&own, &[TextAssignment::new(target, properties)])?;
        assert!(after.contains(&expected), "{after}");
    }
    // A field or line break bound that way holds its physical position too,
    // as main's writer counts it: a path position selects among every
    // run-like child.
    let field = format!(
        r#"<g:fld xmlns:g="{ENCODED}" id="{{AA7764CB-4B8E-4560-8E23-F5A375C4F216}}"><g:t>F</g:t></g:fld>"#
    );
    let brk = format!(r#"<g:br xmlns:g="{ENCODED}"/>"#);
    let runs = r#"<a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r><a:r><a:rPr lang="it-IT"/><a:t>Two</a:t></a:r>"#;
    let text = TextProperties::default()
        .with_kind_position()
        .with_text("Changed");
    let xml = with_paragraphs(&format!("<a:p>{field}{runs}</a:p>"))?;
    let after = stage(&xml, &[TextAssignment::new(run(0, 0), text)])?;
    assert!(
        after.contains(&format!(
            r#"<g:fld xmlns:g="{ENCODED}" id="{{AA7764CB-4B8E-4560-8E23-F5A375C4F216}}"><g:t>Changed</g:t></g:fld>{runs}"#
        )),
        "{after}"
    );
    for other in [&field, &brk] {
        let xml = with_paragraphs(&format!("<a:p>{other}{runs}</a:p>"))?;
        let after = stage(&xml, &[TextAssignment::new(run(0, 1), text)])?;
        assert!(
            after.contains(&format!(
                r#"{other}<a:r><a:rPr lang="en-US"/><a:t>Changed</a:t></a:r><a:r><a:rPr lang="it-IT"/><a:t>Two</a:t>"#
            )),
            "{after}"
        );
    }
    // A text run bound that way after a field keeps the field's position.
    let decoded = format!(
        r#"<a:p><g:r xmlns:g="{ENCODED}"><a:rPr lang="de-DE"/><a:t>X</a:t></g:r><a:fld id="{{C07764CB-4B8E-4560-8E23-F5A375C4F216}}" type="slidenum"><a:rPr lang="es-MX"/><a:t>Field</a:t></a:fld><a:r><a:rPr lang="fr-FR"/><a:t>Y</a:t></a:r></a:p>"#
    );
    let xml = with_paragraphs(&decoded)?;
    for (position, expected) in [
        (0, r#"<a:rPr lang="de-DE" b="1"/><a:t>X</a:t>"#),
        (1, r#"<a:rPr lang="es-MX" b="1"/><a:t>Field</a:t>"#),
        (2, r#"<a:rPr lang="fr-FR" b="1"/><a:t>Y</a:t>"#),
    ] {
        let bold = TextProperties::default()
            .with_kind_position()
            .with_bold(Some(true));
        let after = stage(&xml, &[TextAssignment::new(run(0, position), bold)])?;
        assert!(after.contains(expected), "{position} {after}");
        assert_eq!(after.matches(r#"b="1""#).count(), 1, "{after}");
    }
    Ok(())
}
