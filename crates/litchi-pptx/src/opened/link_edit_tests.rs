//! Click edits through the text-run and run hyperlink setters.

use std::sync::Arc;

use litchi_core::Position;

use crate::hyperlinks::{Link, Target};
use crate::{Error, Package, Result};

const SHAPES: &[u8] = include_bytes!("../../../../test-data/ooxml/pptx/shapes.pptx");
const SLIDE: &str = "/ppt/slides/slide1.xml";
const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
const PARAGRAPH: &str = r#"<a:p><a:r><a:rPr lang="en-US" dirty="0" smtClean="0"/><a:t>Learning PPTX</a:t></a:r><a:endParaRPr lang="en-US" dirty="0"/></a:p>"#;

fn part_name() -> litchi_opc::PackURI {
    litchi_opc::PackURI::new(SLIDE).unwrap()
}

/// The fixture with the first shape's paragraph replaced by `paragraphs`.
fn deck(paragraphs: &str) -> Package {
    let mut package = Package::from_bytes(SHAPES).unwrap();
    let xml =
        String::from_utf8(package.opc.get_part(&part_name()).unwrap().blob().to_vec()).unwrap();
    assert!(xml.contains(PARAGRAPH));
    let xml = xml.replacen(PARAGRAPH, paragraphs, 1);
    Arc::make_mut(&mut package.opc)
        .get_part_mut(&part_name())
        .unwrap()
        .set_blob(xml.into_bytes());
    Package::from_bytes(&package.to_bytes().unwrap()).unwrap()
}

fn slide(package: &Package) -> String {
    String::from_utf8(package.opc.get_part(&part_name()).unwrap().blob().to_vec()).unwrap()
}

fn link(url: &str) -> Link {
    Link {
        target: Target::Url(url.into()),
        tooltip: None,
    }
}

const CLICK: &str = r#"<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" action="ppaction://noaction" xml:id="Click7"><a:snd r:embed="" name="ding"/><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once9"/></a:ext></a:extLst></a:hlinkClick>"#;

#[test]
fn a_text_run_link_after_a_break_and_a_field_keeps_the_click_content() -> Result<()> {
    let package = deck(&format!(
        r#"<a:p><a:br/><a:fld id="{{B0123456-1122-3344-AABB-CC0011223344}}" type="slidenum"><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US">{CLICK}</a:rPr><a:t>Linked</a:t></a:r></a:p>"#
    ));
    let mut edit = package.edit()?;
    assert!(edit.set_text_run_hyperlink(
        0usize,
        0usize,
        Position::new(0),
        Position::new(0),
        Some(&link("https://example.org/new")),
    )?);
    let after = slide(&edit.commit()?.into_package());
    let run = &after[after.find("<a:r><a:rPr").unwrap()..];
    let run = &run[..run.find("</a:r>").unwrap()];
    // The relationship and action change; the identity, the sound and the
    // extension stay, once.
    assert_eq!(after.matches(r#"xml:id="Click7""#).count(), 1, "{run}");
    assert_eq!(after.matches(r#"xml:id="Once9""#).count(), 1, "{run}");
    assert!(run.contains(r#"<a:snd r:embed="" name="ding"/>"#), "{run}");
    assert!(!run.contains("ppaction://noaction"), "{run}");
    assert!(run.contains(r#"r:id="rId"#), "{run}");
    // Removing it would lose the extension and the identity.
    let mut edit = package.edit()?;
    let err = edit
        .set_text_run_hyperlink(0usize, 0usize, Position::new(0), Position::new(0), None)
        .unwrap_err();
    assert!(matches!(err, Error::Refused(_)), "{err}");
    // A run position that counts the break and the field is the same run.
    let mut edit = package.edit()?;
    assert!(edit.set_run_hyperlink(
        0usize,
        0usize,
        Position::new(0),
        Position::new(2),
        Some(&link("https://example.org/new")),
    )?);
    Ok(())
}

#[test]
fn a_click_with_only_the_written_attributes_is_replaced_and_removed() -> Result<()> {
    let package = deck(
        r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" action="ppaction://noaction" tooltip="Old"/></a:rPr><a:t>Linked</a:t></a:r></a:p>"#,
    );
    let mut edit = package.edit()?;
    assert!(edit.set_text_run_hyperlink(
        0usize,
        0usize,
        Position::new(0),
        Position::new(0),
        None
    )?);
    let after = slide(&edit.commit()?.into_package());
    assert!(!after.contains("hlinkClick xmlns:r") && !after.contains("tooltip=\"Old\""));
    Ok(())
}

#[test]
fn a_text_run_link_refuses_a_run_a_decoding_reader_finds_at_its_address() -> Result<()> {
    let package = deck(&format!(
        r#"<g:p xmlns:g="{ENCODED}"><g:endParaRPr/></g:p><a:p><g:r xmlns:g="{ENCODED}"><g:t>Competitor</g:t></g:r></a:p><a:p><a:r><a:t>Intended</a:t></a:r><a:r><a:t>Three</a:t></a:r></a:p>"#
    ));
    for text_run in [true, false] {
        let mut edit = package.edit()?;
        let at = (Position::new(1), Position::new(0));
        let link = link("https://example.org/fresh");
        let result = if text_run {
            edit.set_text_run_hyperlink(0usize, 0usize, at.0, at.1, Some(&link))
        } else {
            edit.set_run_hyperlink(0usize, 0usize, at.0, at.1, Some(&link))
        };
        assert!(matches!(result, Err(Error::Refused(_))), "{result:?}");
    }
    Ok(())
}

#[test]
fn link_positions_past_the_text_are_reported_promptly() -> Result<()> {
    let package = deck(&format!(
        r#"<g:p xmlns:g="{ENCODED}"><g:endParaRPr/></g:p><a:p><a:r><a:t>One</a:t></a:r></a:p>"#
    ));
    let started = std::time::Instant::now();
    for (paragraph, run) in [(usize::MAX, 0), (0, usize::MAX), (usize::MAX, usize::MAX)] {
        let link = link("https://example.org/fresh");
        let mut edit = package.edit()?;
        let at = (Position::new(paragraph), Position::new(run));
        assert!(
            edit.set_run_hyperlink(0usize, 0usize, at.0, at.1, Some(&link))
                .is_err()
        );
        let mut edit = package.edit()?;
        assert!(
            edit.set_text_run_hyperlink(0usize, 0usize, at.0, at.1, Some(&link))
                .is_err()
        );
    }
    assert!(started.elapsed() < std::time::Duration::from_secs(10));
    Ok(())
}
