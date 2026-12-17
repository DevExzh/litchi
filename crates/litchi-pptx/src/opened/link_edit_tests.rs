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

/// The expanded names of the elements and attributes of the first shape's
/// first run, read where the slide puts them.
fn run_names(package: &Package) -> Vec<String> {
    let xml = slide(package);
    let start = xml.find("<a:r>").unwrap();
    let end = xml[start..].find("</a:r>").unwrap() + start + "</a:r>".len();
    let scope = super::expanded::scopes_at(xml.as_bytes(), &[start]).unwrap();
    super::expanded::names(&xml.as_bytes()[start..end], &scope[0])
        .unwrap()
        .iter()
        .map(ToString::to_string)
        .collect()
}

#[test]
fn retargeting_keeps_the_namespaces_of_retained_click_content() -> Result<()> {
    const EXTENSION: &str =
        r#"<a:extLst><a:ext uri="urn:custom"><r:detail r:value="MARKER26"/></a:ext></a:extLst>"#;
    for (paragraph, click) in [
        // The relationship prefix is bound to another namespace above the
        // click, and the click's extension uses it.
        (
            r#"<a:p xmlns:r="urn:ancestor">"#,
            format!(r#"<a:hlinkClick action="ppaction://noaction" tooltip="old">{EXTENSION}</a:hlinkClick>"#),
        ),
        // A declaration of a prefix named like the relationship attribute.
        (
            r#"<a:p xmlns:id="urn:ancestor">"#,
            r#"<a:hlinkClick action="ppaction://noaction" tooltip="old" xmlns:id="urn:vendor"><a:extLst><a:ext uri="urn:custom"><id:detail id:value="MARKER26"/></a:ext></a:extLst></a:hlinkClick>"#.to_owned(),
        ),
    ] {
        let package = deck(&format!(
            r#"{paragraph}<a:r><a:rPr lang="en-US">{click}</a:rPr><a:t>One</a:t></a:r></a:p>"#
        ));
        let before = run_names(&package);
        let mut edit = package.edit()?;
        assert!(edit.set_text_run_hyperlink(
            0usize,
            0usize,
            Position::new(0),
            Position::new(0),
            Some(&link("https://example.org/new")),
        )?);
        let after_package = edit.commit()?.into_package();
        let after = run_names(&after_package);
        // Only the written attributes differ: the relationship id is added,
        // the action goes and the tooltip goes.
        let kept: Vec<&String> = before
            .iter()
            .filter(|name| !name.ends_with("action") && !name.ends_with("tooltip"))
            .collect();
        let rewritten: Vec<&String> = after
            .iter()
            .filter(|name| !name.contains("relationships}id"))
            .collect();
        assert_eq!(kept, rewritten, "{}", slide(&after_package));
        assert!(
            after.iter().any(|name| name.contains("relationships}id")),
            "{after:?}"
        );
    }
    Ok(())
}

#[test]
fn a_click_bound_through_an_encoded_relationship_declaration_is_retargeted() -> Result<()> {
    let package = deck(
        r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick action="ppaction://noaction" tooltip="old" xmlns:r="http://schemas.openxmlformats.org/off&#105;ceDocument/2006/relationships" history="1"></a:hlinkClick></a:rPr><a:t>One</a:t></a:r></a:p>"#,
    );
    let mut edit = package.edit()?;
    assert!(edit.set_text_run_hyperlink(
        0usize,
        0usize,
        Position::new(0),
        Position::new(0),
        Some(&link("https://example.org/new")),
    )?);
    let after = slide(&edit.commit()?.into_package());
    let click = &after[after.find("<a:hlinkClick").unwrap()..];
    let click = &click[..click.find('>').unwrap()];
    // The click keeps its declaration, which a reader does not recognize
    // as the relationship namespace, and writes the id under a prefix
    // declared as spelled, which it does.
    assert!(click.contains(r#"history="1""#), "{click}");
    assert!(
        click.contains(
            r#"xmlns:r="http://schemas.openxmlformats.org/off&#105;ceDocument/2006/relationships""#
        ),
        "{click}"
    );
    assert!(
        click.contains(r#" xmlns:r1="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r1:id="rId"#),
        "{click}"
    );
    Ok(())
}

#[test]
fn a_click_extension_with_attributes_named_like_the_written_ones_is_kept() -> Result<()> {
    let ext = r#"<a:extLst><a:ext uri="{9D8B9621-8C41-4DB4-A83F-28BE28FCA427}"><v:q xmlns:v="urn:x" action="tag" tooltip="note"/></a:ext></a:extLst>"#;
    let package = deck(&format!(
        r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick action="ppaction://noaction" tooltip="old" history="1">{ext}</a:hlinkClick></a:rPr><a:t>One</a:t></a:r></a:p>"#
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
    assert!(after.contains(ext), "{after}");
    assert!(after.contains(r#"history="1""#), "{after}");
    assert!(!after.contains(r#"tooltip="old""#), "{after}");
    Ok(())
}

#[test]
fn a_click_with_an_empty_extension_list_is_removed() -> Result<()> {
    for list in ["<a:extLst/>", "<a:extLst> </a:extLst>"] {
        let package = deck(&format!(
            r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick action="ppaction://noaction" tooltip="old">{list}</a:hlinkClick></a:rPr><a:t>One</a:t></a:r></a:p>"#
        ));
        let mut edit = package.edit()?;
        assert!(edit.set_text_run_hyperlink(
            0usize,
            0usize,
            Position::new(0),
            Position::new(0),
            None
        )?);
        let after = slide(&edit.commit()?.into_package());
        assert!(!after.contains("hlinkClick"), "{after}");
    }
    Ok(())
}

#[test]
fn removing_an_absent_link_is_a_no_op_beside_paragraphs_bound_through_a_reference() -> Result<()> {
    let package = deck(&format!(
        r#"<g:p xmlns:g="{ENCODED}"><a:r><a:rPr lang="en-US"/><a:t>Hidden</a:t></a:r></g:p><a:p><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>Two</a:t></a:r></a:p>"#
    ));
    let mut edit = package.edit()?;
    assert!(!edit.set_run_hyperlink(0usize, 0usize, Position::new(0), Position::new(0), None)?);
    let mut edit = package.edit()?;
    assert!(!edit.set_text_run_hyperlink(
        0usize,
        0usize,
        Position::new(0),
        Position::new(0),
        None
    )?);
    // A link the decoding reader would place differently is still refused.
    let mut edit = package.edit()?;
    let result = edit.set_run_hyperlink(
        0usize,
        0usize,
        Position::new(0),
        Position::new(0),
        Some(&link("https://example.org/new")),
    );
    assert!(matches!(result, Err(Error::Refused(_))), "{result:?}");
    Ok(())
}

#[test]
fn a_new_click_takes_a_drawing_prefix_bound_where_it_goes() -> Result<()> {
    // The run properties rebind the shape's DrawingML prefix.
    let package = deck(
        r#"<a:p><a:r><q:rPr xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a="urn:else" lang="es-MX"></q:rPr><a:t>One</a:t></a:r></a:p>"#,
    );
    for shape in [true, false] {
        let mut edit = package.edit()?;
        let link = link("https://example.org/new");
        if shape {
            assert!(edit.set_shape_hyperlink(0usize, 0usize, Some(&link))?);
        } else {
            assert!(edit.set_text_run_hyperlink(
                0usize,
                0usize,
                Position::new(0),
                Position::new(0),
                Some(&link),
            )?);
        }
        let after = edit.commit()?.into_package();
        let names = run_names(&after);
        assert!(
            names
                .iter()
                .any(|name| name.contains("drawingml/2006/main}hlinkClick")),
            "{names:?}"
        );
        assert!(!names.iter().any(|name| name.contains("else")), "{names:?}");
    }
    Ok(())
}

#[test]
fn shape_text_lines_keep_template_comments_once_and_refuse_repeated_identities() -> Result<()> {
    // Comments and processing instructions in the template stay in the first
    // copy only.
    let package = deck(
        r#"<a:p><a:pPr algn="ctr"><!--Para--></a:pPr><a:r><a:rPr lang="de-DE"><!--Marker--><a:latin typeface="Keep"/></a:rPr><a:t>First</a:t></a:r><a:endParaRPr lang="de-DE"><!--End--></a:endParaRPr></a:p>"#,
    );
    let mut edit = package.edit()?;
    edit.set_shape_text(0_usize, 0_usize, "Alpha\nOmega\u{b}Tail")?;
    let after = slide(&edit.commit()?.into_package());
    for note in ["<!--Para-->", "<!--Marker-->", "<!--End-->"] {
        assert_eq!(after.matches(note).count(), 1, "{note} {after}");
    }
    assert_eq!(after.matches(r#"typeface="Keep""#).count(), 3, "{after}");
    assert!(after.contains("<a:t>Omega</a:t>") && after.contains("<a:t>Tail</a:t>"));

    // An identity in the copied markup may occur once: more lines are
    // refused, a single line is written.
    for paragraph in [
        r#"<a:p><a:r><a:rPr lang="de-DE"><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></a:ext></a:extLst></a:rPr><a:t>First</a:t></a:r></a:p>"#,
        r#"<a:p><a:pPr><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></a:ext></a:extLst></a:pPr><a:r><a:rPr lang="de-DE"/><a:t>First</a:t></a:r></a:p>"#,
    ] {
        let package = deck(paragraph);
        let mut edit = package.edit()?;
        let error = edit
            .set_shape_text(0_usize, 0_usize, "Alpha\nOmega")
            .and_then(|_| edit.commit().map(drop))
            .unwrap_err();
        assert!(matches!(error, Error::Refused(_)), "{error}");
        let package = deck(paragraph);
        let mut edit = package.edit()?;
        edit.set_shape_text(0_usize, 0_usize, "Alpha")?;
        let after = slide(&edit.commit()?.into_package());
        assert_eq!(after.matches("Once22").count(), 1, "{after}");
    }

    // A run made for an empty paragraph from its end-of-paragraph
    // properties is a copy of the end mark, which keeps them: a comment
    // stays on the end mark alone, and an identity refuses the copy.
    let package = deck(r#"<a:p><a:endParaRPr lang="de-DE"><!--OnceMarker--></a:endParaRPr></a:p>"#);
    let mut edit = package.edit()?;
    edit.set_shape_text(0_usize, 0_usize, "Fresh")?;
    let after = slide(&edit.commit()?.into_package());
    assert!(
        after.contains(r#"<a:p><a:r><a:rPr lang="de-DE"></a:rPr><a:t>Fresh</a:t></a:r><a:endParaRPr lang="de-DE"><!--OnceMarker--></a:endParaRPr></a:p>"#),
        "{after}"
    );
    for paragraph in [
        r#"<a:p><a:endParaRPr lang="de-DE"><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></a:ext></a:extLst></a:endParaRPr></a:p>"#,
        r#"<a:p><a:br/><a:endParaRPr lang="de-DE"><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></a:ext></a:extLst></a:endParaRPr></a:p>"#,
        r#"<a:p><u:endParaRPr xmlns:u="http://schemas.openxmlformats.org/drawingml/2006/main" lang="de-DE"><a:extLst><a:ext uri="urn:ext"><v:tag xmlns:v="urn:vendor" xml:id="Once22"/></a:ext></a:extLst></u:endParaRPr></a:p>"#,
    ] {
        let package = deck(paragraph);
        let mut edit = package.edit()?;
        let error = edit
            .set_shape_text(0_usize, 0_usize, "Fresh")
            .and_then(|_| edit.commit().map(drop))
            .unwrap_err();
        assert!(matches!(error, Error::Refused(_)), "{error}");
    }
    Ok(())
}
