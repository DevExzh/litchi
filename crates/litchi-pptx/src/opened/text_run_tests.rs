//! Malformed DrawingML text-run markup is refused with a typed error by every
//! reader and opened-transaction verb, never a panic.
//!
//! An empty `a:t` inside an open `a:t` used to pass the scene reader and be
//! recorded by the text-run locator as a span that starts inside the
//! enclosing element's span; `set_shape_text` then sliced the slide with a
//! reversed range and panicked (`panic = "abort"` in release).

use std::panic::{AssertUnwindSafe, catch_unwind};

use litchi_opc::PackURI;

use super::ShapeTextReplacement;
use crate::{Error, Package, Result};

const SLIDE: &str = "/ppt/slides/slide1.xml";

fn text_box_package(texts: &[&str]) -> Result<Package> {
    let mut builder = crate::builder::Builder::new()?;
    let slide = builder.presentation()?.add_slide()?;
    for (index, text) in texts.iter().enumerate() {
        let offset = i64::try_from(index).map_err(|_| Error::Invalid("offset".into()))?;
        slide.add_text_box(text, 10, 20 + offset * 500, 300, 400);
    }
    let package = builder.build()?;
    Package::from_reader(std::io::Cursor::new(package.to_bytes()?))
}

fn slide_xml(package: &Package) -> Result<String> {
    let name = PackURI::new(SLIDE).map_err(Error::Uri)?;
    std::str::from_utf8(package.opc.get_part(&name)?.blob())
        .map(str::to_owned)
        .map_err(|error| Error::Xml(error.to_string()))
}

fn set_slide_xml(package: &mut Package, xml: Vec<u8>) -> Result<()> {
    let name = PackURI::new(SLIDE).map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&name)?
        .set_blob(xml);
    Ok(())
}

/// The reported reproduction: `<a:t>My` becomes `<a:t>M<a:t/>y`.
fn nested_empty_run_package() -> Result<Package> {
    let mut package = text_box_package(&["My text"])?;
    let xml = slide_xml(&package)?;
    let nested = xml.replacen("<a:t>My", "<a:t>M<a:t/>y", 1);
    assert_ne!(nested, xml, "the fixture edit must apply");
    set_slide_xml(&mut package, nested.into_bytes())?;
    Ok(package)
}

fn is_nested_text_refusal(error: &Error) -> bool {
    matches!(error, Error::Invalid(message) if message.contains("nested DrawingML text elements"))
}

#[test]
fn a_nested_empty_text_run_is_refused_by_set_shape_text_not_a_panic() -> Result<()> {
    let package = nested_empty_run_package()?;
    // Capture validates the package graph and the notes roots, not text runs,
    // so it still opens the deck; every verb that reads the runs refuses.
    let snapshot = package.opened_presentation()?;
    let mut edit = snapshot.edit();
    let outcome = catch_unwind(AssertUnwindSafe(|| edit.set_shape_text(0, 0, "x")));
    let error = outcome
        .expect("set_shape_text must not panic")
        .expect_err("a nested text run must be refused");
    assert!(is_nested_text_refusal(&error), "{error:?}");
    let batch = catch_unwind(AssertUnwindSafe(|| {
        edit.set_shape_texts(0, &[ShapeTextReplacement::at(0, "x")])
    }));
    let error = batch
        .expect("set_shape_texts must not panic")
        .expect_err("a nested text run must be refused");
    assert!(is_nested_text_refusal(&error), "{error:?}");
    Ok(())
}

#[test]
fn the_scene_reader_and_semantic_text_refuse_nested_text_runs_alike() -> Result<()> {
    let package = nested_empty_run_package()?;
    let presentation = package.presentation()?;
    let slide = presentation.slide(0)?.expect("slide");
    let scene_error = slide.shapes().expect_err("the scene reader must refuse");
    assert!(is_nested_text_refusal(&scene_error), "{scene_error:?}");
    let text_error = slide.text().expect_err("semantic text must refuse");
    assert!(is_nested_text_refusal(&text_error), "{text_error:?}");

    // A nested start tag was already refused by both, and still is.
    let mut package = text_box_package(&["My text"])?;
    let xml = slide_xml(&package)?.replacen("<a:t>My", "<a:t>M<a:t>z</a:t>y", 1);
    set_slide_xml(&mut package, xml.into_bytes())?;
    let presentation = package.presentation()?;
    let slide = presentation.slide(0)?.expect("slide");
    assert!(is_nested_text_refusal(&slide.shapes().expect_err("scene")));
    assert!(is_nested_text_refusal(&slide.text().expect_err("text")));
    Ok(())
}

#[test]
fn well_formed_empty_text_runs_still_edit() -> Result<()> {
    // Sibling empty runs are legitimate and keep working.
    let mut package = text_box_package(&["My text"])?;
    let xml = slide_xml(&package)?.replacen("</a:t></a:r>", "</a:t></a:r><a:r><a:t/></a:r>", 1);
    set_slide_xml(&mut package, xml.into_bytes())?;
    let snapshot = package.opened_presentation()?;
    let mut edit = snapshot.edit();
    assert!(edit.set_shape_text(0, 0, "edited")?);
    let commit = edit.commit()?;
    let scene_text = crate::shape::Scene::read(
        commit
            .snapshot()
            .package
            .get_part(&PackURI::new(SLIDE).map_err(Error::Uri)?)?
            .blob(),
        crate::shape::Limits::DEFAULT,
    )?
    .at(0)
    .map_err(|error| Error::Invalid(error.to_string()))?
    .common()
    .text()
    .map(str::to_owned);
    assert_eq!(scene_text.as_deref(), Some("edited"));
    Ok(())
}

/// Deterministic markup mutations inside the shapes' text bodies.
fn text_body_mutations(xml: &str) -> Vec<String> {
    const SNIPPETS: &[&str] = &[
        "<a:t/>",
        "<a:t>",
        "</a:t>",
        "<a:t>z</a:t>",
        "<a:t xml:space=\"preserve\"/>",
        "<a:r>",
        "</a:r>",
        "<a:r><a:t/></a:r>",
        "<a:br/>",
        "<!---->",
        "&amp;",
        "<![CDATA[c]]>",
        "<q:t/>",
        "<a:p>",
        "</a:p>",
    ];
    let mut variants = Vec::new();
    let mut search = 0usize;
    while let Some(relative) = xml[search..].find("<p:txBody>") {
        let body_start = search + relative;
        let body_end = body_start + xml[body_start..].find("</p:txBody>").expect("closed body");
        for position in body_start..=body_end {
            if !xml.is_char_boundary(position) {
                continue;
            }
            for snippet in SNIPPETS {
                let mut variant = String::with_capacity(xml.len() + snippet.len());
                variant.push_str(&xml[..position]);
                variant.push_str(snippet);
                variant.push_str(&xml[position..]);
                variants.push(variant);
            }
        }
        search = body_end + 1;
    }
    variants
}

#[test]
fn no_text_verb_panics_on_mutated_text_run_markup() -> Result<()> {
    let base = text_box_package(&["alpha", "b", "gamma ray"])?;
    let xml = slide_xml(&base)?;
    let variants = text_body_mutations(&xml);
    assert!(variants.len() > 1_000, "expected a broad mutation set");
    let mut refused = 0usize;
    let mut edited = 0usize;
    for (index, variant) in variants.iter().enumerate() {
        let mut package = Package::from_opc_package((*base.opc).clone())?;
        set_slide_xml(&mut package, variant.clone().into_bytes())?;
        let outcome = catch_unwind(AssertUnwindSafe(|| -> (usize, usize) {
            let mut refused = 0usize;
            let mut edited = 0usize;
            if let Ok(presentation) = package.presentation()
                && let Ok(Some(slide)) = presentation.slide(0)
            {
                let _ = slide.shapes();
                let _ = slide.text();
            }
            let Ok(snapshot) = package.opened_presentation() else {
                return (1, 0);
            };
            for shape in 0..3 {
                let mut edit = snapshot.edit();
                match edit.set_shape_text(0, shape, "replacement & <text>") {
                    Ok(_) => match edit.commit() {
                        Ok(_) => edited += 1,
                        Err(_) => refused += 1,
                    },
                    Err(_) => refused += 1,
                }
                let mut batch = snapshot.edit();
                if batch
                    .set_shape_texts(0, &[ShapeTextReplacement::at(shape, "batch")])
                    .is_err()
                {
                    refused += 1;
                }
            }
            (refused, edited)
        }));
        let (variant_refused, variant_edited) =
            outcome.unwrap_or_else(|_| panic!("variant {index} panicked:\n{variant}"));
        refused += variant_refused;
        edited += variant_edited;
    }
    println!(
        "text-run-mutations variants={} refused={refused} edited={edited}",
        variants.len()
    );
    assert!(refused > 0 && edited > 0);
    Ok(())
}

/// A leading UTF-8 byte-order mark is skipped by quick-xml without being
/// counted in its positions. Such a slide's text edit used to be refused (never
/// corrupted and never a panic); every position is now converted through the
/// reader origin, so the edit applies and the slide keeps its mark.
#[test]
fn a_byte_order_marked_slide_is_edited_correctly_and_keeps_its_mark() -> Result<()> {
    let mut package = text_box_package(&["My text"])?;
    let mut xml = vec![0xef, 0xbb, 0xbf];
    xml.extend_from_slice(slide_xml(&package)?.as_bytes());
    set_slide_xml(&mut package, xml)?;
    let snapshot = package.opened_presentation()?;
    let mut edit = snapshot.edit();
    let outcome = catch_unwind(AssertUnwindSafe(|| edit.set_shape_text(0, 0, "edited")));
    outcome
        .expect("a byte-order mark must not panic")
        .expect("a byte-order-marked slide is edited");
    let commit = edit.commit()?;
    let blob = commit
        .snapshot()
        .package
        .get_part(&PackURI::new(SLIDE).map_err(Error::Uri)?)?
        .blob()
        .to_vec();
    assert!(blob.starts_with(&[0xef, 0xbb, 0xbf]), "the mark is kept");
    let text = crate::shape::Scene::read(&blob, crate::shape::Limits::DEFAULT)?
        .at(0)
        .map_err(|error| Error::Invalid(error.to_string()))?
        .common()
        .text()
        .map(str::to_owned);
    assert_eq!(text.as_deref(), Some("edited"));
    Ok(())
}

#[test]
fn explicit_empty_text_body_can_be_cleared_and_filled_through_both_verbs() -> Result<()> {
    let source = text_box_package(&["original"])?;
    let mut edit = source.edit()?;
    assert!(edit.set_shape_text(0_usize, 0_usize, "")?);
    let cleared = edit.commit()?.into_package();
    let root = cleared.opened_presentation()?;
    let part = cleared.opc.get_part(root.slides()[0].part_name())?;
    let scene = crate::shape::Scene::read(part.blob(), crate::shape::Limits::DEFAULT)?;
    assert_eq!(scene.at(0)?.common().text(), Some(""));
    let mut edit = cleared.edit()?;
    assert!(!edit.set_shape_text(0_usize, 0_usize, "")?);
    assert_eq!(
        edit.set_shape_texts(
            0_usize,
            &[ShapeTextReplacement::new(0_usize.into(), "refilled")]
        )?,
        1
    );
    let filled = edit.commit()?.into_package();
    assert_eq!(filled.presentation()?.slides()?[0].text()?, "refilled");
    Ok(())
}

#[test]
fn shape_text_distributes_lines_and_inherits_the_last_paragraph_style() -> Result<()> {
    let mut package = text_box_package(&["old"])?;
    let xml = slide_xml(&package)?;
    let (start, end) = (xml.find("<a:p>").unwrap(), xml.find("</a:p>").unwrap() + 6);
    let mut xml = xml;
    xml.replace_range(start..end, r#"<a:p><a:pPr algn="l"/><a:r><a:rPr b="1"/><a:t>old</a:t></a:r><a:br/><a:r><a:t>line</a:t></a:r><a:endParaRPr lang="en-US"/></a:p><a:p><a:pPr algn="r"><a:tabLst><a:tab pos="12700"/></a:tabLst></a:pPr><a:r><a:rPr i="1"/><a:t>two</a:t></a:r><a:tab/><a:endParaRPr lang="de-DE"/></a:p>"#);
    set_slide_xml(&mut package, xml.into_bytes())?;
    let mut edit = package.edit()?;
    let text = "one & <two>\n\nthree\t ";
    edit.set_shape_texts(0, &[ShapeTextReplacement::at(0, text)])?;
    let package = Package::from_bytes(&edit.commit()?.package().to_bytes()?)?;
    let xml = slide_xml(&package)?;
    assert_eq!(xml.matches("<a:p>").count(), 3);
    assert_eq!(xml.matches(r#"<a:pPr algn="r">"#).count(), 2);
    assert_eq!(xml.matches(r#"<a:rPr i="1"/>"#).count(), 2);
    assert_eq!(xml.matches(r#"<a:endParaRPr lang="de-DE"/>"#).count(), 2);
    assert!(!xml.contains("<a:br") && !xml.contains("<a:tab/>"));
    assert_eq!(xml.matches(r#"<a:tab pos="12700"/>"#).count(), 2);
    let slide = package.presentation()?.slides()?.remove(0);
    assert_eq!(slide.shapes()?.at(0)?.common().text(), Some(text));

    let mut edit = package.edit()?;
    edit.set_shape_text(0, 0, "")?;
    let package = Package::from_bytes(&edit.commit()?.package().to_bytes()?)?;
    assert_eq!(slide_xml(&package)?.matches("<a:p>").count(), 1);
    assert_eq!(
        package
            .presentation()?
            .slides()?
            .remove(0)
            .shapes()?
            .at(0)?
            .common()
            .text(),
        Some("")
    );
    Ok(())
}

#[test]
fn leading_empty_paragraphs_and_inline_soft_breaks_keep_their_positions() -> Result<()> {
    let package = text_box_package(&["old"])?;
    let mut edit = package.edit()?;
    let text = "\n\nfirst\u{b}second\n";
    assert!(edit.set_shape_text(0, 0, text)?);
    let reopened = Package::from_bytes(&edit.commit()?.package().to_bytes()?)?;
    let slide = reopened.presentation()?.slides()?.remove(0);
    let body = slide.shapes()?.at(0)?.text_body()?.expect("text body");
    assert_eq!(body.text(), "\n\nfirst\nsecond\n");
    assert_eq!(body.paragraphs.len(), 4);
    assert!(matches!(
        body.paragraphs[2].runs[1].kind,
        litchi_drawingml::text::body::RunKind::Break
    ));
    Ok(())
}

#[test]
fn source_text_proof_folds_only_matching_trailing_plain_paragraphs() -> Result<()> {
    let package = text_box_package(&["text"])?;
    let xml = slide_xml(&package)?;
    let start = xml.find("<a:p>").unwrap();
    let end = xml.find("</a:p>").unwrap() + "</a:p>".len();
    let p = &xml[start..end];
    let digest = |body: &str| {
        let mut part = xml.clone();
        part.replace_range(start..end, body);
        super::xml::shape_text_skeleton_with_limits(part.as_bytes(), crate::shape::Limits::DEFAULT)
    };
    assert_eq!(digest(p)?, digest(&p.repeat(3))?);
    let bold = p.replace("lang=", r#"b="1" lang="#);
    assert_ne!(digest(p)?, digest(&format!("{p}{bold}"))?);
    assert_ne!(
        digest(&format!("{p}{bold}"))?,
        digest(&format!("{p}{p}{bold}"))?
    );
    for unsafe_to_duplicate in [
        p.replace("<a:r>", r#"<a:r future="opaque">"#),
        p.replace("lang=", r#"xmlns:x="urn:x" x:id="a" lang="#),
        p.replace("<a:r>", "<!--keep--><a:r>"),
    ] {
        assert_ne!(
            digest(&unsafe_to_duplicate)?,
            digest(&unsafe_to_duplicate.repeat(2))?
        );
    }
    Ok(())
}
