//! Opened-presentation transaction regression tests.

use std::collections::{BTreeMap, HashMap};

use litchi_drawingml::diagram::Limits as DiagramLimits;
use litchi_opc::constants::relationship_type as rt;
use litchi_opc::{BlobPart, PackURI, TargetMode};
use sha2::{Digest, Sha256};

use super::{History, Limits, Patch, Resolution, ShapeTextReplacement};
use crate::{Error, Package, Result, SlideCopyRefusal, SlideRemovalRefusal};

macro_rules! assert_refused_kind {
    ($operation:expr, $expected:expr) => {{
        match $operation {
            Err(Error::Refused(refusal)) => {
                assert_eq!(refusal.kind(), $expected);
            },
            Err(error) => panic!("unexpected error: {error:?}"),
            Ok(_) => panic!("operation unexpectedly succeeded"),
        }
    }};
}

fn assert_physical_xml_malformed(error: &Error) {
    assert!(matches!(
        error,
        Error::Invalid(message) if message == "PPTX XML is malformed"
    ));
}

/// Reproduce the capture sequence that preceded the capture-local projection
/// helper. This deliberately uses the ordinary public presentation slide
/// resolver and keeps the relationship, identity, notes, and name checks in
/// their established order. Well-formed semantic failures are compared with
/// this oracle; physical source-admission failures assert their content-free
/// refusal independently because the legacy route did not run that admission
/// before MCE.
fn legacy_capture_catalog(package: &Package) -> Result<Vec<super::Slide>> {
    let presentation = crate::parts::PresentationPart::from_package(&package.opc)?;
    let presentation_name = presentation.part().partname().clone();
    let references = presentation.slide_references_strict()?;
    let view = crate::presentation::Presentation::new(presentation, &package.opc);
    let contextual = view.slides()?;
    if references.len() != contextual.len() {
        return Err(super::model::invalid(
            "opened-presentation slide references do not resolve one-to-one",
        ));
    }

    let mut slides = Vec::new();
    slides
        .try_reserve_exact(references.len())
        .map_err(|source| Error::Allocation {
            resource: "opened-presentation slide identities",
            source,
        })?;
    let mut ids = std::collections::HashSet::new();
    let mut relationship_ids = std::collections::HashSet::new();
    let mut part_names = std::collections::HashSet::new();
    for (reference, slide) in references.iter().zip(contextual) {
        let relationship = presentation
            .part()
            .rels()
            .get(reference.relationship_id())
            .ok_or_else(|| {
                super::model::invalid("opened-presentation slide relationship is missing")
            })?;
        if relationship.is_external()
            || !crate::parts::is_relationship_type(relationship.reltype(), rt::SLIDE, "slide")
        {
            return Err(super::model::invalid(
                "opened-presentation slide relationship is unsupported",
            ));
        }
        let target = relationship.target_partname()?;
        let part_name = slide.part().part().partname().clone();
        if target != part_name {
            return Err(super::model::invalid(
                "opened-presentation slide relationship target changed during capture",
            ));
        }
        if !ids.insert(reference.id())
            || !relationship_ids.insert(reference.relationship_id().to_owned())
            || !part_names.insert(part_name.clone())
        {
            return Err(super::model::invalid(
                "opened-presentation slide identities are not one-to-one",
            ));
        }
        slides.push(super::Slide {
            id: reference.id(),
            relationship_id: reference.relationship_id().to_owned(),
            name: slide.name()?,
            part_name,
        });
    }
    let _notes = crate::notes::load_snapshot(&package.opc, &presentation_name)?;
    let _slide_name_index = super::model::SlideNameIndex::build(&slides)?;
    Ok(slides)
}

/// Inspect the private capture-local projection directly.  This is kept
/// separate from `opened_presentation` so the deferred first-name-error slot
/// and the bounded post-error root-only path have an observable regression
/// contract of their own.
fn candidate_capture_projection(
    package: &Package,
) -> Result<(
    Vec<(usize, String, Option<String>)>,
    Option<(usize, String)>,
)> {
    let presentation = crate::parts::PresentationPart::from_package(&package.opc)?;
    let view = crate::presentation::Presentation::new(presentation, &package.opc);
    let captured = view.capture_slides()?;
    let slides = captured
        .slides
        .iter()
        .enumerate()
        .map(|(index, captured)| {
            (
                index,
                captured.slide.part().part().partname().as_str().to_owned(),
                captured.name.clone(),
            )
        })
        .collect();
    let first_name_error = captured
        .first_name_error
        .map(|(index, error)| (index, error.to_string()));
    Ok((slides, first_name_error))
}

fn assert_capture_matches_legacy(package: &Package) -> Result<()> {
    let legacy = legacy_capture_catalog(package);
    let candidate = package.opened_presentation();
    match (legacy, candidate) {
        (Ok(expected), Ok(actual)) => assert_eq!(actual.slides(), expected.as_slice()),
        (Err(expected), Err(actual)) => {
            assert_eq!(
                std::mem::discriminant(&actual),
                std::mem::discriminant(&expected)
            );
            assert_eq!(format!("{actual:?}"), format!("{expected:?}"));
        },
        (Ok(_), Err(actual)) => {
            panic!("capture result changed from legacy success to candidate error: {actual}")
        },
        (Err(expected), Ok(_)) => {
            panic!("capture result changed from legacy error to candidate success: {expected}")
        },
    }
    Ok(())
}

fn assert_capture_error_contains(package: &Package, expected: &str) -> Result<()> {
    let legacy = legacy_capture_catalog(package).expect_err("legacy capture should fail");
    let candidate = package
        .opened_presentation()
        .expect_err("candidate capture should fail");
    assert_eq!(
        std::mem::discriminant(&candidate),
        std::mem::discriminant(&legacy)
    );
    assert_eq!(format!("{candidate:?}"), format!("{legacy:?}"));
    assert!(
        candidate.to_string().contains(expected),
        "candidate error {:?} did not contain {:?}",
        candidate.to_string(),
        expected
    );
    Ok(())
}

fn rewrite_slide_xml(
    package: &mut Package,
    index: usize,
    rewrite: impl FnOnce(String) -> String,
) -> Result<()> {
    let part_name =
        PackURI::new(format!("/ppt/slides/slide{}.xml", index + 1)).map_err(Error::Uri)?;
    let xml = std::str::from_utf8(package.opc.get_part(&part_name)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .to_owned();
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&part_name)?
        .set_blob(rewrite(xml).into_bytes());
    Ok(())
}

fn set_slide_name_attribute(package: &mut Package, index: usize, replacement: &str) -> Result<()> {
    rewrite_slide_xml(package, index, |xml| {
        let marker = format!(r#" name="Slide {}""#, 256 + index);
        xml.replacen(&marker, replacement, 1)
    })
}

fn remove_slide_c_sld(package: &mut Package, index: usize) -> Result<()> {
    rewrite_slide_xml(package, index, |mut xml| {
        let Some(start) = xml.find("<p:cSld") else {
            return xml;
        };
        let Some(close) = xml[start..].find("</p:cSld>") else {
            return xml;
        };
        let end = start + close + "</p:cSld>".len();
        xml.replace_range(start..end, "<p:spTree/>");
        xml
    })
}

fn add_slide_mce_marker(package: &mut Package, index: usize) -> Result<()> {
    rewrite_slide_xml(package, index, |xml| {
        xml.replacen(
            "<p:sld ",
            "<p:sld xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:p14=\"urn:test\" mc:Ignorable=\"p14\" ",
            1,
        )
    })
}

fn add_malformed_slide_tail(package: &mut Package, index: usize) -> Result<()> {
    rewrite_slide_xml(package, index, |xml| {
        xml.replacen(
            "</p:sld>",
            "<p:extLst xmlns:xml=\"urn:invalid\"/></p:sld>",
            1,
        )
    })
}

fn replace_notes_slide_root(package: &mut Package) -> Result<()> {
    let notes = PackURI::new("/ppt/notesSlides/notesSlide1.xml").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&notes)?
        .set_blob(
            b"<p:wrong xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>"
                .to_vec(),
        );
    Ok(())
}

fn replace_slide_root(package: &mut Package, index: usize, root: &str) -> Result<()> {
    rewrite_slide_xml(package, index, |xml| {
        xml.replacen("<p:sld ", &format!("<{root} "), 1).replacen(
            "</p:sld>",
            &format!("</{root}>"),
            1,
        )
    })
}

fn rewrite_presentation_xml(
    package: &mut Package,
    rewrite: impl FnOnce(String) -> String,
) -> Result<()> {
    let presentation = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let xml = std::str::from_utf8(package.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .to_owned();
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&presentation)?
        .set_blob(rewrite(xml).into_bytes());
    Ok(())
}

fn pad_part_blob(package: &mut Package, name: &PackURI, size: usize) -> Result<()> {
    let mut blob = package.opc.get_part(name)?.blob().to_vec();
    if blob.len() < size {
        blob.resize(size, b' ');
    }
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(name)?
        .set_blob(blob);
    Ok(())
}

fn add_foreign_notes_inventory_sld_id(package: &mut Package, relationship_id: &str) -> Result<()> {
    rewrite_presentation_xml(package, |mut xml| {
        let marker = "<p:sldIdLst";
        let Some(position) = xml.find(marker) else {
            return xml;
        };
        let injected = format!(
            r#"<x:sldId xmlns:x="urn:notes-inventory-lookalike" r:id="{relationship_id}"/>"#
        );
        xml.insert_str(position, &injected);
        xml
    })
}

#[test]
fn capture_projection_matches_legacy_across_conformance_names_and_mce() -> Result<()> {
    for (label, strict, mce, name_mode) in [
        ("transitional named", false, false, "named"),
        ("transitional empty", false, false, "empty"),
        ("transitional fallback", false, false, "fallback"),
        ("strict named", true, false, "named"),
        ("strict empty", true, false, "empty"),
        ("strict fallback", true, false, "fallback"),
        ("transitional MCE named", false, true, "named"),
        ("transitional MCE empty", false, true, "empty"),
    ] {
        let mut package = opened_plain_slides_package(2)?;
        if strict {
            make_package_strict(&mut package)?;
        }
        match name_mode {
            "named" => set_slide_name_attribute(&mut package, 0, r#" name="Matrix Name""#)?,
            "empty" => set_slide_name_attribute(&mut package, 0, r#" name="""#)?,
            "fallback" => remove_slide_c_sld(&mut package, 0)?,
            _ => unreachable!("test name mode is exhaustive"),
        }
        if mce {
            add_slide_mce_marker(&mut package, 0)?;
        }

        assert_capture_matches_legacy(&package)
            .map_err(|error| Error::Invalid(format!("{label}: {error}")))?;
        let snapshot = package.opened_presentation()?;
        let expected_name = match name_mode {
            "named" => "Matrix Name",
            "empty" => "",
            "fallback" => "/ppt/slides/slide1.xml",
            _ => unreachable!("test name mode is exhaustive"),
        };
        assert_eq!(snapshot.slides()[0].name(), expected_name, "{label}");
        let (projected, first_name_error) = candidate_capture_projection(&package)?;
        assert!(first_name_error.is_none(), "{label}: unexpected name error");
        assert_eq!(projected[0].0, 0, "{label}: slide index changed");
        assert_eq!(projected[0].1, "/ppt/slides/slide1.xml", "{label}");
        assert_eq!(projected[0].2.as_deref(), Some(expected_name), "{label}");
    }
    Ok(())
}

#[test]
fn capture_projection_keeps_deferred_name_projection_but_admits_physical_errors() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    set_slide_name_attribute(&mut package, 0, r#" name="Slide 256" name="first""#)?;
    set_slide_name_attribute(&mut package, 1, r#" name="Slide 257" name="later""#)?;

    let (projected, first_name_error) = candidate_capture_projection(&package)?;
    assert_eq!(projected.len(), 2);
    assert_eq!(projected[0].2, None);
    assert_eq!(projected[1].2, None);
    let (index, error) = first_name_error.expect("the legacy projection retains the first error");
    assert_eq!(index, 0);
    assert!(error.contains("duplicated attribute"));

    // The public opened route admits the raw source before MCE, so the
    // content-free physical refusal supersedes the legacy deferred parser
    // ordering.
    let error = package
        .opened_presentation()
        .expect_err("opened capture must use the same physical admission");
    assert_physical_xml_malformed(&error);
    Ok(())
}

#[test]
fn capture_projection_preserves_root_and_catalog_error_precedence() -> Result<()> {
    let mut root_after_name = opened_two_slide_package()?;
    replace_slide_root(&mut root_after_name, 1, "p:wrong")?;
    // A well-formed later root error remains a semantic capture error.
    assert_capture_error_contains(&root_after_name, "slide part does not have a p:sld root")?;

    let mut duplicate_catalog = opened_two_slide_package()?;
    rewrite_presentation_xml(&mut duplicate_catalog, |xml| {
        xml.replacen(r#"<p:sldId id="257""#, r#"<p:sldId id="256""#, 1)
    })?;
    // The main-part catalog rejects duplicate identities before the slide
    // projection is entered, even when slide zero carries a name error.
    assert_capture_error_contains(
        &duplicate_catalog,
        "presentation slide reference ids must be unique",
    )?;
    Ok(())
}

#[test]
fn capture_projection_keeps_notes_validation_after_slide_identity_and_names() -> Result<()> {
    let mut invalid_notes = opened_two_slide_package()?;
    replace_notes_slide_root(&mut invalid_notes)?;
    assert_capture_error_contains(&invalid_notes, "invalid notes root or namespace")?;

    let mut invalid_name_and_notes = opened_two_slide_package()?;
    replace_notes_slide_root(&mut invalid_name_and_notes)?;
    assert_capture_error_contains(&invalid_name_and_notes, "invalid notes root or namespace")?;

    let mut malformed_tail = opened_two_slide_package()?;
    add_malformed_slide_tail(&mut malformed_tail, 0)?;
    let (projected, error) = candidate_capture_projection(&malformed_tail)?;
    assert!(error.is_none());
    assert_eq!(projected[0].2.as_deref(), Some("Slide 256"));
    assert_capture_error_contains(&malformed_tail, "invalid sld root or namespace")?;

    let mut invalid_slide_and_notes = opened_two_slide_package()?;
    replace_slide_root(&mut invalid_slide_and_notes, 0, "p:wrong")?;
    replace_notes_slide_root(&mut invalid_slide_and_notes)?;
    assert_capture_error_contains(
        &invalid_slide_and_notes,
        "slide part does not have a p:sld root",
    )?;
    Ok(())
}

#[test]
fn notes_capture_matrix_accepts_strict_mce_and_rejects_mixed_slide_conformance() -> Result<()> {
    let mut transitional = opened_two_slide_package()?;
    add_slide_mce_marker(&mut transitional, 0)?;
    assert_capture_matches_legacy(&transitional)?;

    let mut strict = opened_two_slide_package()?;
    make_package_strict_with_notes(&mut strict)?;
    add_slide_mce_marker(&mut strict, 0)?;
    assert_capture_matches_legacy(&strict)?;

    // The capture-time slide root validator accepts either OOXML namespace,
    // but the notes graph requires every presentation slide to match the
    // presentation's conformance. This must remain a notes-stage refusal.
    let mut mixed = opened_two_slide_package()?;
    make_package_strict_with_notes(&mut mixed)?;
    rewrite_slide_xml(&mut mixed, 0, |xml| {
        xml.replace(
            "http://purl.oclc.org/ooxml/presentationml/main",
            "http://schemas.openxmlformats.org/presentationml/2006/main",
        )
        .replace(
            "http://purl.oclc.org/ooxml/drawingml/main",
            "http://schemas.openxmlformats.org/drawingml/2006/main",
        )
    })?;
    assert_capture_error_contains(&mixed, "slide conformance differs from presentation")?;
    Ok(())
}

#[test]
fn notes_snapshot_proofs_fall_back_for_reordered_equal_length_sources() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let presentation = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let first_slide = PackURI::new("/ppt/slides/slide1.xml").map_err(Error::Uri)?;
    let second_slide = PackURI::new("/ppt/slides/slide2.xml").map_err(Error::Uri)?;
    let equal_length = package
        .opc
        .get_part(&first_slide)?
        .blob()
        .len()
        .max(package.opc.get_part(&second_slide)?.blob().len());
    pad_part_blob(&mut package, &first_slide, equal_length)?;
    pad_part_blob(&mut package, &second_slide, equal_length)?;

    let first_raw = package.opc.get_part(&first_slide)?.blob();
    let second_raw = package.opc.get_part(&second_slide)?.blob();
    assert_eq!(first_raw.len(), second_raw.len());
    let notes_limits = crate::notes::Limits::from_source(package.opc.read_limits());

    // Reordering equal-length invalid proofs must fall back to the current
    // raw source rather than reusing the wrong cached refusal.
    let swapped = [
        crate::notes::SlideRootProof::new(second_raw, None),
        crate::notes::SlideRootProof::new(first_raw, None),
    ];
    let snapshot = crate::notes::load_snapshot_with_slide_root_proofs_and_limits(
        &package.opc,
        &presentation,
        2,
        &swapped,
        notes_limits,
        crate::notes::Limits::DEFAULT,
    )?;
    assert!(
        snapshot.is_some(),
        "swapped proofs must use raw-root fallback"
    );

    // With exact source identity, the sentinel invalid proofs remain
    // authoritative and retain the typed root refusal.
    let exact = [
        crate::notes::SlideRootProof::new(first_raw, None),
        crate::notes::SlideRootProof::new(second_raw, None),
    ];
    let error = crate::notes::load_snapshot_with_slide_root_proofs_and_limits(
        &package.opc,
        &presentation,
        2,
        &exact,
        notes_limits,
        crate::notes::Limits::DEFAULT,
    )
    .expect_err("exact invalid proofs must refuse the notes graph");
    assert!(matches!(
        error,
        Error::Invalid(message) if message == "invalid sld root or namespace"
    ));
    Ok(())
}

#[test]
fn notes_capture_matrix_preserves_name_root_and_notes_error_order() -> Result<()> {
    // A well-formed later slide-root error remains ahead of notes loading.
    let mut later_root = opened_two_slide_package()?;
    replace_slide_root(&mut later_root, 1, "p:wrong")?;
    assert_capture_error_contains(&later_root, "slide part does not have a p:sld root")?;

    // Notes graph validation remains after slide capture.
    let mut name_and_notes = opened_two_slide_package()?;
    replace_notes_slide_root(&mut name_and_notes)?;
    assert_capture_error_contains(&name_and_notes, "invalid notes root or namespace")?;

    // A malformed later slide root remains earlier than the notes graph even
    // when both failures are present.
    let mut root_and_notes = opened_two_slide_package()?;
    replace_slide_root(&mut root_and_notes, 1, "p:wrong")?;
    replace_notes_slide_root(&mut root_and_notes)?;
    assert_capture_error_contains(&root_and_notes, "slide part does not have a p:sld root")?;
    Ok(())
}

#[test]
fn notes_capture_matrix_falls_back_when_notes_inventory_has_a_foreign_sld_id() -> Result<()> {
    // The ordinary catalog ignores the foreign namespace, while notes::scan_xml
    // intentionally collects any local-name sldId carrying an r:id. A missing
    // relationship must remain the legacy error; a positional processed-XML
    // hint is only an optimization and must not become a new refusal.
    let mut missing = opened_two_slide_package()?;
    add_foreign_notes_inventory_sld_id(&mut missing, "rIdLookalike")?;
    assert_capture_error_contains(
        &missing,
        "presentation slide reference is missing its relationship",
    )?;

    // The same inventory mismatch must still be deferred until the original
    // name-error position.
    let mut name_and_missing = opened_two_slide_package()?;
    set_slide_name_attribute(&mut name_and_missing, 0, r#" name="Slide 256" name="bad""#)?;
    add_foreign_notes_inventory_sld_id(&mut name_and_missing, "rIdLookalike")?;
    let error = name_and_missing
        .opened_presentation()
        .expect_err("physical admission must precede the deferred name error");
    assert_physical_xml_malformed(&error);
    Ok(())
}

#[test]
fn notes_capture_matrix_keeps_the_16m_notes_root_limit_distinct_from_the_64m_part_limit()
-> Result<()> {
    let slide = PackURI::new("/ppt/slides/slide1.xml").map_err(Error::Uri)?;

    // Root classification preserves the typed byte-limit refusal across
    // dialect retries. The raw payload is still below the broader
    // PresentationML-part ceiling, so capture reaches this notes-stage check.
    let mut notes_limited = opened_two_slide_package()?;
    pad_part_blob(&mut notes_limited, &slide, crate::notes::MAX_SLIDE_XML + 1)?;
    let error = notes_limited
        .opened_presentation()
        .expect_err("the 16 MiB slide root limit must refuse capture");
    assert!(matches!(
        error,
        Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlBytes),
            observed,
            maximum,
        } if observed == crate::notes::MAX_SLIDE_XML + 1
            && maximum == crate::notes::MAX_SLIDE_XML
    ));
    assert_capture_matches_legacy(&notes_limited)?;

    // processed_xml's 64 MiB part check runs in slide capture before notes
    // validation. This uses arbitrary bytes because the check is a length
    // preflight and must happen before XML/MCE decoding.
    let mut part_limited = opened_two_slide_package()?;
    pad_part_blob(
        &mut part_limited,
        &slide,
        crate::parts::MAX_PART_XML_BYTES + 1,
    )?;
    let error = part_limited
        .opened_presentation()
        .expect_err("the 64 MiB part limit must refuse capture");
    assert!(matches!(
        error,
        Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlBytes),
            observed,
            maximum,
        } if observed == crate::parts::MAX_PART_XML_BYTES + 1
            && maximum == crate::parts::MAX_PART_XML_BYTES
    ));
    assert_capture_matches_legacy(&part_limited)?;
    Ok(())
}

#[test]
fn notes_capture_matrix_does_not_cross_contaminate_immutable_package_sources() -> Result<()> {
    let first = opened_two_slide_package()?;
    let bytes = first.to_bytes()?;
    let mut second = Package::from_reader(std::io::Cursor::new(bytes))?;

    let first_snapshot = first.opened_presentation()?;
    set_slide_name_attribute(&mut second, 0, r#" name="Second source""#)?;
    let second_snapshot = second.opened_presentation()?;

    assert_eq!(first_snapshot.slides()[0].name(), "Slide 256");
    assert_eq!(second_snapshot.slides()[0].name(), "Second source");
    assert_capture_matches_legacy(&first)?;
    assert_capture_matches_legacy(&second)?;

    // A second package with an equal URI and a separate allocation must not
    // inherit a capture-local processed result from the first source.
    let mut third = Package::from_reader(std::io::Cursor::new(first.to_bytes()?))?;
    set_slide_name_attribute(&mut third, 0, r#" name="Third source""#)?;
    let third_snapshot = third.opened_presentation()?;
    assert_eq!(third_snapshot.slides()[0].name(), "Third source");
    assert_capture_matches_legacy(&third)?;
    Ok(())
}

#[test]
fn capture_projection_preserves_relationship_and_part_identity_error_order() -> Result<()> {
    // The catalog permits a missing edge until contextual resolution. The
    // well-formed relationship failure remains observable at that boundary.
    let mut missing = opened_plain_slides_package(2)?;
    let presentation_name = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let relationship_id = crate::parts::PresentationPart::from_package(&missing.opc)?
        .slide_references()?[1]
        .relationship_id()
        .to_owned();
    std::sync::Arc::make_mut(&mut missing.opc)
        .get_part_mut(&presentation_name)?
        .rels_mut()
        .remove(&relationship_id);
    assert_capture_error_contains(&missing, "missing relationship")?;

    let mut malformed_name = opened_plain_slides_package(2)?;
    let relationship_id = crate::parts::PresentationPart::from_package(&malformed_name.opc)?
        .slide_references()?[1]
        .relationship_id()
        .to_owned();
    set_slide_name_attribute(&mut malformed_name, 0, r#" name="Slide 256" name="first""#)?;
    std::sync::Arc::make_mut(&mut malformed_name.opc)
        .get_part_mut(&presentation_name)?
        .rels_mut()
        .remove(&relationship_id);
    let error = malformed_name
        .opened_presentation()
        .expect_err("physical admission must precede relationship replay");
    assert_physical_xml_malformed(&error);

    for earlier_name_error in [false, true] {
        let mut duplicate = opened_plain_slides_package(3)?;
        let relationship_id = crate::parts::PresentationPart::from_package(&duplicate.opc)?
            .slide_references()?[1]
            .relationship_id()
            .to_owned();
        let rels = std::sync::Arc::make_mut(&mut duplicate.opc)
            .get_part_mut(&presentation_name)?
            .rels_mut();
        rels.remove(&relationship_id);
        rels.try_add_relationship(
            rt::SLIDE.into(),
            "slides/slide1.xml".into(),
            relationship_id,
            TargetMode::Internal,
        )?;
        if earlier_name_error {
            set_slide_name_attribute(&mut duplicate, 0, r#" name="bad" name="duplicate""#)?;
            let error = duplicate
                .opened_presentation()
                .expect_err("physical admission must precede duplicate-target replay");
            assert_physical_xml_malformed(&error);
        } else {
            // Stable graphs fail the earlier catalog's case-folded target
            // check; the capture loop's duplicate-part guard remains
            // defensive. With no earlier malformed payload, the comparator
            // still proves relationship/identity ordering.
            assert_capture_error_contains(&duplicate, "slide reference targets must be unique")?;
        }
    }
    Ok(())
}

fn opened_two_slide_package() -> Result<Package> {
    let mut builder = crate::builder::Builder::new()?;
    {
        let presentation = builder.presentation()?;
        let first = presentation.add_slide()?;
        first.set_title("First title");
        first.add_text_box("First body", 10, 20, 300, 400);
        first.set_notes("First notes");
        let second = presentation.add_slide()?;
        second.set_title("Second title");
        second.add_text_box("Second body", 10, 20, 300, 400);
        second.set_notes("Second notes");
    }
    let package = builder.build()?;
    let bytes = package.to_bytes()?;
    Package::from_reader(std::io::Cursor::new(bytes))
}

fn opened_plain_slide_package() -> Result<Package> {
    let mut builder = crate::builder::Builder::new()?;
    builder
        .presentation()?
        .add_slide()?
        .set_title("Copy source");
    let package = builder.build()?;
    let bytes = package.to_bytes()?;
    Package::from_reader(std::io::Cursor::new(bytes))
}

#[test]
fn package_edit_defers_capture_until_first_use() -> Result<()> {
    let package = opened_plain_slide_package()?;
    let _setup = super::model::fingerprint_log::take();
    {
        let edit = package.edit()?;
        drop(edit);
    }
    assert!(
        super::model::fingerprint_log::take().is_empty(),
        "constructing and dropping an edit must not capture the package"
    );

    let mut edit = package.edit()?;
    assert!(super::model::fingerprint_log::take().is_empty());
    assert_eq!(edit.slides()?.len(), 1);
    assert!(
        !super::model::fingerprint_log::take().is_empty(),
        "the first semantic use must materialize the existing capture path"
    );
    Ok(())
}

fn borrowed_plain_slide_package() -> Result<Package> {
    let package = opened_plain_slide_package()?;
    Package::from_bytes(&package.to_bytes()?)
}

fn opened_plain_slides_package(count: usize) -> Result<Package> {
    let mut builder = crate::builder::Builder::new()?;
    for index in 0..count {
        let title = format!("Removal source {index}");
        builder.presentation()?.add_slide()?.set_title(&title);
    }
    let package = builder.build()?;
    let bytes = package.to_bytes()?;
    Package::from_reader(std::io::Cursor::new(bytes))
}

#[test]
fn opened_slide_name_index_preserves_identity_after_reorder() -> Result<()> {
    let mut package = opened_plain_slides_package(3)?;
    rename_slide(&mut package, 0, "first")?;
    rename_slide(&mut package, 1, "second")?;
    rename_slide(&mut package, 2, "third")?;
    let snapshot = package.opened_presentation()?;
    let first_part = snapshot.slides()[0].part_name().clone();

    let mut edit = snapshot.edit();
    edit.move_slide(0, litchi_core::Position::new(2))?;
    assert!(edit.set_shape_text("first", 0usize, "indexed")?);
    let committed = edit.commit()?;
    let first_xml = committed.snapshot().package.get_part(&first_part)?.blob();
    assert!(
        first_xml
            .windows(b"indexed".len())
            .any(|window| window == b"indexed")
    );
    Ok(())
}

#[test]
fn opened_slide_name_index_preserves_ambiguity() -> Result<()> {
    let mut package = opened_plain_slides_package(2)?;
    rename_slide(&mut package, 0, "same")?;
    rename_slide(&mut package, 1, "same")?;
    let snapshot = package.opened_presentation()?;
    assert!(matches!(
        snapshot.plan_slide_removal("same"),
        Err(Error::AmbiguousSlideName { matches: 2, .. })
    ));
    let mut edit = snapshot.edit();
    assert!(matches!(
        edit.move_slide("same", litchi_core::Position::new(0)),
        Err(Error::AmbiguousSlideName { matches: 2, .. })
    ));
    assert!(matches!(
        edit.swap_slides(0usize, "same"),
        Err(Error::AmbiguousSlideName { matches: 2, .. })
    ));
    assert!(matches!(
        edit.reorder_slides(&["same".into(), 1usize.into()]),
        Err(Error::AmbiguousSlideName { matches: 2, .. })
    ));
    assert!(edit.swap_slides(litchi_core::Position::new(0), litchi_core::Position::new(1))?);
    assert_eq!(edit.slides()?[0].id(), snapshot.slides()[1].id());
    Ok(())
}

fn borrowed_plain_slides_package(count: usize) -> Result<Package> {
    let package = opened_plain_slides_package(count)?;
    Package::from_bytes(&package.to_bytes()?)
}

#[test]
fn cross_slide_copy_is_source_exact_reversible_and_reopens() -> Result<()> {
    let mut builder = crate::builder::Builder::new()?;
    builder
        .presentation()?
        .add_slide()?
        .set_title("cross-source");
    let authored_source = builder.build()?;
    let mut source = Package::from_bytes(&authored_source.to_bytes()?)?;
    rename_slide(&mut source, 0, "cross-source")?;
    let source_bytes = source.to_bytes()?;
    let source = Package::from_reader(std::io::Cursor::new(source_bytes.clone()))?;

    let mut destination = opened_plain_slides_package(2)?;
    rename_slide(&mut destination, 0, "destination-first")?;
    rename_slide(&mut destination, 1, "destination-second")?;
    let destination_before = destination.to_bytes()?;
    let mut destination = Package::from_reader(std::io::Cursor::new(destination_before.clone()))?;
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    let plan = destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 1, 1)?;
    assert_eq!(
        plan.source().part_name(),
        source_snapshot.slides()[0].part_name()
    );
    assert_eq!(
        plan.destination().part_name(),
        destination_snapshot.slides()[1].part_name()
    );
    assert_eq!(plan.position(), 1);
    assert_eq!(plan.destination_layout(), plan.source_layout());
    assert_eq!(plan.parts().len(), 1);
    assert!(
        destination_snapshot
            .slides()
            .iter()
            .all(|slide| slide.id() != plan.slide_id())
    );
    let destination_presentation = destination
        .opc
        .get_part(&destination_snapshot.presentation_name)?;
    assert!(
        destination_presentation
            .rels()
            .get(plan.presentation_relationship_id())
            .is_none()
    );

    let encoded = plan.patch().to_bytes()?;
    let decoded = crate::cross_slide_copy::Patch::from_bytes(&encoded, Limits::default())?;
    assert_eq!(decoded, *plan.patch());
    let published = destination.apply_cross_slide_copy_plan(&source, &plan)?;
    assert_eq!(published.slides().len(), 3);
    assert_eq!(source.to_bytes()?, source_bytes);
    assert_eq!(published.slides()[1].name(), "cross-source");

    let published_bytes = destination.to_bytes()?;
    let mut reopened = Package::from_reader(std::io::Cursor::new(published_bytes))?;
    reopened.apply_cross_slide_copy_patch(&source, &decoded.inverse())?;
    assert_eq!(reopened.to_bytes()?, destination_before);
    Ok(())
}

#[test]
fn opened_transaction_does_not_upgrade_borrowed_physical_provenance() -> Result<()> {
    let authored = opened_plain_slide_package()?;
    let bytes = {
        let authored = authored;
        authored.to_bytes()?
    };
    let borrowed = Package::from_bytes(&bytes)?;
    let snapshot = borrowed.opened_presentation()?;
    let mut edit = snapshot.edit();
    edit.set_shape_text(0_usize, 0_usize, "borrowed edit")?;
    let commit = edit.commit()?;

    let destination = opened_plain_slides_package(2)?;
    let destination_snapshot = destination.opened_presentation()?;
    assert_refused_kind!(
        destination_snapshot.plan_cross_slide_copy(commit.snapshot(), 0, 0, 1),
        SlideCopyRefusal::UnknownPhysicalMember.kind()
    );
    Ok(())
}

#[test]
fn cross_slide_copy_refuses_slide_name_and_unknown_physical_collisions() -> Result<()> {
    let mut builder = crate::builder::Builder::new()?;
    builder.presentation()?.add_slide()?.set_title("same-name");
    let authored_source = builder.build()?;
    let mut source = Package::from_bytes(&authored_source.to_bytes()?)?;
    rename_slide(&mut source, 0, "same-name")?;
    attach_copy_ole(&mut source)?;
    let source_bytes = source.to_bytes()?;
    let source = Package::from_reader(std::io::Cursor::new(source_bytes.clone()))?;
    let mut destination = opened_plain_slides_package(2)?;
    rename_slide(&mut destination, 0, "same-name")?;
    rename_slide(&mut destination, 1, "destination-second")?;
    let destination_before = part_states(&destination);
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    assert_refused_kind!(
        destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 0, 1),
        SlideCopyRefusal::AmbiguousTopology.kind()
    );
    assert_eq!(part_states(&destination), destination_before);

    let unknown_source_bytes = add_unknown_member(&source_bytes, "scratch.bin")?;
    let unknown_source = Package::from_reader(std::io::Cursor::new(unknown_source_bytes))?;
    let mut ordinary_destination = opened_plain_slides_package(2)?;
    rename_slide(&mut ordinary_destination, 0, "destination-first")?;
    rename_slide(&mut ordinary_destination, 1, "destination-second")?;
    assert_refused_kind!(
        ordinary_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&unknown_source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownPhysicalMember.kind()
    );

    let unknown_destination_bytes =
        add_unknown_member(&ordinary_destination.to_bytes()?, "scratch.bin")?;
    let unknown_destination =
        Package::from_reader(std::io::Cursor::new(unknown_destination_bytes))?;
    assert_refused_kind!(
        unknown_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownPhysicalMember.kind()
    );

    // The raw member name is an ASCII-case variant of the deterministic
    // `/ppt/embeddings/copy-source-copy1.bin` destination selected for the
    // private OLE closure. A `.bin` member has no OPC default content type, so
    // it remains an unknown raw member rather than being promoted to a Part.
    // It must be rejected as a physical collision before any candidate is
    // built, even though it is not an OPC Part.
    let colliding_unknown_destination_bytes = add_unknown_member(
        &ordinary_destination.to_bytes()?,
        "ppt/embeddings/COPY-SOURCE-COPY1.BIN",
    )?;
    let colliding_unknown_destination =
        Package::from_reader(std::io::Cursor::new(colliding_unknown_destination_bytes))?;
    assert_refused_kind!(
        colliding_unknown_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownPhysicalMember.kind()
    );
    let unknown_removal = Package::from_reader(std::io::Cursor::new(add_unknown_member(
        &ordinary_destination.to_bytes()?,
        "removal-junk.bin",
    )?))?;
    assert_refused_kind!(
        unknown_removal.opened_presentation()?.plan_slide_removal(0),
        SlideRemovalRefusal::UnknownPhysicalMember.kind()
    );
    Ok(())
}

#[test]
fn cross_slide_copy_authorizes_known_noncanonical_source_archives() -> Result<()> {
    let authored_source = opened_plain_slide_package()?;
    let canonical_source_bytes = authored_source.to_bytes()?;
    let source_bytes = with_eocd_comment(canonical_source_bytes.clone(), b"cross raw source")?;
    let canonical_source =
        Package::from_reader(std::io::Cursor::new(canonical_source_bytes.clone()))?;
    let source = Package::from_reader(std::io::Cursor::new(source_bytes.clone()))?;
    let mut destination = opened_plain_slides_package(2)?;
    rename_slide(&mut destination, 0, "destination-first")?;
    rename_slide(&mut destination, 1, "destination-second")?;
    let destination = Package::from_reader(std::io::Cursor::new(destination.to_bytes()?))?;
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    let plan = destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 0, 1)?;
    let canonical_plan = destination_snapshot.plan_cross_slide_copy(
        &canonical_source.opened_presentation()?,
        0,
        0,
        1,
    )?;
    assert_ne!(
        plan.source_physical_revision(),
        canonical_plan.source_physical_revision()
    );
    assert_eq!(source.to_bytes()?, source_bytes);

    let borrowed_source = Package::from_bytes(&source_bytes)?;
    let borrowed_destination = Package::from_bytes(&destination.to_bytes()?)?;
    assert_refused_kind!(
        borrowed_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&borrowed_source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownPhysicalMember.kind()
    );
    Ok(())
}

#[test]
fn cross_slide_copy_preserves_noncanonical_destination_members_and_live_inverse() -> Result<()> {
    let authored_source = opened_plain_slide_package()?;
    let source_bytes = authored_source.to_bytes()?;
    let source = Package::from_reader(std::io::Cursor::new(source_bytes.clone()))?;
    let source_states_before = part_states(&source);

    let mut authored_destination = opened_plain_slides_package(2)?;
    rename_slide(&mut authored_destination, 0, "destination-first")?;
    rename_slide(&mut authored_destination, 1, "destination-second")?;
    let canonical_destination = authored_destination.to_bytes()?;
    let destination_before = with_eocd_comment(canonical_destination, b"cross raw destination")?;
    let before_archive = raw_zip_archive(&destination_before)?;
    let mut destination = Package::from_reader(std::io::Cursor::new(destination_before.clone()))?;

    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    let plan = destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 1, 1)?;
    assert_eq!(plan.parts().len(), 1);
    let copied_part = plan.parts()[0].target().membername().to_owned();
    let copied_relationships = plan.parts()[0]
        .target()
        .rels_uri()
        .map_err(Error::Uri)?
        .membername()
        .to_owned();
    let appended = [copied_part.clone(), copied_relationships.clone()];
    let changed = [
        "[Content_Types].xml",
        "ppt/presentation.xml",
        "ppt/_rels/presentation.xml.rels",
    ];

    destination.apply_cross_slide_copy_plan(&source, &plan)?;
    let published_bytes = destination.to_bytes()?;
    let published_archive = raw_zip_archive(&published_bytes)?;

    assert_eq!(published_archive.comment, before_archive.comment);
    assert_eq!(part_states(&source), source_states_before);
    assert_eq!(source.to_bytes()?, source_bytes);
    assert_eq!(
        &published_archive.local_order[published_archive
            .local_order
            .len()
            .saturating_sub(appended.len())..],
        appended.as_slice()
    );
    assert_eq!(
        &published_archive.central_order[published_archive
            .central_order
            .len()
            .saturating_sub(appended.len())..],
        appended.as_slice()
    );

    let mut expected_names = before_archive.members.keys().cloned().collect::<Vec<_>>();
    expected_names.extend(appended.iter().cloned());
    expected_names.sort_unstable();
    let mut actual_names = published_archive
        .members
        .keys()
        .cloned()
        .collect::<Vec<_>>();
    actual_names.sort_unstable();
    assert_eq!(actual_names, expected_names);

    for name in &before_archive.local_order {
        if changed.contains(&name.as_str()) {
            continue;
        }
        assert_eq!(
            published_archive.members[name].local, before_archive.members[name].local,
            "untouched local member changed: {name}"
        );
    }
    for name in &before_archive.central_order {
        if changed.contains(&name.as_str()) {
            continue;
        }
        assert_eq!(
            published_archive.members[name].central, before_archive.members[name].central,
            "untouched central member changed: {name}"
        );
    }

    let source_slide = plan.parts()[0].source().membername();
    assert_eq!(
        zip_member(&published_bytes, &copied_part)?,
        zip_member(&source_bytes, source_slide)?
    );
    assert_eq!(
        cross_physical_revision(&published_bytes),
        plan.target_physical_revision()
    );
    let reopened = Package::from_reader(std::io::Cursor::new(published_bytes.clone()))?;
    assert_eq!(reopened.opened_presentation()?.slides().len(), 3);
    assert_eq!(
        reopened.opened_presentation()?.slides()[1].name(),
        "Slide 256"
    );

    let serialized_inverse =
        crate::cross_slide_copy::Patch::from_bytes(&plan.patch().to_bytes()?, Limits::default())?
            .inverse()
            .to_bytes()?;
    let inverse =
        crate::cross_slide_copy::Patch::from_bytes(&serialized_inverse, Limits::default())?;
    destination.apply_cross_slide_copy_patch(&source, &inverse)?;
    assert_eq!(destination.to_bytes()?, destination_before);

    let mut reopened_candidate = Package::from_reader(std::io::Cursor::new(published_bytes))?;
    reopened_candidate.apply_cross_slide_copy_patch(&source, &inverse)?;
    assert_eq!(reopened_candidate.to_bytes()?, destination_before);
    Ok(())
}

#[test]
fn cross_slide_copy_preserves_private_closure_and_inert_external_targets() -> Result<()> {
    let mut source = opened_plain_slide_package()?;
    attach_copy_ole(&mut source)?;
    attach_external_link(&mut source)?;
    let source_bytes = source.to_bytes()?;
    let source = Package::from_reader(std::io::Cursor::new(source_bytes.clone()))?;
    let mut destination = opened_plain_slides_package(2)?;
    rename_slide(&mut destination, 0, "destination-first")?;
    rename_slide(&mut destination, 1, "destination-second")?;
    let destination_before = destination.to_bytes()?;
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    let plan = destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 0, 1)?;
    assert_eq!(plan.external_relationship_count(), 1);
    assert_eq!(plan.parts().len(), 2);
    let published = destination.apply_cross_slide_copy_plan(&source, &plan)?;
    assert_eq!(published.slides().len(), 3);
    assert_eq!(source.to_bytes()?, source_bytes);
    assert_ne!(destination.to_bytes()?, destination_before);
    Ok(())
}

#[test]
fn cross_slide_copy_rejects_layout_mismatch_and_stale_or_forged_publication() -> Result<()> {
    let source = opened_plain_slide_package()?;
    let source = Package::from_reader(std::io::Cursor::new(source.to_bytes()?))?;
    let mut mismatched_destination = opened_plain_slides_package(2)?;
    rename_slide(&mut mismatched_destination, 0, "destination-first")?;
    rename_slide(&mut mismatched_destination, 1, "destination-second")?;
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = mismatched_destination.opened_presentation()?;
    let layout = destination_snapshot
        .slides()
        .first()
        .ok_or_else(|| Error::Invalid("missing test destination slide".into()))?;
    let layout_relationship = mismatched_destination
        .opc
        .get_part(layout.part_name())?
        .rels()
        .iter()
        .find(|relationship| {
            crate::parts::is_relationship_type(
                relationship.reltype(),
                litchi_opc::constants::relationship_type::SLIDE_LAYOUT,
                "slideLayout",
            )
        })
        .ok_or_else(|| Error::Invalid("missing test layout relationship".into()))?;
    let layout_name = layout_relationship.target_partname()?;
    let layout_xml = mismatched_destination
        .opc
        .get_part(&layout_name)?
        .blob()
        .to_vec();
    let mut changed_layout = layout_xml.clone();
    changed_layout.push(b' ');
    std::sync::Arc::make_mut(&mut mismatched_destination.opc)
        .get_part_mut(&layout_name)?
        .set_blob(changed_layout);
    assert_refused_kind!(
        mismatched_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&source_snapshot, 0, 0, 1),
        SlideCopyRefusal::SharedOwner.kind()
    );
    std::sync::Arc::make_mut(&mut mismatched_destination.opc)
        .get_part_mut(&layout_name)?
        .set_blob(layout_xml);
    let layout_relationship = mismatched_destination
        .opc
        .get_part(&layout_name)?
        .rels()
        .iter()
        .find(|relationship| {
            crate::parts::is_relationship_type(
                relationship.reltype(),
                litchi_opc::constants::relationship_type::SLIDE_MASTER,
                "slideMaster",
            )
        })
        .ok_or_else(|| Error::Invalid("missing test master relationship".into()))?;
    let relationship_id = layout_relationship.r_id().to_owned();
    let relationship_type = layout_relationship.reltype().to_owned();
    let relationship_target = layout_relationship.target_ref().to_owned();
    let relationship_mode = layout_relationship.target_mode();
    let layout_part =
        std::sync::Arc::make_mut(&mut mismatched_destination.opc).get_part_mut(&layout_name)?;
    layout_part.rels_mut().remove(&relationship_id);
    layout_part.rels_mut().try_add_relationship(
        relationship_type.clone(),
        relationship_target.clone(),
        "rIdMasterMismatch".into(),
        relationship_mode,
    )?;
    assert_refused_kind!(
        mismatched_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&source_snapshot, 0, 0, 1),
        SlideCopyRefusal::SharedOwner.kind()
    );
    let layout_part =
        std::sync::Arc::make_mut(&mut mismatched_destination.opc).get_part_mut(&layout_name)?;
    layout_part.rels_mut().remove("rIdMasterMismatch");
    layout_part.rels_mut().try_add_relationship(
        relationship_type,
        relationship_target,
        relationship_id,
        relationship_mode,
    )?;
    let mut destination =
        Package::from_reader(std::io::Cursor::new(mismatched_destination.to_bytes()?))?;
    let destination_snapshot = destination.opened_presentation()?;
    let plan = destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 0, 1)?;
    let before = part_states(&destination);
    let clean_destination_bytes = destination.to_bytes()?;
    let foreign_source = opened_plain_slides_package(2)?;
    assert!(matches!(
        destination.apply_cross_slide_copy_plan(&foreign_source, &plan),
        Err(Error::PatchConflict)
    ));
    assert_eq!(part_states(&destination), before);
    let destination_slide = destination_snapshot
        .slides()
        .first()
        .ok_or_else(|| Error::Invalid("missing test destination slide".into()))?
        .part_name()
        .clone();
    let stale_xml = std::str::from_utf8(destination.opc.get_part(&destination_slide)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replace("destination-first", "stale destination")
        .into_bytes();
    std::sync::Arc::make_mut(&mut destination.opc)
        .get_part_mut(&destination_slide)?
        .set_blob(stale_xml);
    let stale_before = part_states(&destination);
    assert!(matches!(
        destination.apply_cross_slide_copy_plan(&source, &plan),
        Err(Error::PatchConflict)
    ));
    assert_eq!(part_states(&destination), stale_before);

    let mut forged_bytes = plan.patch().to_bytes()?;
    let revision_offset = 8;
    forged_bytes[revision_offset] ^= 1;
    let forged = crate::cross_slide_copy::Patch::from_bytes(&forged_bytes, Limits::default())?;
    let mut forged_destination =
        Package::from_reader(std::io::Cursor::new(clean_destination_bytes))?;
    assert!(matches!(
        forged_destination.apply_cross_slide_copy_patch(&source, &forged),
        Err(Error::PatchConflict)
    ));
    Ok(())
}

#[test]
fn cross_slide_copy_refuses_mixed_strict_and_transitional_packages_both_directions() -> Result<()> {
    let transitional_source = opened_plain_slide_package()?;
    let mut strict_source = borrowed_plain_slide_package()?;
    make_package_strict(&mut strict_source)?;
    let strict_source = Package::from_reader(std::io::Cursor::new(strict_source.to_bytes()?))?;

    let mut mixed_strict_source =
        Package::from_reader(std::io::Cursor::new(strict_source.to_bytes()?))?;
    let presentation = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let mixed_xml = std::str::from_utf8(mixed_strict_source.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replace(
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        )
        .into_bytes();
    std::sync::Arc::make_mut(&mut mixed_strict_source.opc)
        .get_part_mut(&presentation)?
        .set_blob(mixed_xml);

    let transitional_destination = opened_plain_slides_package(2)?;
    let mut strict_destination = borrowed_plain_slides_package(2)?;
    make_package_strict(&mut strict_destination)?;
    let strict_destination =
        Package::from_reader(std::io::Cursor::new(strict_destination.to_bytes()?))?;

    assert_refused_kind!(
        transitional_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&strict_source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );
    assert_refused_kind!(
        strict_destination
            .opened_presentation()?
            .plan_cross_slide_copy(&transitional_source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );

    assert_refused_kind!(
        opened_plain_slides_package(2)?
            .opened_presentation()?
            .plan_cross_slide_copy(&mixed_strict_source.opened_presentation()?, 0, 0, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );
    Ok(())
}

fn assert_cross_slide_refusal(
    mut source: Package,
    mut destination: Package,
    expected: SlideCopyRefusal,
) -> Result<()> {
    rename_slide(&mut source, 0, "cross-policy-source")?;
    rename_slide(&mut destination, 0, "cross-policy-destination-first")?;
    rename_slide(&mut destination, 1, "cross-policy-destination-second")?;
    let before = part_states(&destination);
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    let error = destination_snapshot
        .plan_cross_slide_copy(&source_snapshot, 0, 0, 1)
        .expect_err("cross-slide policy fixture must be refused");
    match error {
        Error::Refused(refusal) => assert_eq!(refusal.kind(), expected.kind()),
        other => panic!("unexpected cross-slide policy error: {other:?}"),
    }
    assert_eq!(part_states(&destination), before);
    Ok(())
}

#[test]
fn cross_slide_copy_refuses_policy_surfaces_before_destination_mutation() -> Result<()> {
    let mut signed = opened_plain_slide_package()?;
    std::sync::Arc::make_mut(&mut signed.opc)
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::DIGITAL_SIGNATURE_ORIGIN.into(),
            "_xmlsignatures/origin.sigs".into(),
            "rIdCrossSignature".into(),
            TargetMode::Internal,
        )?;
    assert_cross_slide_refusal(
        signed,
        opened_plain_slides_package(2)?,
        SlideCopyRefusal::SignedPackage,
    )?;

    let mut macros = opened_plain_slide_package()?;
    let presentation = macros.opened_presentation()?.presentation_name.clone();
    std::sync::Arc::make_mut(&mut macros.opc)
        .get_part_mut(&presentation)?
        .set_content_type(litchi_opc::constants::content_type::PML_PRES_MACRO_MAIN.into())?;
    assert_cross_slide_refusal(
        macros,
        opened_plain_slides_package(2)?,
        SlideCopyRefusal::UnsupportedRelationship,
    )?;

    let mut protected = opened_plain_slide_package()?;
    let presentation = protected.opened_presentation()?.presentation_name.clone();
    let xml = std::str::from_utf8(protected.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "</p:presentation>",
            "<p:modifyVerifier cryptAlgorithmSid=\"14\" spinCount=\"1\" saltData=\"AA==\" hashData=\"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA==\"/></p:presentation>",
            1,
        );
    std::sync::Arc::make_mut(&mut protected.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    assert_cross_slide_refusal(
        protected,
        opened_plain_slides_package(2)?,
        SlideCopyRefusal::ProtectedPresentation,
    )?;

    let mut mce = opened_plain_slide_package()?;
    let presentation = mce.opened_presentation()?.presentation_name.clone();
    let xml = std::str::from_utf8(mce.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "<p:presentation ",
            "<p:presentation xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" ",
            1,
        );
    std::sync::Arc::make_mut(&mut mce.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    assert_cross_slide_refusal(
        mce,
        opened_plain_slides_package(2)?,
        SlideCopyRefusal::MarkupCompatibility,
    )?;

    let mut unknown_external = opened_plain_slide_package()?;
    let slide = unknown_external.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    std::sync::Arc::make_mut(&mut unknown_external.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            "urn:producer:cross-policy-external".into(),
            "https://example.invalid/cross-policy".into(),
            "rIdCrossOpaque".into(),
            TargetMode::External,
        )?;
    assert_cross_slide_refusal(
        unknown_external,
        opened_plain_slides_package(2)?,
        SlideCopyRefusal::UnsupportedRelationship,
    )?;
    Ok(())
}

fn add_inbound_slide_owner(
    package: &mut Package,
    selected: &PackURI,
    owner: &PackURI,
) -> Result<()> {
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        owner.clone(),
        "application/octet-stream".into(),
        b"late owner".to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(owner)?
        .rels_mut()
        .try_add_relationship(
            "urn:producer:late-slide-owner".into(),
            selected.relative_ref(owner.base_uri()),
            "rIdLateSlide".into(),
            TargetMode::Internal,
        )?;
    Ok(())
}

fn make_package_strict(package: &mut Package) -> Result<()> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const PML: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const STRICT_PML: &str = "http://purl.oclc.org/ooxml/presentationml/main";
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const STRICT_DML: &str = "http://purl.oclc.org/ooxml/drawingml/main";

    let presentation = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let notes_relationship = package
        .opc
        .get_part(&presentation)?
        .rels()
        .iter()
        .find(|relationship| {
            relationship.reltype() == litchi_opc::constants::relationship_type::NOTES_MASTER
        })
        .map(|relationship| relationship.r_id().to_owned());
    if let Some(id) = notes_relationship {
        std::sync::Arc::make_mut(&mut package.opc)
            .get_part_mut(&presentation)?
            .rels_mut()
            .remove(&id);
    }
    let xml = std::str::from_utf8(package.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replace(
            "<p:notesMasterIdLst><p:notesMasterId r:id=\"rIdNotesMaster\"/></p:notesMasterIdLst>",
            "",
        );
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    for name in [
        "/ppt/notesMasters/notesMaster1.xml",
        "/ppt/theme/theme2.xml",
    ] {
        std::sync::Arc::make_mut(&mut package.opc)
            .remove_part(&PackURI::new(name).map_err(Error::Uri)?);
    }

    let root: Vec<_> = package
        .opc
        .rels()
        .iter()
        .map(|relationship| {
            (
                relationship.r_id().to_owned(),
                relationship.reltype().to_owned(),
                relationship.target_ref().to_owned(),
                relationship.target_mode(),
            )
        })
        .collect();
    for (id, kind, target, mode) in root {
        if let Some(local) = kind.strip_prefix(REL) {
            std::sync::Arc::make_mut(&mut package.opc)
                .rels_mut()
                .remove(&id);
            std::sync::Arc::make_mut(&mut package.opc)
                .rels_mut()
                .try_add_relationship(format!("{STRICT_REL}{local}"), target, id, mode)?;
        }
    }
    let names: Vec<_> = package
        .opc
        .iter_parts()
        .map(|part| part.partname().clone())
        .collect();
    for name in names {
        let relationships: Vec<_> = package
            .opc
            .get_part(&name)?
            .rels()
            .iter()
            .map(|relationship| {
                (
                    relationship.r_id().to_owned(),
                    relationship.reltype().to_owned(),
                    relationship.target_ref().to_owned(),
                    relationship.target_mode(),
                )
            })
            .collect();
        let part = std::sync::Arc::make_mut(&mut package.opc).get_part_mut(&name)?;
        for (id, kind, target, mode) in relationships {
            if let Some(local) = kind.strip_prefix(REL) {
                part.rels_mut().remove(&id);
                part.rels_mut().try_add_relationship(
                    format!("{STRICT_REL}{local}"),
                    target,
                    id,
                    mode,
                )?;
            }
        }
        if let Ok(xml) = std::str::from_utf8(part.blob()) {
            part.set_blob(
                xml.replace(PML, STRICT_PML)
                    .replace(DML, STRICT_DML)
                    .replace(REL_NS, STRICT_REL_NS)
                    .into_bytes(),
            );
        }
    }
    Ok(())
}

/// Convert all XML and relationship namespaces while retaining the complete
/// generated notes graph. The older strict helper removes notes parts because
/// its callers intentionally exercise a no-notes strict package.
fn make_package_strict_with_notes(package: &mut Package) -> Result<()> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const PML: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const STRICT_PML: &str = "http://purl.oclc.org/ooxml/presentationml/main";
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const STRICT_DML: &str = "http://purl.oclc.org/ooxml/drawingml/main";

    let root_relationships: Vec<_> = package
        .opc
        .rels()
        .iter()
        .map(|relationship| {
            (
                relationship.r_id().to_owned(),
                relationship.reltype().to_owned(),
                relationship.target_ref().to_owned(),
                relationship.target_mode(),
            )
        })
        .collect();
    for (id, kind, target, mode) in root_relationships {
        if let Some(local) = kind.strip_prefix(REL) {
            std::sync::Arc::make_mut(&mut package.opc)
                .rels_mut()
                .remove(&id);
            std::sync::Arc::make_mut(&mut package.opc)
                .rels_mut()
                .try_add_relationship(format!("{STRICT_REL}{local}"), target, id, mode)?;
        }
    }

    let names: Vec<_> = package
        .opc
        .iter_parts()
        .map(|part| part.partname().clone())
        .collect();
    for name in names {
        let relationships: Vec<_> = package
            .opc
            .get_part(&name)?
            .rels()
            .iter()
            .map(|relationship| {
                (
                    relationship.r_id().to_owned(),
                    relationship.reltype().to_owned(),
                    relationship.target_ref().to_owned(),
                    relationship.target_mode(),
                )
            })
            .collect();
        let part = std::sync::Arc::make_mut(&mut package.opc).get_part_mut(&name)?;
        for (id, kind, target, mode) in relationships {
            if let Some(local) = kind.strip_prefix(REL) {
                part.rels_mut().remove(&id);
                part.rels_mut().try_add_relationship(
                    format!("{STRICT_REL}{local}"),
                    target,
                    id,
                    mode,
                )?;
            }
        }
        if let Ok(xml) = std::str::from_utf8(part.blob()) {
            part.set_blob(
                xml.replace(PML, STRICT_PML)
                    .replace(DML, STRICT_DML)
                    .replace(REL_NS, STRICT_REL_NS)
                    .into_bytes(),
            );
        }
    }
    Ok(())
}

fn part_states(package: &Package) -> BTreeMap<String, (Vec<u8>, Vec<String>)> {
    package
        .opc
        .try_iter_parts()
        .map(|part| part.expect("part payload decodes"))
        .map(|part| {
            let mut relationships: Vec<_> = part
                .rels()
                .iter()
                .map(|relationship| {
                    format!(
                        "{}\0{}\0{}\0{}",
                        relationship.r_id(),
                        relationship.reltype(),
                        relationship.target_ref(),
                        relationship.is_external()
                    )
                })
                .collect();
            relationships.sort_unstable();
            (
                part.partname().as_str().to_owned(),
                (part.blob().to_vec(), relationships),
            )
        })
        .collect()
}

fn zip_member(data: &[u8], name: &str) -> Result<Vec<u8>> {
    let archive = soapberry_zip::office::ArchiveReader::new(
        data,
        soapberry_zip::office::ArchiveLimits::default(),
    )
    .map_err(|error| Error::Invalid(format!("cannot index test ZIP: {error}")))?;
    archive
        .read(name)
        .map_err(|error| Error::Invalid(format!("cannot read test ZIP member {name}: {error}")))
}

struct RawZipArchive {
    members: BTreeMap<String, RawZipMember>,
    local_order: Vec<String>,
    central_order: Vec<String>,
    comment: Vec<u8>,
}

struct RawZipMember {
    local: Vec<u8>,
    central: Vec<u8>,
}

fn raw_zip_archive(data: &[u8]) -> Result<RawZipArchive> {
    let slice = soapberry_zip::ZipArchive::from_slice(data)
        .map_err(|error| Error::Invalid(format!("cannot index raw test ZIP: {error}")))?;
    let comment = slice.comment().as_bytes().to_vec();
    let archive = slice.into_zip_archive();
    let mut scratch = vec![0_u8; soapberry_zip::RECOMMENDED_BUFFER_SIZE];
    let index = soapberry_zip::PreservationIndex::new(
        &archive,
        &mut scratch,
        soapberry_zip::office::ArchiveLimits::default(),
    )
    .map_err(|error| Error::Invalid(format!("cannot preserve raw test ZIP: {error}")))?;
    let mut members = BTreeMap::new();
    let mut local_order = Vec::with_capacity(index.entries().len());
    let mut central_order = Vec::with_capacity(index.entries().len());
    let mut local_positions = Vec::with_capacity(index.entries().len());
    for entry in index.entries() {
        let name = std::str::from_utf8(entry.raw_name_bytes())
            .map_err(|error| Error::Invalid(format!("raw ZIP member is not UTF-8: {error}")))?
            .to_owned();
        let local = entry.local_span();
        let central = entry.central_record();
        let local_start = usize::try_from(local.start)
            .map_err(|_| Error::Invalid("raw ZIP local offset exceeds usize".into()))?;
        let local_end = usize::try_from(local.end)
            .map_err(|_| Error::Invalid("raw ZIP local end exceeds usize".into()))?;
        let central_start = usize::try_from(central.start)
            .map_err(|_| Error::Invalid("raw ZIP central offset exceeds usize".into()))?;
        let central_end = usize::try_from(central.end)
            .map_err(|_| Error::Invalid("raw ZIP central end exceeds usize".into()))?;
        let local_bytes = data
            .get(local_start..local_end)
            .ok_or_else(|| Error::Invalid("raw ZIP local span is out of bounds".into()))?
            .to_vec();
        let mut central_bytes = data
            .get(central_start..central_end)
            .ok_or_else(|| Error::Invalid("raw ZIP central span is out of bounds".into()))?
            .to_vec();
        if central_bytes.len() < 46 {
            return Err(Error::Invalid("raw ZIP central record is too short".into()));
        }
        // Local-header offsets are the only central-directory bytes that must
        // move when an earlier member is regenerated or a suffix is appended.
        central_bytes[42..46].fill(0);
        if members
            .insert(
                name.clone(),
                RawZipMember {
                    local: local_bytes,
                    central: central_bytes,
                },
            )
            .is_some()
        {
            return Err(Error::Invalid(format!(
                "raw ZIP contains duplicate member {name}"
            )));
        }
        central_order.push(name.clone());
        local_positions.push((local.start, name));
    }
    local_positions.sort_unstable_by_key(|(offset, _)| *offset);
    local_order.extend(local_positions.into_iter().map(|(_, name)| name));
    Ok(RawZipArchive {
        members,
        local_order,
        central_order,
        comment,
    })
}

fn cross_physical_revision(data: &[u8]) -> [u8; 32] {
    let archive_digest = Sha256::digest(data);
    let mut digest = Sha256::new();
    digest.update(b"litchi-pptx-cross-physical-v2");
    digest.update((data.len() as u64).to_le_bytes());
    digest.update(archive_digest);
    digest.finalize().into()
}

fn rename_slide(package: &mut Package, index: usize, name: &str) -> Result<()> {
    let slide = package
        .opened_presentation()?
        .slides()
        .get(index)
        .cloned()
        .ok_or(Error::SlideIndexOutOfBounds { index, len: index })?;
    let part_name = slide.part_name().clone();
    let xml = std::str::from_utf8(package.opc.get_part(&part_name)?.blob())
        .map_err(|error| Error::Xml(format!("slide XML is not UTF-8: {error}")))?;
    let old = format!(r#"name="Slide {}""#, slide.id());
    let replacement = format!(r#"name="{name}""#);
    let renamed = xml.replacen(&old, &replacement, 1);
    if renamed == xml {
        return Err(Error::Invalid(format!(
            "test slide {index} has no canonical producer name"
        )));
    }
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&part_name)?
        .set_blob(renamed.into_bytes());
    Ok(())
}

fn attach_copy_ole(package: &mut Package) -> Result<()> {
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let ole = PackURI::new("/ppt/embeddings/copy-source.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        ole.clone(),
        litchi_opc::constants::content_type::OFC_OLE_OBJECT.into(),
        vec![0xD0, 0xCF, 0x11, 0xE0, 1, 2, 3, 4],
    )))?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::OLE_OBJECT.into(),
            ole.relative_ref(slide.base_uri()),
            "rIdCopyOle".into(),
            TargetMode::Internal,
        )?;
    Ok(())
}

fn attach_external_link(package: &mut Package) -> Result<()> {
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::HYPERLINK.into(),
            "https://example.invalid/cross-slide".into(),
            "rIdExternalCross".into(),
            TargetMode::External,
        )?;
    Ok(())
}

fn add_unknown_member(data: &[u8], name: &str) -> Result<Vec<u8>> {
    let archive = soapberry_zip::office::ArchiveReader::new(
        data,
        soapberry_zip::office::ArchiveLimits::default(),
    )
    .map_err(|error| Error::Invalid(format!("cannot index test ZIP: {error}")))?;
    let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
        soapberry_zip::office::StreamingArchiveLimits::default(),
    );
    for member in archive.file_names() {
        let bytes = archive.read(member).map_err(|error| {
            Error::Invalid(format!("cannot read test ZIP member {member}: {error}"))
        })?;
        writer.write_stored(member, &bytes).map_err(|error| {
            Error::Invalid(format!("cannot rewrite test ZIP member {member}: {error}"))
        })?;
    }
    writer
        .write_stored(name, b"unmodeled physical payload")
        .map_err(|error| Error::Invalid(format!("cannot add test ZIP member {name}: {error}")))?;
    writer
        .finish_to_bytes()
        .map_err(|error| Error::Invalid(format!("cannot finish test ZIP: {error}")))
}

fn reverse_archive_member_order(data: &[u8]) -> Result<Vec<u8>> {
    let archive = soapberry_zip::office::ArchiveReader::new(
        data,
        soapberry_zip::office::ArchiveLimits::default(),
    )
    .map_err(|error| Error::Invalid(format!("cannot index test ZIP: {error}")))?;
    let mut names: Vec<_> = archive.file_names().collect();
    names.reverse();
    let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
        soapberry_zip::office::StreamingArchiveLimits::default(),
    );
    for name in names {
        let bytes = archive.read(name).map_err(|error| {
            Error::Invalid(format!("cannot read test ZIP member {name}: {error}"))
        })?;
        writer.write_stored(name, &bytes).map_err(|error| {
            Error::Invalid(format!("cannot rewrite test ZIP member {name}: {error}"))
        })?;
    }
    writer
        .finish_to_bytes()
        .map_err(|error| Error::Invalid(format!("cannot finish test ZIP: {error}")))
}

fn with_eocd_comment(mut archive: Vec<u8>, comment: &[u8]) -> Result<Vec<u8>> {
    let comment_len = u16::try_from(comment.len())
        .map_err(|_| Error::Invalid("test ZIP comment exceeds u16".into()))?;
    let eocd = archive
        .len()
        .checked_sub(22)
        .ok_or_else(|| Error::Invalid("test ZIP has no EOCD".into()))?;
    if archive.get(eocd..eocd + 4) != Some(b"PK\x05\x06") {
        return Err(Error::Invalid("test ZIP has an invalid EOCD".into()));
    }
    archive[eocd + 20..eocd + 22].copy_from_slice(&comment_len.to_le_bytes());
    archive.extend_from_slice(comment);
    Ok(archive)
}

fn attach_copy_chart(package: &mut Package, xml: &[u8]) -> Result<PackURI> {
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let chart = PackURI::new("/ppt/charts/copy-proof.xml").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        chart.clone(),
        litchi_opc::constants::content_type::DML_CHART.into(),
        xml.to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::CHART.into(),
            chart.relative_ref(slide.base_uri()),
            "rIdCopyProof".into(),
            TargetMode::Internal,
        )?;
    Ok(chart)
}

fn add_group_connector_transfer_fixture(package: &mut Package) -> Result<()> {
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let image_name = PackURI::new("/ppt/media/group-transfer.png").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        image_name.clone(),
        "image/png".into(),
        vec![137, 80, 78, 71, 9, 8, 7, 6],
    )))?;
    let diagram_parts = [
        (
            "/ppt/diagrams/data1.xml",
            litchi_opc::constants::content_type::DML_DIAGRAM_DATA,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData",
            "rIdDiagramData",
        ),
        (
            "/ppt/diagrams/layout1.xml",
            litchi_opc::constants::content_type::DML_DIAGRAM_LAYOUT,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout",
            "rIdDiagramLayout",
        ),
        (
            "/ppt/diagrams/quickStyle1.xml",
            litchi_opc::constants::content_type::DML_DIAGRAM_STYLE,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle",
            "rIdDiagramStyle",
        ),
        (
            "/ppt/diagrams/colors1.xml",
            litchi_opc::constants::content_type::DML_DIAGRAM_COLORS,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors",
            "rIdDiagramColors",
        ),
    ];
    for (part_name, content_type, _, _) in diagram_parts {
        std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
            PackURI::new(part_name).map_err(Error::Uri)?,
            content_type.into(),
            format!(r#"<dgm:test xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" name="{part_name}"/>"#).into_bytes(),
        )))?;
    }
    let ole_name = PackURI::new("/ppt/embeddings/oleObject-transfer.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        ole_name.clone(),
        litchi_opc::constants::content_type::OFC_OLE_OBJECT.into(),
        vec![0xD0, 0xCF, 0x11, 0xE0, 1, 2, 3, 4],
    )))?;
    let target = image_name.relative_ref(slide.base_uri());
    let relationship_id = std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .relate_to(&target, litchi_opc::constants::relationship_type::IMAGE);
    for (part_name, _, relationship_type, relationship_id) in diagram_parts {
        let part_name = PackURI::new(part_name).map_err(Error::Uri)?;
        std::sync::Arc::make_mut(&mut package.opc)
            .get_part_mut(&slide)?
            .rels_mut()
            .try_add_relationship(
                relationship_type.into(),
                part_name.relative_ref(slide.base_uri()),
                relationship_id.into(),
                TargetMode::Internal,
            )?;
    }
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::OLE_OBJECT.into(),
            ole_name.relative_ref(slide.base_uri()),
            "rIdOleTransfer".into(),
            TargetMode::Internal,
        )?;
    let fragment = format!(
        r#"<p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:nvGrpSpPr><p:cNvPr id="20" name="Transfer group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/></a:xfrm></p:grpSpPr><p:pic><p:nvPicPr><p:cNvPr id="21" name="Group picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{relationship_id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic><p:sp><p:nvSpPr><p:cNvPr id="22" name="Group target"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1100000" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp><p:cxnSp><p:nvCxnSpPr><p:cNvPr id="23" name="Group connector"/><p:cNvCxnSpPr><a:stCxn id="21" idx="0"/><a:endCxn id="22" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="900000" y="450000"/><a:ext cx="200000" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp></p:grpSp>"#
    );
    let free_connector = r#"<p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvCxnSpPr><p:cNvPr id="24" name="Free connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#;
    let external_connector = r#"<p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvCxnSpPr><p:cNvPr id="25" name="External connector"/><p:cNvCxnSpPr><a:stCxn id="20" idx="0"/><a:endCxn id="22" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#;
    let unresolved_connector = r#"<p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:nvCxnSpPr><p:cNvPr id="26" name="Unresolved connector"/><p:cNvCxnSpPr><a:stCxn id="999" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#;
    let diagram = r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:nvGraphicFramePr><p:cNvPr id="27" name="Dependency diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds rel:dm="rIdDiagramData" rel:lo="rIdDiagramLayout" rel:qs="rIdDiagramStyle" rel:cs="rIdDiagramColors"/></a:graphicData></a:graphic></p:graphicFrame>"#;
    let opaque_frame = r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:opaque"><p:nvGraphicFramePr><p:cNvPr id="28" name="Opaque frame"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></p:xfrm><a:graphic><a:graphicData uri="urn:opaque"><x:payload/></a:graphicData></a:graphic></p:graphicFrame>"#;
    let ole = r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x="urn:producer"><p:nvGraphicFramePr><p:cNvPr id="29" name="Inert OLE transfer"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Inert" progId="Opaque.App" r:id="rIdOleTransfer" x:provenance="rIdOleTransfer"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>"#;
    let content_part =
        r#"<p:contentPart xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#;
    let unknown = r#"<p14:sp xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:nvSpPr><p14:cNvPr id="30" name="Opaque extension shape"/></p14:nvSpPr></p14:sp>"#;
    let owner = package.opc.get_part(&slide)?;
    let xml = super::xml::append_shape(owner.blob(), fragment.as_bytes())?;
    let xml = super::xml::append_shape(&xml, free_connector.as_bytes())?;
    let xml = super::xml::append_shape(&xml, external_connector.as_bytes())?;
    let xml = super::xml::append_shape(&xml, unresolved_connector.as_bytes())?;
    let xml = super::xml::append_shape(&xml, diagram.as_bytes())?;
    let xml = super::xml::append_shape(&xml, opaque_frame.as_bytes())?;
    let xml = super::xml::append_shape(&xml, ole.as_bytes())?;
    let xml = super::xml::append_shape(&xml, content_part.as_bytes())?;
    let xml = super::xml::append_shape(&xml, unknown.as_bytes())?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .set_blob(xml);
    Ok(())
}

#[test]
fn slide_copy_plan_is_bounded_deterministic_and_non_publishing() -> Result<()> {
    let mut package = opened_plain_slide_package()?;
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let image = PackURI::new("/ppt/media/copy-source.png").map_err(Error::Uri)?;
    let chart1 = PackURI::new("/ppt/charts/chart1.xml").map_err(Error::Uri)?;
    let chart2 = PackURI::new("/ppt/charts/chart2.xml").map_err(Error::Uri)?;
    let chart_collision = PackURI::new("/ppt/charts/chart1-copy1.xml").map_err(Error::Uri)?;
    let workbook = PackURI::new("/ppt/embeddings/data1.xlsx").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        image.clone(),
        "image/png".into(),
        vec![137, 80, 78, 71, 1, 2, 3, 4],
    )))?;
    for name in [&chart1, &chart2, &chart_collision] {
        std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
            name.clone(),
            litchi_opc::constants::content_type::DML_CHART.into(),
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#
                .to_vec(),
        )))?;
    }
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        workbook.clone(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet".into(),
        vec![80, 75, 3, 4, 9, 8, 7, 6],
    )))?;
    for chart in [&chart1, &chart2] {
        let target = image.relative_ref(chart.base_uri());
        std::sync::Arc::make_mut(&mut package.opc)
            .get_part_mut(chart)?
            .rels_mut()
            .try_add_relationship(
                litchi_opc::constants::relationship_type::IMAGE.into(),
                target,
                "rIdImage".into(),
                TargetMode::Internal,
            )?;
    }
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&chart1)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::PACKAGE.into(),
            workbook.relative_ref(chart1.base_uri()),
            "rIdWorkbook".into(),
            TargetMode::Internal,
        )?;
    for (id, chart) in [("rIdChart1", &chart1), ("rIdChart2", &chart2)] {
        std::sync::Arc::make_mut(&mut package.opc)
            .get_part_mut(&slide)?
            .rels_mut()
            .try_add_relationship(
                litchi_opc::constants::relationship_type::CHART.into(),
                chart.relative_ref(slide.base_uri()),
                id.into(),
                TargetMode::Internal,
            )?;
    }
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::HYPERLINK.into(),
            "https://example.invalid/inert".into(),
            "rIdExternal".into(),
            TargetMode::External,
        )?;
    let vba = PackURI::new("/ppt/vbaProject.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        vba.clone(),
        litchi_opc::constants::content_type::OFC_VBA_PROJECT.into(),
        vec![0xD0, 0xCF, 0x11, 0xE0],
    )))?;
    let presentation = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&presentation)?
        .set_content_type(litchi_opc::constants::content_type::PML_PRES_MACRO_MAIN.into())?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&presentation)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::VBA_PROJECT.into(),
            vba.relative_ref(presentation.base_uri()),
            "rIdVbaProject".into(),
            TargetMode::Internal,
        )?;

    let before = part_states(&package);
    let snapshot = package.opened_presentation()?;
    let revision = snapshot.revision();
    let plan = snapshot.plan_slide_copy(0_usize, 1)?;
    assert_eq!(plan.position(), 1);
    assert_eq!(plan.slide_id(), 257);
    assert_eq!(plan.presentation_relationship_id(), "rId5");
    assert_eq!(plan.external_relationship_count(), 1);
    assert_eq!(
        plan.reused_layout().as_str(),
        "/ppt/slideLayouts/slideLayout1.xml"
    );
    assert_eq!(plan.parts().len(), 5);
    assert!(plan.planned_bytes() > workbook.as_str().len());
    assert!(
        plan.parts().iter().any(|part| part.source() == &slide
            && part.target().as_str() == "/ppt/slides/slide1-copy1.xml")
    );
    assert!(plan.parts().iter().any(|part| {
        part.source() == &chart1 && part.target().as_str() == "/ppt/charts/chart1-copy2.xml"
    }));
    assert_eq!(
        plan.parts()
            .iter()
            .filter(|part| part.source() == &image)
            .count(),
        1,
        "the diamond dependency must be planned once"
    );
    assert!(
        plan.parts()
            .windows(2)
            .all(|pair| pair[0].source().as_str() < pair[1].source().as_str())
    );
    assert_eq!(plan, snapshot.plan_slide_copy(0_usize, 1)?);
    assert_eq!(snapshot.revision(), revision);
    assert_eq!(part_states(&package), before);
    Ok(())
}

#[test]
fn slide_copy_plan_refuses_cycles_and_unknown_internal_relationships() -> Result<()> {
    let mut cyclic = opened_plain_slide_package()?;
    let slide = cyclic.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let first = PackURI::new("/ppt/charts/cycle1.xml").map_err(Error::Uri)?;
    let second = PackURI::new("/ppt/charts/cycle2.xml").map_err(Error::Uri)?;
    for name in [&first, &second] {
        std::sync::Arc::make_mut(&mut cyclic.opc).try_add_part(Box::new(BlobPart::new(
            name.clone(),
            litchi_opc::constants::content_type::DML_CHART.into(),
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#
                .to_vec(),
        )))?;
    }
    std::sync::Arc::make_mut(&mut cyclic.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::CHART.into(),
            first.relative_ref(slide.base_uri()),
            "rIdCycle".into(),
            TargetMode::Internal,
        )?;
    std::sync::Arc::make_mut(&mut cyclic.opc)
        .get_part_mut(&first)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::CHART.into(),
            second.relative_ref(first.base_uri()),
            "rIdNext".into(),
            TargetMode::Internal,
        )?;
    std::sync::Arc::make_mut(&mut cyclic.opc)
        .get_part_mut(&second)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::CHART.into(),
            first.relative_ref(second.base_uri()),
            "rIdBack".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        cyclic.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::DependencyCycle.kind()
    );

    let mut unknown = opened_plain_slide_package()?;
    let slide = unknown.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let payload = PackURI::new("/ppt/unknown/payload.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut unknown.opc).try_add_part(Box::new(BlobPart::new(
        payload.clone(),
        "application/octet-stream".into(),
        vec![1, 2, 3],
    )))?;
    std::sync::Arc::make_mut(&mut unknown.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            "urn:producer:unknown-owner".into(),
            payload.relative_ref(slide.base_uri()),
            "rIdUnknown".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        unknown.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::UnsupportedRelationship.kind()
    );
    Ok(())
}

#[test]
fn slide_copy_plan_refuses_shared_owners_mce_protection_and_signatures() -> Result<()> {
    let notes = opened_two_slide_package()?;
    assert_refused_kind!(
        notes.opened_presentation()?.plan_slide_copy(0_usize, 2),
        SlideCopyRefusal::SharedOwner.kind()
    );

    let mut mce = opened_plain_slide_package()?;
    let slide = mce.opened_presentation()?.slides()[0].part_name().clone();
    let xml = std::str::from_utf8(mce.opc.get_part(&slide)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "<p:sld ",
            "<p:sld xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:p14=\"urn:test\" mc:Ignorable=\"p14\" ",
            1,
        );
    std::sync::Arc::make_mut(&mut mce.opc)
        .get_part_mut(&slide)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        mce.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::MarkupCompatibility.kind()
    );

    let mut protected = opened_plain_slide_package()?;
    let presentation = protected.opened_presentation()?.presentation_name.clone();
    let xml = std::str::from_utf8(protected.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "</p:presentation>",
            "<p:modifyVerifier cryptAlgorithmSid=\"14\" spinCount=\"1\" saltData=\"AA==\" hashData=\"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA==\"/></p:presentation>",
            1,
        );
    std::sync::Arc::make_mut(&mut protected.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        protected.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::ProtectedPresentation.kind()
    );

    let mut signed = opened_plain_slide_package()?;
    std::sync::Arc::make_mut(&mut signed.opc)
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::DIGITAL_SIGNATURE_ORIGIN.into(),
            "_xmlsignatures/origin.sigs".into(),
            "rIdSignature".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        signed.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::SignedPackage.kind()
    );
    Ok(())
}

#[test]
fn slide_copy_plan_refuses_global_tables_and_enforces_closure_limits() -> Result<()> {
    let mut table = opened_plain_slide_package()?;
    let slide = table.opened_presentation()?.slides()[0].part_name().clone();
    let xml = std::str::from_utf8(table.opc.get_part(&slide)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen("</p:spTree>", "<a:tbl/></p:spTree>", 1);
    std::sync::Arc::make_mut(&mut table.opc)
        .get_part_mut(&slide)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        table.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::GlobalTableStyle.kind()
    );

    let mut extension = opened_plain_slide_package()?;
    let slide = extension.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let xml = std::str::from_utf8(extension.opc.get_part(&slide)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "</p:spTree>",
            "<p14:sp xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\"/></p:spTree>",
            1,
        );
    std::sync::Arc::make_mut(&mut extension.opc)
        .get_part_mut(&slide)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        extension.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );

    let bounds = opened_plain_slide_package()?;
    assert!(matches!(
        bounds.opened_presentation()?.plan_slide_copy(0_usize, 2),
        Err(Error::SlideIndexOutOfBounds { index: 2, len: 2 })
    ));

    let mut limited = opened_plain_slide_package()?;
    let slide = limited.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let image = PackURI::new("/ppt/media/limited.png").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut limited.opc).try_add_part(Box::new(BlobPart::new(
        image.clone(),
        "image/png".into(),
        vec![1, 2, 3, 4],
    )))?;
    std::sync::Arc::make_mut(&mut limited.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::IMAGE.into(),
            image.relative_ref(slide.base_uri()),
            "rIdImage".into(),
            TargetMode::Internal,
        )?;
    let limits = Limits::new(1, 1024 * 1024, 1024, 4, 1024 * 1024, 64 * 1024 * 1024)
        .ok_or_else(|| Error::Invalid("test limits are invalid".into()))?;
    assert!(matches!(
        limited
            .opened_presentation_with_limits(limits)?
            .plan_slide_copy(0_usize, 1),
        Err(Error::Limit {
            kind: crate::opened::LimitKind::Parts,
            ..
        })
    ));
    Ok(())
}

#[test]
fn slide_copy_plan_validates_owned_xml_and_external_topology() -> Result<()> {
    let mut extension = opened_plain_slide_package()?;
    attach_copy_chart(
        &mut extension,
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><future:opaque xmlns:future="urn:future"/></c:chartSpace>"#,
    )?;
    assert_refused_kind!(
        extension.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );

    let mut encoded_mce = opened_plain_slide_package()?;
    attach_copy_chart(
        &mut encoded_mce,
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/200&#x36;"/>"#,
    )?;
    assert_refused_kind!(
        encoded_mce
            .opened_presentation()?
            .plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::MarkupCompatibility.kind()
    );

    let mut table = opened_plain_slide_package()?;
    attach_copy_chart(
        &mut table,
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:tbl/></c:chartSpace>"#,
    )?;
    assert_refused_kind!(
        table.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::GlobalTableStyle.kind()
    );

    let mut opaque_xml_media = opened_plain_slide_package()?;
    let slide = opaque_xml_media.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let svg = PackURI::new("/ppt/media/unmodeled.svg").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut opaque_xml_media.opc).try_add_part(Box::new(BlobPart::new(
        svg.clone(),
        "image/svg+XmL; charset=utf-8".into(),
        br#"<svg xmlns="http://www.w3.org/2000/svg"/>"#.to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut opaque_xml_media.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::IMAGE.into(),
            svg.relative_ref(slide.base_uri()),
            "rIdSvg".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        opaque_xml_media
            .opened_presentation()?
            .plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );

    let mut opaque_xml_package = opened_plain_slide_package()?;
    let slide = opaque_xml_package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let payload = PackURI::new("/ppt/embeddings/unmodeled.xml").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut opaque_xml_package.opc).try_add_part(Box::new(BlobPart::new(
        payload.clone(),
        "Application/XML; Charset=UTF-8".into(),
        br#"<opaque/>"#.to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut opaque_xml_package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::PACKAGE.into(),
            payload.relative_ref(slide.base_uri()),
            "rIdXmlPackage".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        opaque_xml_package
            .opened_presentation()?
            .plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::UnknownSemanticSurface.kind()
    );

    let mut external_layout = opened_plain_slide_package()?;
    let slide = external_layout.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    std::sync::Arc::make_mut(&mut external_layout.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::SLIDE_LAYOUT.into(),
            "https://example.invalid/layout".into(),
            "rIdExternalLayout".into(),
            TargetMode::External,
        )?;
    assert_refused_kind!(
        external_layout
            .opened_presentation()?
            .plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::SharedOwner.kind()
    );

    let mut unknown_external = opened_plain_slide_package()?;
    let slide = unknown_external.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    std::sync::Arc::make_mut(&mut unknown_external.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .try_add_relationship(
            "urn:producer:external-owner".into(),
            "https://example.invalid/opaque".into(),
            "rIdExternalOpaque".into(),
            TargetMode::External,
        )?;
    assert_refused_kind!(
        unknown_external
            .opened_presentation()?
            .plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::UnsupportedRelationship.kind()
    );
    Ok(())
}

#[test]
fn slide_copy_plan_reuses_only_a_registered_layout() -> Result<()> {
    let mut package = opened_plain_slide_package()?;
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let orphan = PackURI::new("/ppt/slideLayouts/orphan.xml").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        orphan.clone(),
        litchi_opc::constants::content_type::PML_SLIDE_LAYOUT.into(),
        br#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#
            .to_vec(),
    )))?;
    let layout_id = package
        .opc
        .get_part(&slide)?
        .rels()
        .iter()
        .find(|relationship| {
            crate::parts::is_relationship_type(
                relationship.reltype(),
                litchi_opc::constants::relationship_type::SLIDE_LAYOUT,
                "slideLayout",
            )
        })
        .map(|relationship| relationship.r_id().to_owned())
        .ok_or_else(|| Error::Invalid("test slide lacks a layout relationship".into()))?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .rels_mut()
        .retarget(&layout_id, orphan.relative_ref(slide.base_uri()))?;
    assert_refused_kind!(
        package.opened_presentation()?.plan_slide_copy(0_usize, 1),
        SlideCopyRefusal::SharedOwner.kind()
    );
    Ok(())
}

#[test]
fn slide_copy_plan_accepts_the_strict_shared_layout_boundary() -> Result<()> {
    let mut strict = borrowed_plain_slide_package()?;
    make_package_strict(&mut strict)?;
    let plan = strict.opened_presentation()?.plan_slide_copy(0_usize, 1)?;
    assert_eq!(plan.source().id(), 256);
    assert_eq!(plan.slide_id(), 257);
    assert_eq!(
        plan.reused_layout().as_str(),
        "/ppt/slideLayouts/slideLayout1.xml"
    );
    let published = strict.apply_slide_copy_plan(&plan)?;
    assert_eq!(published.slides().len(), 2);
    let reopened = Package::from_bytes(&strict.to_bytes()?)?;
    assert_eq!(reopened.opened_presentation()?.slides().len(), 2);
    Ok(())
}

#[test]
fn slide_copy_plan_applies_atomically_rewrites_ownership_and_reopens() -> Result<()> {
    let mut authored = opened_plain_slide_package()?;
    let chart = attach_copy_chart(
        &mut authored,
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#,
    )?;
    let image = PackURI::new("/ppt/media/copy-proof.png").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut authored.opc).try_add_part(Box::new(BlobPart::new(
        image.clone(),
        "image/png".into(),
        vec![137, 80, 78, 71, 4, 3, 2, 1],
    )))?;
    std::sync::Arc::make_mut(&mut authored.opc)
        .get_part_mut(&chart)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::IMAGE.into(),
            image.relative_ref(chart.base_uri()),
            "rIdImage".into(),
            TargetMode::Internal,
        )?;
    std::sync::Arc::make_mut(&mut authored.opc)
        .get_part_mut(&chart)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::HYPERLINK.into(),
            "https://example.invalid/inert".into(),
            "rIdExternal".into(),
            TargetMode::External,
        )?;
    let unrelated = PackURI::new("/ppt/media/unrelated.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut authored.opc).try_add_part(Box::new(BlobPart::new(
        unrelated.clone(),
        "application/octet-stream".into(),
        vec![9, 9, 8, 8],
    )))?;

    // Borrowed ingress intentionally has no physical-source provenance. Make
    // the fixture canonical first so this remains the semantic borrowed-source
    // copy/inverse regression; owned raw-topology behavior is covered by
    // `cross_slide_copy_preserves_noncanonical_destination_members_and_live_inverse`.
    let authored_bytes = authored.to_bytes()?;
    let source_bytes = Package::from_bytes(&authored_bytes)?.to_bytes()?;
    let mut package = Package::from_bytes(&source_bytes)?;
    let before = part_states(&package);
    let plan = package.opened_presentation()?.plan_slide_copy(0_usize, 1)?;
    let durable_inverse =
        Patch::from_bytes(&plan.patch().inverse().to_bytes()?, Limits::default())?;
    let mapping: HashMap<_, _> = plan
        .parts()
        .iter()
        .map(|part| (part.source().clone(), part.target().clone()))
        .collect();
    let copied_slide = mapping
        .get(plan.source().part_name())
        .cloned()
        .ok_or_else(|| Error::Invalid("planned slide target disappeared".into()))?;
    let untouched = package.opc.get_part(&unrelated)?.blob().to_vec();

    let published = package.apply_slide_copy_plan(&plan)?;
    assert_eq!(published.slides().len(), 2);
    assert_eq!(published.slides()[1].id(), plan.slide_id());
    assert_eq!(published.slides()[1].part_name(), &copied_slide);
    assert_eq!(package.opc.get_part(&unrelated)?.blob(), untouched);
    for planned in plan.parts() {
        let source = package.opc.get_part(planned.source())?;
        let copied = package.opc.get_part(planned.target())?;
        assert_eq!(copied.blob(), source.blob());
        assert_ne!(copied.partname(), source.partname());
        for relationship in copied.rels().iter() {
            if relationship.is_external() {
                assert_eq!(relationship.target_ref(), "https://example.invalid/inert");
                continue;
            }
            let target = relationship.target_partname()?;
            if target != *plan.reused_layout() {
                assert!(
                    mapping
                        .values()
                        .any(|planned_target| planned_target == &target),
                    "copied relationship aliases source part {target}"
                );
                assert!(!mapping.contains_key(&target));
            }
            assert_eq!(
                relationship.target_ref(),
                target.relative_ref(copied.partname().base_uri())
            );
        }
    }

    let published_bytes = package.to_bytes()?;
    let mut reopened = Package::from_bytes(&published_bytes)?;
    let reopened_root = reopened.opened_presentation()?;
    assert_eq!(reopened_root.slides().len(), 2);
    assert_eq!(reopened_root.slides()[1].part_name(), &copied_slide);
    reopened = reopened.apply(&durable_inverse)?.into_package();
    assert_eq!(part_states(&reopened), before);
    assert_eq!(reopened.to_bytes()?, source_bytes);
    Ok(())
}

#[test]
fn slide_copy_application_refuses_stale_complete_graph() -> Result<()> {
    let mut package = opened_plain_slide_package()?;
    let unrelated = PackURI::new("/ppt/media/stale-proof.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        unrelated.clone(),
        "application/octet-stream".into(),
        vec![1, 2, 3],
    )))?;
    let plan = package.opened_presentation()?.plan_slide_copy(0_usize, 1)?;
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&unrelated)?
        .set_blob(vec![3, 2, 1]);
    let before_apply = part_states(&package);
    assert!(matches!(
        package.apply_slide_copy_plan(&plan),
        Err(Error::PatchConflict)
    ));
    assert_eq!(part_states(&package), before_apply);
    Ok(())
}

#[test]
fn slide_copy_application_refuses_result_limit_and_nonempty_slide_id() -> Result<()> {
    let package = opened_plain_slide_package()?;
    let current_parts = package.opc.part_count();
    let limits = Limits::new(
        current_parts,
        128 * 1024 * 1024,
        1024,
        1,
        1024,
        64 * 1024 * 1024,
    )
    .ok_or_else(|| Error::Invalid("test limits are invalid".into()))?;
    assert!(matches!(
        package
            .opened_presentation_with_limits(limits)?
            .plan_slide_copy(0_usize, 1),
        Err(Error::Limit {
            kind: crate::opened::LimitKind::Parts,
            ..
        })
    ));

    let mut malformed = opened_plain_slide_package()?;
    let presentation = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let xml = std::str::from_utf8(malformed.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Invalid(error.to_string()))?;
    let xml = xml
        .replacen("/></p:sldIdLst>", "><p:ext/></p:sldId></p:sldIdLst>", 1)
        .into_bytes();
    std::sync::Arc::make_mut(&mut malformed.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml);
    let before = part_states(&malformed);
    assert!(
        malformed
            .opened_presentation()?
            .plan_slide_copy(0_usize, 1)
            .is_err()
    );
    assert_eq!(part_states(&malformed), before);
    Ok(())
}

#[test]
fn slide_removal_plan_handles_first_middle_and_last_durably() -> Result<()> {
    for position in [0_usize, 1, 3] {
        let mut package = borrowed_plain_slides_package(4)?;
        let source_bytes = package.to_bytes()?;
        let before = part_states(&package);
        let snapshot = package.opened_presentation()?;
        let source_slides = snapshot.slides().to_vec();
        let selected = source_slides[position].clone();
        let plan = snapshot.plan_slide_removal(position)?;
        let named_plan = snapshot.plan_slide_removal(selected.name())?;

        assert_eq!(plan, named_plan);
        assert_eq!(plan.position(), position);
        assert_eq!(plan.source(), &selected);
        assert_eq!(plan.source_revision(), snapshot.revision());
        assert!(plan.planned_bytes() > 0);
        assert_eq!(plan.patch().resource_count(), 2);
        assert_eq!(
            plan.patch()
                .resources()
                .map(PackURI::as_str)
                .collect::<Vec<_>>(),
            vec!["/ppt/presentation.xml", selected.part_name().as_str()]
        );
        assert!(package.opc.contains_part(plan.retained_layout()));
        assert_eq!(part_states(&package), before, "planning must not publish");

        let durable_inverse = crate::slide_removal::Patch::from_bytes(
            &plan.patch().inverse().to_bytes()?,
            Limits::default(),
        )?;
        let published = package.apply_slide_removal_plan(&plan)?;
        let expected: Vec<_> = source_slides
            .iter()
            .filter(|slide| slide.id() != selected.id())
            .map(|slide| {
                (
                    slide.id(),
                    slide.name().to_owned(),
                    slide.part_name().clone(),
                )
            })
            .collect();
        let actual: Vec<_> = published
            .slides()
            .iter()
            .map(|slide| {
                (
                    slide.id(),
                    slide.name().to_owned(),
                    slide.part_name().clone(),
                )
            })
            .collect();
        assert_eq!(actual, expected);
        assert!(!package.opc.contains_part(selected.part_name()));
        assert!(package.opc.contains_part(plan.retained_layout()));
        let after = part_states(&package);
        for (name, state) in &before {
            if name != "/ppt/presentation.xml" && name != selected.part_name().as_str() {
                assert_eq!(
                    after.get(name),
                    Some(state),
                    "unselected part changed: {name}"
                );
            }
        }

        let published_bytes = package.to_bytes()?;
        let source_content_types = zip_member(&source_bytes, "[Content_Types].xml")?;
        let published_content_types = zip_member(&published_bytes, "[Content_Types].xml")?;
        let selected_override = format!("PartName=\"{}\"", selected.part_name().as_str());
        assert!(
            std::str::from_utf8(&source_content_types)
                .map_err(|error| Error::Xml(error.to_string()))?
                .contains(&selected_override)
        );
        assert!(
            !std::str::from_utf8(&published_content_types)
                .map_err(|error| Error::Xml(error.to_string()))?
                .contains(&selected_override),
            "removed slide override survived [Content_Types].xml"
        );
        let mut reopened = Package::from_bytes(&published_bytes)?;
        assert_eq!(reopened.opened_presentation()?.slides().len(), 3);
        assert!(!reopened.opc.contains_part(selected.part_name()));
        reopened.apply_slide_removal_patch(&durable_inverse)?;
        assert_eq!(part_states(&reopened), before);
        let restored_bytes = reopened.to_bytes()?;
        assert_eq!(
            zip_member(&restored_bytes, "[Content_Types].xml")?,
            source_content_types,
            "inverse must restore exact content-type defaults and overrides"
        );
        assert_eq!(restored_bytes, source_bytes);
    }
    Ok(())
}

#[test]
fn slide_removal_plan_removes_owned_parts_and_refuses_shared_owners() -> Result<()> {
    let dependency_cases = [
        (
            litchi_opc::constants::relationship_type::CHART,
            litchi_opc::constants::content_type::DML_CHART,
            "/ppt/charts/remove-refusal.xml",
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#
                .as_slice(),
        ),
        (
            litchi_opc::constants::relationship_type::IMAGE,
            "image/png",
            "/ppt/media/remove-refusal.png",
            b"private-image".as_slice(),
        ),
        (
            "urn:producer:custom-xml",
            "application/xml",
            "/ppt/customXml/remove-refusal.xml",
            b"<opaque/>".as_slice(),
        ),
    ];
    for (relationship_type, content_type, target_name, payload) in dependency_cases {
        let mut package = opened_plain_slides_package(2)?;
        let selected = package.opened_presentation()?.slides()[0]
            .part_name()
            .clone();
        let target = PackURI::new(target_name).map_err(Error::Uri)?;
        std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
            target.clone(),
            content_type.into(),
            payload.to_vec(),
        )))?;
        std::sync::Arc::make_mut(&mut package.opc)
            .get_part_mut(&selected)?
            .rels_mut()
            .try_add_relationship(
                relationship_type.into(),
                target.relative_ref(selected.base_uri()),
                "rIdRemovalRefusal".into(),
                TargetMode::Internal,
            )?;
        let before = part_states(&package);
        // A Part only the removed slide targets leaves with it.
        let plan = package.opened_presentation()?.plan_slide_removal(0_usize)?;
        assert_eq!(plan.patch().resource_count(), 3, "{target_name}");
        assert!(plan.patch().resources().any(|name| name == &target));
        assert_eq!(part_states(&package), before);

        // A Part another slide also targets stays.
        let other = package.opened_presentation()?.slides()[1]
            .part_name()
            .clone();
        std::sync::Arc::make_mut(&mut package.opc)
            .get_part_mut(&other)?
            .rels_mut()
            .try_add_relationship(
                relationship_type.into(),
                target.relative_ref(other.base_uri()),
                "rIdSharedDependency".into(),
                TargetMode::Internal,
            )?;
        let plan = package.opened_presentation()?.plan_slide_removal(0_usize)?;
        assert_eq!(plan.patch().resource_count(), 2, "{target_name}");
    }

    let mut external = opened_plain_slides_package(2)?;
    let selected = external.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    std::sync::Arc::make_mut(&mut external.opc)
        .get_part_mut(&selected)?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::HYPERLINK.into(),
            "https://example.invalid/removal".into(),
            "rIdExternalRemoval".into(),
            TargetMode::External,
        )?;
    // An external edge leaves with the removed slide.
    let plan = external
        .opened_presentation()?
        .plan_slide_removal(0_usize)?;
    assert_eq!(plan.patch().resource_count(), 2);

    let mut shared = opened_plain_slides_package(2)?;
    let slides = shared.opened_presentation()?.slides().to_vec();
    std::sync::Arc::make_mut(&mut shared.opc)
        .get_part_mut(slides[1].part_name())?
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::SLIDE.into(),
            slides[0]
                .part_name()
                .relative_ref(slides[1].part_name().base_uri()),
            "rIdSharedSlide".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        shared.opened_presentation()?.plan_slide_removal(0_usize),
        SlideRemovalRefusal::SharedOwner.kind()
    );

    let mut arbitrary_owner = opened_plain_slides_package(2)?;
    let selected = arbitrary_owner.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let owner = PackURI::new("/ppt/customXml/removal-owner.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut arbitrary_owner.opc).try_add_part(Box::new(BlobPart::new(
        owner.clone(),
        "application/octet-stream".into(),
        b"arbitrary owner".to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut arbitrary_owner.opc)
        .get_part_mut(&owner)?
        .rels_mut()
        .try_add_relationship(
            "urn:producer:owns-slide".into(),
            selected.relative_ref(owner.base_uri()),
            "rIdOwnedSlide".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        arbitrary_owner
            .opened_presentation()?
            .plan_slide_removal(0_usize),
        SlideRemovalRefusal::SharedOwner.kind()
    );

    let mut custom_show = opened_plain_slides_package(2)?;
    let snapshot = custom_show.opened_presentation()?;
    let selected_relationship = snapshot.slides()[0].relationship_id.clone();
    let presentation = snapshot.presentation_name.clone();
    let xml = std::str::from_utf8(custom_show.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "</p:presentation>",
            &format!(
                "<p:custShowLst><p:custShow name=\"selected\" id=\"1\"><p:sldLst><p:sld r:id=\"{selected_relationship}\"/></p:sldLst></p:custShow></p:custShowLst></p:presentation>"
            ),
            1,
        );
    std::sync::Arc::make_mut(&mut custom_show.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        custom_show
            .opened_presentation()?
            .plan_slide_removal(0_usize),
        SlideRemovalRefusal::SharedOwner.kind()
    );

    for (start, end) in [(256, 258), (900, 999)] {
        let mut slide_range = opened_plain_slides_package(3)?;
        let presentation = slide_range.opened_presentation()?.presentation_name.clone();
        let xml = std::str::from_utf8(slide_range.opc.get_part(&presentation)?.blob())
            .map_err(|error| Error::Xml(error.to_string()))?
            .replacen(
                "</p:presentation>",
                &format!(
                    "<p:showPr><p:sldRg st=\"{start}\" end=\"{end}\"/></p:showPr></p:presentation>"
                ),
                1,
            );
        std::sync::Arc::make_mut(&mut slide_range.opc)
            .get_part_mut(&presentation)?
            .set_blob(xml.into_bytes());
        let before = part_states(&slide_range);
        assert_refused_kind!(
            slide_range
                .opened_presentation()?
                .plan_slide_removal(1_usize),
            SlideRemovalRefusal::SharedOwner.kind()
        );
        assert_eq!(part_states(&slide_range), before);
    }

    let mut hostile = opened_plain_slides_package(2)?;
    let selected = hostile.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let layout_relationship = hostile
        .opc
        .get_part(&selected)?
        .rels()
        .iter()
        .next()
        .ok_or_else(|| Error::Invalid("test slide has no layout relationship".into()))?
        .r_id()
        .to_owned();
    let hostile_layout = PackURI::new("/ppt/media/not-a-layout-owner.xml").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut hostile.opc).try_add_part(Box::new(BlobPart::new(
        hostile_layout.clone(),
        litchi_opc::constants::content_type::PML_SLIDE_LAYOUT.into(),
        br#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#
            .to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut hostile.opc)
        .get_part_mut(&selected)?
        .rels_mut()
        .retarget(
            &layout_relationship,
            hostile_layout.relative_ref(selected.base_uri()),
        )?;
    assert_refused_kind!(
        hostile.opened_presentation()?.plan_slide_removal(0_usize),
        SlideRemovalRefusal::AmbiguousTopology.kind()
    );
    Ok(())
}

#[test]
fn slide_removal_plan_refuses_policy_surfaces_bounds_and_stale_graphs() -> Result<()> {
    let sole = opened_plain_slide_package()?;
    sole.opened_presentation()?.plan_slide_removal(0_usize)?;
    assert!(matches!(
        sole.opened_presentation()?.plan_slide_removal(1_usize),
        Err(Error::SlideIndexOutOfBounds { index: 1, len: 1 })
    ));

    let mut root_fragment = opened_plain_slides_package(2)?;
    std::sync::Arc::make_mut(&mut root_fragment.opc)
        .rels_mut()
        .try_add_relationship(
            "urn:producer:fragment-owner".into(),
            "ppt/presentation.xml#opaque".into(),
            "rIdRootFragment".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        root_fragment
            .opened_presentation()?
            .plan_slide_removal(0_usize),
        SlideRemovalRefusal::AmbiguousTopology.kind()
    );

    for attributes in [
        "futureOwner=\"opaque\"",
        "xmlns:u=\"urn:producer:future\" u:future=\"opaque\"",
        "u:future=\"opaque\"",
    ] {
        let mut unknown_attribute = opened_plain_slides_package(2)?;
        let presentation = unknown_attribute
            .opened_presentation()?
            .presentation_name
            .clone();
        let xml = std::str::from_utf8(unknown_attribute.opc.get_part(&presentation)?.blob())
            .map_err(|error| Error::Xml(error.to_string()))?
            .replacen(
                "<p:presentation ",
                &format!("<p:presentation {attributes} "),
                1,
            );
        std::sync::Arc::make_mut(&mut unknown_attribute.opc)
            .get_part_mut(&presentation)?
            .set_blob(xml.into_bytes());
        let result = unknown_attribute
            .opened_presentation()
            .and_then(|snapshot| snapshot.plan_slide_removal(0_usize));
        if attributes.starts_with("xmlns:") || !attributes.contains(':') {
            assert_refused_kind!(result, SlideRemovalRefusal::UnknownSemanticSurface.kind());
        } else {
            assert!(match result {
                Err(Error::Invalid(_) | Error::Xml(_)) => true,
                Err(Error::Refused(refusal)) => {
                    refusal.kind() == SlideRemovalRefusal::UnknownSemanticSurface.kind()
                },
                _ => false,
            });
        }
    }

    // The default text style holds paragraph formatting only, so producer
    // vocabulary inside it is admitted.
    for default_text_style in [
        r#"<p:defaultTextStyle><a:defPPr futureOwner="opaque"/></p:defaultTextStyle>"#,
        r#"<p:defaultTextStyle><a:futureOwner/></p:defaultTextStyle>"#,
    ] {
        let mut unknown_drawingml = opened_plain_slides_package(2)?;
        let presentation = unknown_drawingml
            .opened_presentation()?
            .presentation_name
            .clone();
        let xml = std::str::from_utf8(unknown_drawingml.opc.get_part(&presentation)?.blob())
            .map_err(|error| Error::Xml(error.to_string()))?
            .replacen("<p:defaultTextStyle/>", default_text_style, 1);
        std::sync::Arc::make_mut(&mut unknown_drawingml.opc)
            .get_part_mut(&presentation)?
            .set_blob(xml.into_bytes());
        unknown_drawingml
            .opened_presentation()?
            .plan_slide_removal(0_usize)?;
    }

    let mut signed = opened_plain_slides_package(2)?;
    std::sync::Arc::make_mut(&mut signed.opc)
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::DIGITAL_SIGNATURE_ORIGIN.into(),
            "_xmlsignatures/origin.sigs".into(),
            "rIdRemovalSignature".into(),
            TargetMode::Internal,
        )?;
    assert_refused_kind!(
        signed.opened_presentation()?.plan_slide_removal(0_usize),
        SlideRemovalRefusal::SignedPackage.kind()
    );

    let mut macros = opened_plain_slides_package(2)?;
    let presentation = macros.opened_presentation()?.presentation_name.clone();
    std::sync::Arc::make_mut(&mut macros.opc)
        .get_part_mut(&presentation)?
        .set_content_type(litchi_opc::constants::content_type::PML_PRES_MACRO_MAIN.into())?;
    assert_refused_kind!(
        macros.opened_presentation()?.plan_slide_removal(0_usize),
        SlideRemovalRefusal::MacroEnabledPackage.kind()
    );

    for mutate_slide in [false, true] {
        let mut mce = opened_plain_slides_package(2)?;
        let snapshot = mce.opened_presentation()?;
        let target = if mutate_slide {
            snapshot.slides()[0].part_name().clone()
        } else {
            snapshot.presentation_name.clone()
        };
        let xml = std::str::from_utf8(mce.opc.get_part(&target)?.blob())
            .map_err(|error| Error::Xml(error.to_string()))?
            .replacen(
                if mutate_slide { "<p:sld " } else { "<p:presentation " },
                if mutate_slide {
                    "<p:sld xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
                } else {
                    "<p:presentation xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
                },
                1,
            );
        std::sync::Arc::make_mut(&mut mce.opc)
            .get_part_mut(&target)?
            .set_blob(xml.into_bytes());
        // A bare declaration carries no alternate content.
        mce.opened_presentation()?.plan_slide_removal(0_usize)?;
    }
    let mut mce = opened_plain_slides_package(2)?;
    let presentation = mce.opened_presentation()?.presentation_name.clone();
    let xml = std::str::from_utf8(mce.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "<p:presentation ",
            "<p:presentation xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"p14\" xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\" ",
            1,
        );
    std::sync::Arc::make_mut(&mut mce.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        mce.opened_presentation()?.plan_slide_removal(0_usize),
        SlideRemovalRefusal::MarkupCompatibility.kind()
    );

    let mut protected = opened_plain_slides_package(2)?;
    let presentation = protected.opened_presentation()?.presentation_name.clone();
    let xml = std::str::from_utf8(protected.opc.get_part(&presentation)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "</p:presentation>",
            "<p:modifyVerifier cryptAlgorithmSid=\"14\" spinCount=\"1\" saltData=\"AA==\" hashData=\"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA==\"/></p:presentation>",
            1,
        );
    std::sync::Arc::make_mut(&mut protected.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml.into_bytes());
    assert_refused_kind!(
        protected.opened_presentation()?.plan_slide_removal(0_usize),
        SlideRemovalRefusal::ProtectedPresentation.kind()
    );

    let limited = opened_plain_slides_package(2)?;
    let limits = Limits::new(4_096, 1, 1024, 1, 1024, 64 * 1024 * 1024)
        .ok_or_else(|| Error::Invalid("test limits are invalid".into()))?;
    assert!(matches!(
        limited
            .opened_presentation_with_limits(limits)?
            .plan_slide_removal(0_usize),
        Err(Error::Limit {
            kind: crate::opened::LimitKind::PatchBytes,
            ..
        })
    ));

    let mut stale = opened_plain_slides_package(2)?;
    let unrelated = PackURI::new("/ppt/media/removal-stale.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut stale.opc).try_add_part(Box::new(BlobPart::new(
        unrelated.clone(),
        "application/octet-stream".into(),
        vec![1, 2, 3],
    )))?;
    let plan = stale.opened_presentation()?.plan_slide_removal(0_usize)?;
    std::sync::Arc::make_mut(&mut stale.opc)
        .get_part_mut(&unrelated)?
        .set_blob(vec![3, 2, 1]);
    let before_apply = part_states(&stale);
    assert!(matches!(
        stale.apply_slide_removal_plan(&plan),
        Err(Error::PatchConflict)
    ));
    assert_eq!(part_states(&stale), before_apply);

    let mut inbound_stale = opened_plain_slides_package(2)?;
    let snapshot = inbound_stale.opened_presentation()?;
    let selected = snapshot.slides()[0].part_name().clone();
    let durable = crate::slide_removal::Patch::from_bytes(
        &snapshot.plan_slide_removal(0_usize)?.patch().to_bytes()?,
        Limits::default(),
    )?;
    let new_owner = PackURI::new("/ppt/customXml/late-owner.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut inbound_stale.opc).try_add_part(Box::new(BlobPart::new(
        new_owner.clone(),
        "application/octet-stream".into(),
        b"late owner".to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut inbound_stale.opc)
        .get_part_mut(&new_owner)?
        .rels_mut()
        .try_add_relationship(
            "urn:producer:late-slide-owner".into(),
            selected.relative_ref(new_owner.base_uri()),
            "rIdLateSlide".into(),
            TargetMode::Internal,
        )?;
    let before_apply = part_states(&inbound_stale);
    assert!(matches!(
        inbound_stale.apply_slide_removal_patch(&durable),
        Err(Error::PatchConflict)
    ));
    assert_eq!(part_states(&inbound_stale), before_apply);
    assert!(inbound_stale.opc.contains_part(&selected));

    let template = opened_plain_slides_package(2)?;
    let template_snapshot = template.opened_presentation()?;
    let selected = template_snapshot.slides()[0].part_name().clone();
    let legitimate = template_snapshot.plan_slide_removal(0_usize)?;
    let encoded = legitimate.patch().to_bytes()?;
    let inner = Patch::from_bytes(&encoded[80..], Limits::default())?;
    let owner = PackURI::new("/ppt/customXml/forged-owner.bin").map_err(Error::Uri)?;
    let mut forged_target = opened_plain_slides_package(2)?;
    add_inbound_slide_owner(&mut forged_target, &selected, &owner)?;
    // The general patch now rejects surviving incoming owners too. Build the
    // malicious target directly so the wrapper's forged-revision defense is
    // still tested independently of that strengthened publication guard.
    let before_generic = part_states(&forged_target);
    assert!(forged_target.apply(&inner).is_err());
    assert_eq!(part_states(&forged_target), before_generic);
    let mut forged_target = template.apply(&inner)?.into_package();
    add_inbound_slide_owner(&mut forged_target, &selected, &owner)?;
    let target_revision = forged_target.opened_presentation()?.revision();
    let mut forged_source = opened_plain_slides_package(2)?;
    add_inbound_slide_owner(&mut forged_source, &selected, &owner)?;
    let source_revision = forged_source.opened_presentation()?.revision();
    let inner_bytes = inner.to_bytes()?;
    let mut forged_bytes = Vec::with_capacity(80 + inner_bytes.len());
    forged_bytes.extend_from_slice(crate::DurablePatchFormat::SlideRemovalV2.magic());
    forged_bytes.extend_from_slice(&source_revision);
    forged_bytes.extend_from_slice(&target_revision);
    forged_bytes.extend_from_slice(
        &u64::try_from(inner_bytes.len())
            .map_err(|_error| Error::Invalid("test patch length exceeds u64".into()))?
            .to_le_bytes(),
    );
    forged_bytes.extend_from_slice(&inner_bytes);
    let forged = crate::slide_removal::Patch::from_bytes(&forged_bytes, Limits::default())?;
    let before_apply = part_states(&forged_source);
    assert!(forged_source.apply_slide_removal_patch(&forged).is_err());
    assert_eq!(part_states(&forged_source), before_apply);
    assert!(forged_source.opc.contains_part(&selected));

    let mut corrupted_target = opened_plain_slides_package(2)?;
    let source_state = part_states(&corrupted_target);
    let mut encoded = corrupted_target
        .opened_presentation()?
        .plan_slide_removal(0_usize)?
        .patch()
        .to_bytes()?;
    encoded[8 + 32] ^= 0x80;
    let corrupted = crate::slide_removal::Patch::from_bytes(&encoded, Limits::default())?;
    assert!(
        corrupted_target
            .apply_slide_removal_patch(&corrupted)
            .is_err()
    );
    assert_eq!(part_states(&corrupted_target), source_state);
    encoded.push(0);
    assert!(crate::slide_removal::Patch::from_bytes(&encoded, Limits::default()).is_err());

    let mut patch_stale = opened_plain_slides_package(2)?;
    let patch = patch_stale
        .opened_presentation()?
        .plan_slide_removal(0_usize)?
        .patch()
        .clone();
    let presentation = patch_stale.opened_presentation()?.presentation_name.clone();
    let mut xml = patch_stale.opc.get_part(&presentation)?.blob().to_vec();
    xml.extend_from_slice(b" ");
    std::sync::Arc::make_mut(&mut patch_stale.opc)
        .get_part_mut(&presentation)?
        .set_blob(xml);
    let before_apply = part_states(&patch_stale);
    assert!(matches!(
        patch_stale.apply_slide_removal_patch(&patch),
        Err(Error::PatchConflict)
    ));
    assert_eq!(part_states(&patch_stale), before_apply);
    Ok(())
}

#[test]
fn composes_order_shape_and_notes_in_one_durable_inverse_commit() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let source_revision = source.revision();
    let before = part_states(&package);
    let mut edit = source.edit();
    assert!(edit.move_slide(0, litchi_core::Position::new(1))?);
    assert!(edit.set_shape_text(0_usize, 0_usize, "Edited <second> & title")?);
    assert!(edit.set_notes_text(0_usize, "Edited & second notes")?);
    let commit = edit.commit()?;
    assert_eq!(commit.patch().resource_count(), 3);
    let durable = commit.patch().to_bytes()?;
    let decoded = Patch::from_bytes(&durable, Limits::default())?;
    assert_eq!(&decoded, commit.patch());
    let inverse = decoded.inverse();
    let touched: Vec<_> = decoded
        .resources()
        .map(|name| name.as_str().to_owned())
        .collect();

    package = package.apply(&decoded)?.into_package();
    let published = package.opened_presentation()?;
    assert_eq!(published.slides()[0].name(), "Slide 257");
    let presentation = package.presentation()?;
    assert_eq!(
        presentation
            .slide(0)?
            .ok_or_else(|| Error::Invalid("published slide disappeared".into()))?
            .text()?,
        "Edited <second> & title\nSecond body"
    );
    let notes = package
        .notes()?
        .ok_or_else(|| Error::Invalid("published notes disappeared".into()))?;
    assert_eq!(
        notes.slides()[0]
            .text(crate::notes::Limits::DEFAULT)?
            .as_deref(),
        Some("Edited & second notes")
    );
    let after = part_states(&package);
    for (name, state) in &before {
        if !touched.contains(name) {
            assert_eq!(after.get(name), Some(state), "untouched part {name}");
        }
    }

    let bytes = package.to_bytes()?;
    let mut reopened = Package::from_bytes(&bytes)?;
    assert_eq!(reopened.opened_presentation()?.slides()[0].id(), 257);
    reopened = reopened.apply(&inverse)?.into_package();
    let restored = reopened.opened_presentation()?;
    assert_eq!(restored.revision(), source_revision);
    assert_eq!(part_states(&reopened), before);
    Ok(())
}

#[test]
fn shape_text_edits_preserve_both_copies_in_alternate_content() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let mut block = String::new();
    rewrite_slide_xml(&mut package, 0, |xml| {
        let start = xml.find("<p:sp>").unwrap();
        let end = start + xml[start..].find("</p:sp>").unwrap() + "</p:sp>".len();
        let choice = &xml[start..end];
        let fallback = choice.replace("First title", "Fallback title");
        block = format!(
            r#"<alt:AlternateContent xmlns:alt="http://schemas.openxmlformats.org/markup-compatibility/2006"><alt:Choice Requires="a">{choice}</alt:Choice><alt:Fallback>{fallback}</alt:Fallback></alt:AlternateContent>"#
        );
        xml.replacen(choice, &block, 1)
    })?;
    let reloaded = Package::from_reader(std::io::Cursor::new(package.to_bytes()?))?;
    let source = reloaded.opened_presentation()?;
    let mut edit = source.edit();
    let single = edit
        .set_shape_text(0_usize, 0_usize, "New title")
        .unwrap_err();
    let batch = edit
        .set_shape_texts(
            0_usize,
            &[
                ShapeTextReplacement::at(1, "Must roll back"),
                ShapeTextReplacement::at(0, "New title"),
            ],
        )
        .unwrap_err();
    for error in [single, batch] {
        assert!(
            matches!(error, Error::Refused(ref refusal) if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedContent && refusal.reason().contains("mc:AlternateContent")),
            "{error}"
        );
    }
    assert!(!edit.set_shape_text(0_usize, 1_usize, "First body")?);
    assert!(edit.set_shape_text(0_usize, 1_usize, "Neighbour")?);
    let published = reloaded.apply(edit.commit()?.patch())?.into_package();
    let part = published
        .opc
        .get_part(&PackURI::new("/ppt/slides/slide1.xml").map_err(Error::Uri)?)?;
    let xml = std::str::from_utf8(part.blob()).unwrap();
    assert!(xml.contains(&block));
    assert!(xml.contains(">Neighbour<"));
    Ok(())
}

#[test]
fn atomic_shape_text_batch_composes_in_one_opened_transaction() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert_eq!(
        edit.set_shape_texts(
            0_usize,
            &[
                ShapeTextReplacement::at(1, "Batch body & <changed>"),
                ShapeTextReplacement::at(0, "Batch title"),
            ],
        )?,
        2
    );
    let commit = edit.commit()?;
    package = package.apply(commit.patch())?.into_package();
    let slide = package
        .presentation()?
        .slide(0)?
        .ok_or_else(|| Error::Invalid("batch slide disappeared".into()))?;
    let scene = slide.shapes()?;
    assert_eq!(scene.at(0)?.common().text(), Some("Batch title"));
    assert_eq!(scene.at(1)?.common().text(), Some("Batch body & <changed>"));
    Ok(())
}

#[test]
fn disjoint_patches_join_and_same_part_edits_conflict() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;

    let mut shape = source.edit();
    shape.set_shape_text(0_usize, 0_usize, "Joined shape")?;
    let shape_patch = shape.commit()?.into_patch();

    let mut notes = source.edit();
    notes.set_notes_text(1_usize, "Joined notes")?;
    let notes_patch = notes.commit()?.into_patch();
    assert!(!shape_patch.conflicts_with(&notes_patch));
    let joined = shape_patch.join(&notes_patch)?;
    assert_eq!(joined.resource_count(), 2);
    package = package.apply(&joined)?.into_package();
    assert!(
        package
            .presentation()?
            .slide(0)?
            .is_some_and(|slide| { slide.text().is_ok_and(|text| text.contains("Joined shape")) })
    );

    let mut competing = source.edit();
    competing.set_shape_text(0_usize, 1_usize, "Competing shape")?;
    let competing = competing.commit()?.into_patch();
    assert!(shape_patch.conflicts_with(&competing));
    assert!(shape_patch.join(&competing).is_err());
    Ok(())
}

#[test]
fn stale_and_unsupported_raw_xml_fail_before_publication() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    edit.set_shape_text(0_usize, 0_usize, "Stale target")?;
    let patch = edit.commit()?.into_patch();
    let slide_name = patch
        .resources()
        .find(|name| name.as_str().contains("/slides/"))
        .cloned()
        .ok_or_else(|| Error::Invalid("shape patch has no slide resource".into()))?;
    let mut changed = package.opc.get_part(&slide_name)?.blob().to_vec();
    changed.extend_from_slice(b" ");
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide_name)?
        .set_blob(changed.clone());
    assert!(package.apply(&patch).is_err());
    assert_eq!(package.opc.get_part(&slide_name)?.blob(), changed);

    let mut package = opened_two_slide_package()?;
    let main = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let xml = std::str::from_utf8(package.opc.get_part(&main)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen("</p:sldIdLst>", "<p:ext/></p:sldIdLst>", 1)
        .into_bytes();
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&main)?
        .set_blob(xml.clone());
    assert!(matches!(
        package.opened_presentation(),
        Err(Error::Invalid(detail))
            if detail == "presentation slide-ID list contains a non-slide child"
    ));
    assert_eq!(package.opc.get_part(&main)?.blob(), xml);

    let mut package = opened_two_slide_package()?;
    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let xml = std::str::from_utf8(package.opc.get_part(&slide)?.blob())
        .map_err(|error| Error::Xml(error.to_string()))?
        .replacen(
            "<a:t>First title</a:t>",
            "<a:t><x:v xmlns:x=\"urn:hostile\"/></a:t>",
            1,
        )
        .into_bytes();
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .set_blob(xml);
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(0_usize, 0_usize, "rejected").is_err());
    assert!(!edit.clone().commit()?.diagnostics().changed());
    Ok(())
}

#[test]
fn durable_decoder_and_history_enforce_finite_bounds() -> Result<()> {
    let package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    edit.set_shape_text(0_usize, 0_usize, "History")?;
    let patch = edit.commit()?.into_patch();
    let mut trailing = patch.to_bytes()?;
    trailing.push(0);
    assert!(Patch::from_bytes(&trailing, Limits::default()).is_err());
    let tiny = Limits::new(1, 16, 1, 1, 1, 1)
        .ok_or_else(|| Error::Invalid("test limits are invalid".into()))?;
    assert!(Patch::from_bytes(&patch.to_bytes()?, tiny).is_err());

    let history_limits = Limits::new(
        4_096,
        128 * 1024 * 1024,
        8 * 1024 * 1024,
        2,
        256 * 1024 * 1024,
        64 * 1024 * 1024,
    )
    .ok_or_else(|| Error::Invalid("test history limits are invalid".into()))?;
    let mut history = History::new(history_limits);
    history.push(patch.clone())?;
    history.push(patch.clone())?;
    history.push(patch.clone())?;
    assert_eq!(history.len(), 2);
    assert!(history.encoded_bytes() > 0);
    assert_eq!(history.pop_inverse(), Some(patch.inverse()));
    assert_eq!(history.len(), 1);
    Ok(())
}

#[test]
fn real_powerpoint_fixture_round_trips_an_exact_no_op() -> Result<()> {
    let bytes = std::fs::read("../../test-data/ooxml/pptx/shapes.pptx")?;
    let mut package = Package::from_bytes(&bytes)?;
    let source = package.opened_presentation()?;
    assert!(source.slides().len() >= 2);
    let original_first = source.slides()[0].id();
    let slide = package
        .presentation()?
        .slide(0)?
        .ok_or_else(|| Error::Invalid("fixture slide disappeared".into()))?;
    let (shape_position, original_text) = slide
        .shapes()?
        .iter()
        .enumerate()
        .find_map(|(position, shape)| {
            shape
                .common()
                .text()
                .map(|text| (position, text.to_owned()))
        })
        .ok_or_else(|| Error::Invalid("fixture slide has no text shape".into()))?;
    let mut edit = source.edit();
    assert!(!edit.move_slide(0, litchi_core::Position::new(0))?);
    assert!(!edit.set_shape_text(0_usize, shape_position, &original_text)?);
    let patch = Patch::from_bytes(&edit.commit()?.into_patch().to_bytes()?, Limits::default())?;
    assert!(patch.is_noop());
    package = package.apply(&patch)?.into_package();
    let saved = package.to_bytes()?;
    let reopened = Package::from_bytes(&saved)?;
    assert_eq!(
        reopened.opened_presentation()?.slides()[0].id(),
        original_first
    );
    Ok(())
}

#[test]
fn one_opened_transaction_spans_complex_ordinary_domains_and_full_reopen() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let before = part_states(&package);
    let mut styles = package
        .styles()?
        .ok_or_else(|| Error::Invalid("authored package has no table styles".into()))?;
    let default_style = styles.default();
    styles.add(crate::table::style::Def::new(
        default_style,
        "Opened transaction style",
    )?)?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    edit.move_slide(0, litchi_core::Position::new(1))?;
    edit.set_shape_text(0_usize, 0_usize, "Complex transaction title")?;
    edit.set_notes_text(0_usize, "Complex transaction notes")?;
    assert!(edit.put_table_styles(styles)?);
    edit.add_table(
        0_usize,
        &[
            vec!["Quarter".into(), "Revenue".into()],
            vec!["Q1".into(), "10".into()],
        ],
        (100, 100, 2_000_000, 1_000_000),
    )?;

    let chart = authored_chart("Quarterly chart", &["Q1", "Q2"], vec![10.0, 12.0]);
    edit.add_chart(0_usize, &chart, "Chart 1", (100, 200, 3_000_000, 2_000_000))?;

    let media = crate::media_parts::List {
        pictures: vec![crate::media_parts::Picture {
            shape_id: 40,
            name: "clip.mp4".into(),
            kind: crate::media_parts::Kind::Video,
            relationship_id: "rIdOpenedVideo".into(),
            resource: Some(crate::media_parts::Resource::new(
                "/ppt/media/opened-video.mp4",
                "video/mp4",
                vec![0, 1, 2, 3, 4],
            )),
            poster: Some(crate::media_parts::Poster {
                relationship_id: "rIdOpenedPoster".into(),
                resource: Some(crate::media_parts::Resource::new(
                    "/ppt/media/opened-poster.png",
                    "image/png",
                    vec![137, 80, 78, 71],
                )),
            }),
            transform: Some(crate::media_parts::Transform::emu(10, 20, 300, 400)?),
            office_extension: None,
        }],
    };
    edit.store_media(
        1_usize,
        &media,
        crate::media_parts::Conformance::Transitional,
    )?;

    let master = edit.add_slide_master()?;
    edit.add_slide_layout(
        &master.part_name,
        crate::master_layout::SlideLayoutKind::Blank,
        "Opened Blank",
        &[],
    )?;
    edit.add_comment_author(
        crate::comments::Author::new(7, "Opened Author", "OA"),
        crate::comments::Conformance::Transitional,
    )?;
    edit.add_comment(
        0_usize,
        crate::comments::Comment::new(7, "Opened comment", 10, 20),
        crate::comments::Conformance::Transitional,
    )?;

    let commit = edit.commit()?;
    assert!(commit.patch().resource_count() >= 10);
    let durable = Patch::from_bytes(&commit.patch().to_bytes()?, Limits::default())?;
    let inverse = durable.inverse();
    package = package.apply(&durable)?.into_package();
    let bytes = package.to_bytes()?;
    let mut reopened = Package::from_bytes(&bytes)?;

    let opened = reopened.opened_presentation()?;
    let chart_slide = reopened.opc.get_part(opened.slides()[0].part_name())?;
    assert_eq!(crate::chart::related(&reopened.opc, chart_slide)?.len(), 1);
    assert!(
        chart_slide
            .blob()
            .windows(b"<a:tbl>".len())
            .any(|window| window == b"<a:tbl>")
    );
    assert_eq!(
        crate::media_parts::load(&reopened.opc, opened.slides()[1].part_name())?
            .pictures
            .len(),
        1
    );
    assert_eq!(
        crate::comments::load_presentation_comments(&reopened.opc)?
            .ok_or_else(|| Error::Invalid("comments disappeared".into()))?
            .slides[0]
            .comments[0]
            .text,
        "Opened comment"
    );
    assert!(
        reopened
            .styles()?
            .is_some_and(|catalog| catalog.named("Opened transaction style").count() == 1)
    );
    crate::master_layout::validate_master_layout_graph(&reopened.opc)?;

    reopened = reopened.apply(&inverse)?.into_package();
    assert_eq!(part_states(&reopened), before);
    Ok(())
}

#[test]
fn three_way_plan_is_immutable_and_history_supports_redo() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let base = package.opened_presentation()?;
    let mut left = base.edit();
    left.set_shape_text(0_usize, 0_usize, "Left title")?;
    left.set_notes_text(1_usize, "Merged notes")?;
    let left = left.commit()?.into_patch();
    let mut right = base.edit();
    right.set_shape_text(0_usize, 0_usize, "Right title")?;
    let right = right.commit()?.into_patch();

    let plan = Patch::three_way(&base, &left, &right)?;
    assert_eq!(plan.unresolved_count(), 1);
    assert_eq!(
        plan.unresolved_count(),
        1,
        "the original plan remains immutable"
    );
    let selected = plan.resolve(0, Resolution::Right)?;
    assert_eq!(plan.unresolved_count(), 1);
    let merged = selected.finish()?;
    package = package.apply(&merged)?.into_package();
    assert!(
        package
            .presentation()?
            .slide(0)?
            .is_some_and(|slide| slide.text().is_ok_and(|text| text.contains("Right title")))
    );
    assert_eq!(
        package
            .notes()?
            .ok_or_else(|| Error::Invalid("notes disappeared".into()))?
            .slides()[1]
            .text(crate::notes::Limits::DEFAULT)?
            .as_deref(),
        Some("Merged notes")
    );

    let mut history = History::new(Limits::default());
    history.push(merged.clone())?;
    let undo = history
        .pop_undo()
        .ok_or_else(|| Error::Invalid("undo disappeared".into()))?;
    assert_eq!(history.redo_len(), 1);
    package = package.apply(&undo)?.into_package();
    let redo = history
        .pop_redo()
        .ok_or_else(|| Error::Invalid("redo disappeared".into()))?;
    package = package.apply(&redo)?.into_package();
    assert!(
        package.presentation()?.slides()?[0]
            .text()?
            .contains("Right title")
    );
    assert_eq!(history.redo_len(), 0);
    Ok(())
}

#[test]
fn slide_removal_and_dependency_transfer_are_durable_and_reversible() -> Result<()> {
    let source_bytes = std::fs::read("../../test-data/ooxml/pptx/line-chart.pptx")?;
    let source_package = Package::from_bytes(&source_bytes)?;
    let source_root = source_package.opened_presentation()?;
    let source_slide = source_root.slides()[0].part_name().clone();
    let relationship_id = source_package
        .opc
        .get_part(&source_slide)?
        .rels()
        .iter()
        .find(|relationship| {
            crate::parts::is_relationship_type(
                relationship.reltype(),
                litchi_opc::constants::relationship_type::CHART,
                "chart",
            )
        })
        .map(|relationship| relationship.r_id().to_owned())
        .ok_or_else(|| Error::Invalid("real chart fixture has no chart relationship".into()))?;

    let mut destination = opened_plain_slides_package(2)?;
    let destination_before = part_states(&destination);
    let destination_root = destination.opened_presentation()?;
    let mut transfer = destination_root.edit();
    let copied_relationship = transfer.transfer_relationship_closure(
        &source_root,
        &source_slide,
        &relationship_id,
        0_usize,
    )?;
    assert!(!copied_relationship.is_empty());
    let transfer_patch = transfer.commit()?.into_patch();
    destination = destination.apply(&transfer_patch)?.into_package();
    let opened = destination.opened_presentation()?;
    let slide = destination.opc.get_part(opened.slides()[0].part_name())?;
    let related = crate::chart::related(&destination.opc, slide)?;
    assert_eq!(related.len(), 1);
    let copied_chart = related[0].part();
    assert!(!copied_chart.rels().is_empty());
    for relationship in copied_chart
        .rels()
        .iter()
        .filter(|relationship| !relationship.is_external())
    {
        assert!(
            destination
                .opc
                .contains_part(&relationship.target_partname()?)
        );
    }
    destination = destination.apply(&transfer_patch.inverse())?.into_package();
    assert_eq!(part_states(&destination), destination_before);

    let mut removal = destination.opened_presentation()?.edit();
    let removed = removal.remove_slide(1_usize)?;
    let removed_part = removed.part_name().clone();
    let removal_patch = removal.commit()?.into_patch();
    destination = destination.apply(&removal_patch)?.into_package();
    assert_eq!(destination.opened_presentation()?.slides().len(), 1);
    assert!(!destination.opc.contains_part(&removed_part));
    destination = destination.apply(&removal_patch.inverse())?.into_package();
    assert_eq!(part_states(&destination), destination_before);
    Ok(())
}

#[test]
fn real_complex_chart_deck_survives_transaction_and_full_reopen() -> Result<()> {
    let bytes = std::fs::read("../../test-data/ooxml/pptx/line-chart.pptx")?;
    let mut package = Package::from_bytes(&bytes)?;
    let before = part_states(&package);
    let source = package.opened_presentation()?;
    let first_slide = source
        .slides()
        .first()
        .ok_or_else(|| Error::Invalid("real chart fixture has no slide".into()))?
        .part_name()
        .clone();
    assert!(!crate::chart::related(&package.opc, package.opc.get_part(&first_slide)?)?.is_empty());

    let mut edit = source.edit();
    edit.add_table(
        0_usize,
        &[
            vec!["Series".into(), "Value".into()],
            vec!["Preserved chart".into(), "42".into()],
        ],
        (100, 100, 2_000_000, 800_000),
    )?;
    edit.add_comment_author(
        crate::comments::Author::new(91, "Fixture Author", "FA"),
        crate::comments::Conformance::Transitional,
    )?;
    edit.add_comment(
        0_usize,
        crate::comments::Comment::new(91, "Fixture transaction", 50, 50),
        crate::comments::Conformance::Transitional,
    )?;
    let patch = edit.commit()?.into_patch();
    let inverse = patch.inverse();
    package = package.apply(&patch)?.into_package();
    let saved = package.to_bytes()?;
    let mut reopened = Package::from_bytes(&saved)?;
    let reopened_root = reopened.opened_presentation()?;
    let reopened_slide = reopened
        .opc
        .get_part(reopened_root.slides()[0].part_name())?;
    assert!(!crate::chart::related(&reopened.opc, reopened_slide)?.is_empty());
    assert!(
        crate::comments::load_presentation_comments(&reopened.opc)?
            .is_some_and(|comments| comments.slides[0].comments[0].text == "Fixture transaction")
    );
    reopened = reopened.apply(&inverse)?.into_package();
    assert_eq!(part_states(&reopened), before);
    Ok(())
}

fn modern_author(id: &str, name: &str) -> crate::modern_comments::Author {
    crate::modern_comments::Author {
        id: id.into(),
        name: name.into(),
        initials: Some("OA".into()),
        user_id: "opened@example.com".into(),
        provider_id: String::new(),
        namespace_declarations: Vec::new(),
        extension_xml: None,
    }
}

fn modern_comment(id: &str, author_id: &str, title: &str) -> crate::modern_comments::Comment {
    crate::modern_comments::Comment {
        id: id.into(),
        author_id: author_id.into(),
        status: Some(crate::modern_comments::Status::Active),
        created: "2026-08-10T10:00:00Z".into(),
        start_date: None,
        due_date: None,
        assigned_to: None,
        complete: None,
        title: Some(title.into()),
        namespace_declarations: Vec::new(),
        anchors: Vec::new(),
        position: Some(crate::modern_comments::Position { x: 10, y: 20 }),
        reply_list_namespace_declarations: Vec::new(),
        replies: Vec::new(),
        reply_list_present: false,
        text_body_xml: None,
        extension_xml: None,
    }
}

fn modern_reply(id: &str, author_id: &str) -> crate::modern_comments::Reply {
    crate::modern_comments::Reply {
        id: id.into(),
        author_id: author_id.into(),
        status: Some(crate::modern_comments::Status::Active),
        created: "2026-08-10T10:01:00Z".into(),
        namespace_declarations: Vec::new(),
        text_body_xml: None,
        extension_xml: None,
    }
}

#[test]
fn general_shapes_picture_parts_and_modern_extensions_are_atomic_and_reversible() -> Result<()> {
    const AUTHOR: &str = "{CD37207E-7903-4ED4-8AE8-017538D2DF7E}";
    const COMMENT: &str = "{62A8A96D-E5A8-4BFC-B993-A6EAE3907CAD}";
    const REPLY: &str = "{BCA5ED0E-707B-4D89-8B89-62D96F48E871}";
    let mut package = opened_two_slide_package()?;
    let before = part_states(&package);
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    let text_id = edit.add_text_box(
        0_usize,
        "Opened text <safe> & compact",
        (100, 200, 2_000_000, 500_000),
    )?;
    let rectangle_id =
        edit.add_rectangle(0_usize, (100, 800_000, 800_000, 500_000), Some("12ABEF"))?;
    let ellipse_id = edit.add_ellipse(0_usize, (1_000_000, 800_000, 800_000, 500_000), None)?;
    let picture_id = edit.add_picture(
        0_usize,
        "Opened picture",
        &crate::media_parts::Resource::new(
            "/ppt/media/opened-picture.png",
            "image/png",
            vec![137, 80, 78, 71, 13, 10, 26, 10],
        ),
        (2_000_000, 800_000, 800_000, 500_000),
    )?;
    edit.add_modern_comment_author(modern_author(AUTHOR, "Opened Author"))
        .map_err(|error| Error::Invalid(format!("add modern author: {error}")))?;
    assert!(
        edit.replace_modern_comment_author(AUTHOR, modern_author(AUTHOR, "Opened Author Updated"))?
    );
    assert_eq!(
        edit.reorder_modern_comment_authors(&[AUTHOR.to_owned()])?
            .len(),
        1
    );
    edit.add_modern_comment(1_usize, modern_comment(COMMENT, AUTHOR, "Opened task"))
        .map_err(|error| Error::Invalid(format!("add modern comment: {error}")))?;
    assert!(edit.replace_modern_comment(
        1_usize,
        COMMENT,
        modern_comment(COMMENT, AUTHOR, "Opened task updated")
    )?);
    assert_eq!(
        edit.reorder_modern_comments(1_usize, &[COMMENT.to_owned()])?
            .len(),
        1
    );
    assert!(
        edit.add_modern_comment_reply(1_usize, COMMENT, modern_reply(REPLY, AUTHOR))
            .map_err(|error| Error::Invalid(format!("add modern reply: {error}")))?
    );
    let mut replacement_reply = modern_reply(REPLY, AUTHOR);
    replacement_reply.status = Some(crate::modern_comments::Status::Resolved);
    assert!(edit.replace_modern_comment_reply(1_usize, COMMENT, REPLY, replacement_reply)?);
    assert!(
        edit.update_modern_comment_extensions(1_usize, COMMENT, |extensions| {
            extensions
                .replace_reactions(
                    Some("{E1E2D3D4-C5C6-47A8-99AA-BBCCDDEEFF00}"),
                    Some(crate::modern_comments::semantic::reactions::List::default()),
                )
                .expect("test reaction extension is valid");
        })
        .map_err(|error| Error::Invalid(format!("update comment extensions: {error}")))?
    );
    assert!(
        edit.update_modern_comment_reply_extensions(1_usize, COMMENT, REPLY, |extensions| {
            extensions
                .replace_reactions(
                    Some("{10203040-5060-4780-90A0-B0C0D0E0F000}"),
                    Some(crate::modern_comments::semantic::reactions::List::default()),
                )
                .expect("test reply extension is valid");
        })
        .map_err(|error| Error::Invalid(format!("update reply extensions: {error}")))?
    );

    let patch = Patch::from_bytes(
        &edit
            .commit()
            .map_err(|error| Error::Invalid(format!("commit modern extensions: {error}")))?
            .into_patch()
            .to_bytes()?,
        Limits::default(),
    )?;
    assert!(patch.resource_count() >= 5);
    package = package
        .apply(&patch)
        .map_err(|error| Error::Invalid(format!("apply modern patch: {error}")))?
        .into_package();
    let bytes = package
        .to_bytes()
        .map_err(|error| Error::Invalid(format!("write modern package: {error}")))?;
    let mut reopened = Package::from_bytes(&bytes)
        .map_err(|error| Error::Invalid(format!("reopen modern package: {error}")))?;
    let opened = reopened.opened_presentation()?;
    let slide = reopened.opc.get_part(opened.slides()[0].part_name())?;
    let scene = crate::shape::Scene::read(slide.blob(), crate::shape::Limits::DEFAULT)?;
    for id in [text_id, rectangle_id, ellipse_id, picture_id] {
        assert!(scene.iter().any(|shape| shape.id() == Some(id)));
    }
    assert!(scene.iter().any(|shape| {
        matches!(shape, crate::shape::Shape::Picture(_)) && shape.id() == Some(picture_id)
    }));
    let image = slide
        .rels()
        .iter()
        .find(|relationship| {
            crate::parts::is_relationship_type(
                relationship.reltype(),
                litchi_opc::constants::relationship_type::IMAGE,
                "image",
            )
        })
        .ok_or_else(|| Error::Invalid("opened picture relationship disappeared".into()))?;
    assert_eq!(
        reopened.opc.get_part(&image.target_partname()?)?.blob()[..4],
        [137, 80, 78, 71]
    );
    let graph = crate::modern_comments::load_modern_comment_graph(&reopened.opc)
        .map_err(|error| Error::Invalid(format!("reload modern graph: {error}")))?;
    assert_eq!(
        graph
            .authors
            .as_ref()
            .map(|part| part.authors.authors.len()),
        Some(1)
    );
    let comment = &graph.comments[0].comments.comments[0];
    assert_eq!(comment.replies.len(), 1);
    assert!(comment.reactions()?.is_some());
    assert!(comment.replies[0].reactions()?.is_some());

    let mut history = History::new(Limits::default());
    history.push(patch.clone())?;
    let undo = history
        .pop_undo()
        .ok_or_else(|| Error::Invalid("shape/comment undo disappeared".into()))?;
    reopened = reopened.apply(&undo)?.into_package();
    assert_eq!(part_states(&reopened), before);
    let redo = history
        .pop_redo()
        .ok_or_else(|| Error::Invalid("shape/comment redo disappeared".into()))?;
    reopened = reopened.apply(&redo)?.into_package();
    assert!(
        crate::modern_comments::load_modern_comment_graph(&reopened.opc)?
            .authors
            .is_some()
    );
    let with_modern_graph = part_states(&reopened);
    let mut cleanup = reopened.opened_presentation()?.edit();
    assert!(cleanup.remove_modern_comment_reply(1_usize, COMMENT, REPLY)?);
    assert!(cleanup.remove_modern_comment(1_usize, COMMENT)?);
    assert!(cleanup.remove_modern_comment_author(AUTHOR)?);
    let cleanup = cleanup.commit()?.into_patch();
    reopened = reopened.apply(&cleanup)?.into_package();
    let empty_graph = crate::modern_comments::load_modern_comment_graph(&reopened.opc)?;
    assert!(empty_graph.authors.is_none());
    assert!(empty_graph.comments.is_empty());
    reopened = reopened.apply(&cleanup.inverse())?.into_package();
    assert_eq!(part_states(&reopened), with_modern_graph);
    Ok(())
}

#[test]
fn shape_transfer_reserves_the_destination_tree_identity() -> Result<()> {
    let source = opened_plain_slide_package()?.opened_presentation()?;
    let mut destination = opened_plain_slide_package()?;
    rewrite_slide_xml(&mut destination, 0, |xml| {
        xml.replacen(r#"<p:cNvPr id="1""#, r#"<p:cNvPr id="50""#, 1)
    })?;
    let snapshot = destination.opened_presentation()?;
    let mut transfer = snapshot.edit();
    assert_eq!(
        transfer.transfer_shape(&source, 0usize, 0usize, 0usize)?,
        51
    );
    Ok(())
}

#[test]
fn picture_shape_transfer_copies_relationship_closure_and_remaps_identity() -> Result<()> {
    let mut source_package = opened_two_slide_package()?;
    let source_root = source_package.opened_presentation()?;
    let mut source_edit = source_root.edit();
    let picture_id = source_edit.add_picture(
        0_usize,
        "Transfer picture",
        &crate::media_parts::Resource::new(
            "/ppt/media/transfer-picture.png",
            "image/png",
            vec![137, 80, 78, 71, 1, 2, 3, 4],
        ),
        (100, 100, 900_000, 600_000),
    )?;
    let source_patch = source_edit.commit()?.into_patch();
    source_package = source_package.apply(&source_patch)?.into_package();
    let source_bytes = source_package.to_bytes()?;
    let source_package = Package::from_bytes(&source_bytes)?;
    let source_root = source_package.opened_presentation()?;
    let source_slide = source_package
        .opc
        .get_part(source_root.slides()[0].part_name())?;
    let source_position =
        crate::shape::Scene::read(source_slide.blob(), crate::shape::Limits::DEFAULT)?
            .iter()
            .position(|shape| shape.id() == Some(picture_id))
            .ok_or_else(|| Error::Invalid("source picture shape disappeared".into()))?;

    let mut destination = opened_two_slide_package()?;
    let before = part_states(&destination);
    let destination_root = destination.opened_presentation()?;
    let mut transfer = destination_root.edit();
    let transferred_id =
        transfer.transfer_shape(&source_root, 0_usize, source_position, 1_usize)?;
    let transfer_patch = transfer.commit()?.into_patch();
    destination = destination.apply(&transfer_patch)?.into_package();
    let bytes = destination.to_bytes()?;
    let mut reopened = Package::from_bytes(&bytes)?;
    let opened = reopened.opened_presentation()?;
    let slide = reopened.opc.get_part(opened.slides()[1].part_name())?;
    let transferred_scene = crate::shape::Scene::read(slide.blob(), crate::shape::Limits::DEFAULT)?;
    let transferred = transferred_scene
        .iter()
        .find(|shape| shape.id() == Some(transferred_id))
        .ok_or_else(|| Error::Invalid("transferred picture shape disappeared".into()))?;
    assert!(matches!(transferred, crate::shape::Shape::Picture(_)));
    assert!(transferred.name().is_some_and(|name| name.contains("Copy")));
    let transferred_name = transferred.name().unwrap_or("missing").to_owned();
    let image_target = slide
        .rels()
        .iter()
        .find(|relationship| {
            crate::parts::is_relationship_type(
                relationship.reltype(),
                litchi_opc::constants::relationship_type::IMAGE,
                "image",
            )
        })
        .ok_or_else(|| Error::Invalid("transferred image relationship disappeared".into()))?
        .target_partname()?;
    assert_eq!(
        reopened.opc.get_part(&image_target)?.blob()[..4],
        [137, 80, 78, 71]
    );

    let mut removal = reopened.opened_presentation()?.edit();
    assert!(removal.remove_shape(1_usize, transferred_name.as_str())?);
    let removal_patch = removal.commit()?.into_patch();
    reopened = reopened.apply(&removal_patch)?.into_package();
    assert!(!reopened.opc.contains_part(&image_target));
    reopened = reopened.apply(&removal_patch.inverse())?.into_package();
    reopened = reopened.apply(&transfer_patch.inverse())?.into_package();
    assert_eq!(part_states(&reopened), before);
    Ok(())
}

#[test]
fn grouped_connector_transfer_remaps_identity_closure_and_is_durable() -> Result<()> {
    let mut source_package = opened_two_slide_package()?;
    let authored_source = source_package.opened_presentation()?;
    let mut authored_shapes = authored_source.edit();
    let table_id = authored_shapes.add_table(
        0_usize,
        &[vec!["Transfer".into(), "Table".into()]],
        (0, 0, 1_000_000, 500_000),
    )?;
    let chart = authored_chart("Transfer chart", &["A"], vec![1.0]);
    let _chart_shape_id =
        authored_shapes.add_chart(0_usize, &chart, "Chart", (0, 0, 1_000_000, 1_000_000))?;
    let authored_patch = authored_shapes.commit()?.into_patch();
    source_package = source_package.apply(&authored_patch)?.into_package();
    add_group_connector_transfer_fixture(&mut source_package)?;
    let source_package = Package::from_bytes(&source_package.to_bytes()?)?;
    let source_root = source_package.opened_presentation()?;
    let source_slide = source_package
        .opc
        .get_part(source_root.slides()[0].part_name())?;
    let source_scene =
        crate::shape::Scene::read(source_slide.blob(), crate::shape::Limits::DEFAULT)?;
    let unknown_position = source_scene
        .iter()
        .position(|shape| matches!(shape, crate::shape::Shape::Unknown(_)))
        .ok_or_else(|| Error::Invalid("source unknown shape disappeared".into()))?;
    let free_connector_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("Free connector"))
        .ok_or_else(|| Error::Invalid("source free connector disappeared".into()))?;
    let external_connector_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("External connector"))
        .ok_or_else(|| Error::Invalid("source external connector disappeared".into()))?;
    let unresolved_connector_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("Unresolved connector"))
        .ok_or_else(|| Error::Invalid("source unresolved connector disappeared".into()))?;
    let content_position = source_scene
        .iter()
        .position(|shape| matches!(shape, crate::shape::Shape::Content(_)))
        .ok_or_else(|| Error::Invalid("source content-part shape disappeared".into()))?;
    let diagram_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("Dependency diagram"))
        .ok_or_else(|| Error::Invalid("source dependency diagram disappeared".into()))?;
    let frame_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("Opaque frame"))
        .ok_or_else(|| Error::Invalid("source opaque frame disappeared".into()))?;
    let ole_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("Inert OLE transfer"))
        .ok_or_else(|| Error::Invalid("source inert OLE shape disappeared".into()))?;
    let nested_position = source_scene
        .iter()
        .position(|shape| shape.name() == Some("Group picture"))
        .ok_or_else(|| Error::Invalid("source nested group picture disappeared".into()))?;
    let table_position = source_scene
        .iter()
        .position(|shape| shape.id() == Some(table_id))
        .ok_or_else(|| Error::Invalid("source table disappeared".into()))?;
    let chart_position = source_scene
        .iter()
        .position(|shape| matches!(shape, crate::shape::Shape::Chart(_)))
        .ok_or_else(|| Error::Invalid("source chart disappeared".into()))?;

    let mut destination = opened_two_slide_package()?;
    let before = part_states(&destination);
    let destination_root = destination.opened_presentation()?;
    let mut refusal = destination_root.edit();
    let refusal_error = refusal
        .transfer_shape(&source_root, 0_usize, unknown_position, 1_usize)
        .expect_err("unknown shape transfer must be refused");
    assert!(matches!(
        refusal_error,
        Error::Refused(refusal) if refusal.kind() == crate::ShapeTransferRefusal::UnknownExtensionShape.kind()
    ));
    assert!(!refusal.clone().commit()?.diagnostics().changed());
    let mut unresolved_refusal = destination_root.edit();
    let unresolved_error = unresolved_refusal
        .transfer_shape(
            &source_root,
            0_usize,
            unresolved_connector_position,
            1_usize,
        )
        .expect_err("unresolved connector endpoint transfer must be refused");
    assert!(matches!(
        unresolved_error,
        Error::Refused(refusal) if refusal.kind() == crate::ShapeTransferRefusal::UnresolvedConnectorEndpoint.kind()
    ));
    assert!(!unresolved_refusal.clone().commit()?.diagnostics().changed());
    let mut content_refusal = destination_root.edit();
    let content_error = content_refusal
        .transfer_shape(&source_root, 0_usize, content_position, 1_usize)
        .expect_err("content-part shape transfer must be classified");
    assert!(matches!(
        content_error,
        Error::Refused(refusal) if refusal.kind() == crate::ShapeTransferRefusal::ContentPart.kind()
    ));
    assert!(!content_refusal.clone().commit()?.diagnostics().changed());
    let mut frame_refusal = destination_root.edit();
    let frame_error = frame_refusal
        .transfer_shape(&source_root, 0_usize, frame_position, 1_usize)
        .expect_err("unclassified frame transfer must be classified");
    assert!(!format!("{frame_error} {frame_error:?}").contains("Opaque frame"));
    assert!(matches!(
        frame_error,
        Error::Refused(refusal) if refusal.kind() == crate::ShapeTransferRefusal::UnclassifiedGraphicFrame.kind()
    ));
    assert!(!frame_refusal.clone().commit()?.diagnostics().changed());
    let mut nested_refusal = destination_root.edit();
    let nested_error = nested_refusal
        .transfer_shape(&source_root, 0_usize, nested_position, 1_usize)
        .expect_err("nested shape transfer must identify its owner boundary");
    assert!(matches!(
        nested_error,
        Error::Refused(refusal) if refusal.kind() == crate::ShapeTransferRefusal::NestedShape.kind()
    ));
    assert!(!nested_refusal.clone().commit()?.diagnostics().changed());

    let mut transfer = destination_root.edit();
    let transferred_external_connector_id =
        transfer.transfer_shape(&source_root, 0_usize, external_connector_position, 1_usize)?;
    let transferred_free_connector_id =
        transfer.transfer_shape(&source_root, 0_usize, free_connector_position, 1_usize)?;
    let transferred_diagram_id =
        transfer.transfer_shape(&source_root, 0_usize, diagram_position, 1_usize)?;
    let transferred_ole_id =
        transfer.transfer_shape(&source_root, 0_usize, ole_position, 1_usize)?;
    let transferred_table_id =
        transfer.transfer_shape(&source_root, 0_usize, table_position, 1_usize)?;
    let transferred_chart_id =
        transfer.transfer_shape(&source_root, 0_usize, chart_position, 1_usize)?;
    let transfer_patch = transfer.commit()?.into_patch();
    let transfer_patch = Patch::from_bytes(&transfer_patch.to_bytes()?, Limits::default())?;
    let mut notes = destination_root.edit();
    notes.set_notes_text(0_usize, "Disjoint grouped-transfer note")?;
    let notes_patch = notes.commit()?.into_patch();
    assert!(!transfer_patch.conflicts_with(&notes_patch));
    let merged = Patch::three_way(&destination_root, &transfer_patch, &notes_patch)?.finish()?;
    let durable = Patch::from_bytes(&merged.to_bytes()?, Limits::default())?;
    destination = destination.apply(&durable)?.into_package();

    let mut reopened = Package::from_bytes(&destination.to_bytes()?)?;
    let opened = reopened.opened_presentation()?;
    let destination_slide = reopened.opc.get_part(opened.slides()[1].part_name())?;
    assert!(!destination_slide.blob().contains(&b'\n'));
    let scene = crate::shape::Scene::read(destination_slide.blob(), crate::shape::Limits::DEFAULT)?;
    let transferred_group = scene
        .roots()
        .find(|shape| {
            matches!(shape, crate::shape::Shape::Group(_))
                && shape
                    .name()
                    .is_some_and(|name| name.starts_with("Transfer group Copy "))
        })
        .ok_or_else(|| Error::Invalid("connector endpoint group closure disappeared".into()))?;
    let transferred_group_id = transferred_group
        .id()
        .ok_or_else(|| Error::Invalid("transferred group has no identity".into()))?;
    let external_connector = scene
        .roots()
        .find(|shape| shape.id() == Some(transferred_external_connector_id))
        .ok_or_else(|| Error::Invalid("transferred external connector disappeared".into()))?;
    assert!(matches!(
        external_connector,
        crate::shape::Shape::Connector(_)
    ));
    let free_connector = scene
        .roots()
        .find(|shape| shape.id() == Some(transferred_free_connector_id))
        .ok_or_else(|| Error::Invalid("transferred free connector disappeared".into()))?;
    assert!(matches!(free_connector, crate::shape::Shape::Connector(_)));
    assert!(
        free_connector
            .name()
            .is_some_and(|name| name.contains("Copy"))
    );
    let transferred_diagram = scene
        .roots()
        .find(|shape| shape.id() == Some(transferred_diagram_id))
        .ok_or_else(|| Error::Invalid("transferred diagram disappeared".into()))?;
    assert!(matches!(
        transferred_diagram,
        crate::shape::Shape::Diagram(_)
    ));
    let diagram_xml = std::str::from_utf8(transferred_diagram.xml()?)
        .map_err(|error| Error::Xml(error.to_string()))?;
    for old_relationship in [
        "rIdDiagramData",
        "rIdDiagramLayout",
        "rIdDiagramStyle",
        "rIdDiagramColors",
    ] {
        assert!(!diagram_xml.contains(old_relationship));
    }
    for attribute in ["rel:dm=", "rel:lo=", "rel:qs=", "rel:cs="] {
        assert!(diagram_xml.contains(attribute));
    }
    let transferred_ole = scene
        .roots()
        .find(|shape| shape.id() == Some(transferred_ole_id))
        .ok_or_else(|| Error::Invalid("transferred inert OLE shape disappeared".into()))?;
    assert!(matches!(transferred_ole, crate::shape::Shape::Ole(_)));
    let ole_xml = std::str::from_utf8(transferred_ole.xml()?)
        .map_err(|error| Error::Xml(error.to_string()))?;
    assert!(!ole_xml.contains("r:id=\"rIdOleTransfer\""));
    assert!(ole_xml.contains("x:provenance=\"rIdOleTransfer\""));
    assert!(scene.roots().any(|shape| {
        shape.id() == Some(transferred_table_id) && matches!(shape, crate::shape::Shape::Table(_))
    }));
    assert!(scene.roots().any(|shape| {
        shape.id() == Some(transferred_chart_id) && matches!(shape, crate::shape::Shape::Chart(_))
    }));
    let transferred = scene
        .iter()
        .find(|shape| shape.id() == Some(transferred_group_id))
        .ok_or_else(|| Error::Invalid("transferred group disappeared".into()))?;
    let crate::shape::Shape::Group(group) = transferred else {
        return Err(Error::Invalid(
            "transferred grouped shape changed kind".into(),
        ));
    };
    let children: Vec<_> = group.shapes().collect();
    assert_eq!(children.len(), 3);
    let picture = children
        .iter()
        .copied()
        .find(|shape| matches!(shape, crate::shape::Shape::Picture(_)))
        .ok_or_else(|| Error::Invalid("transferred group picture disappeared".into()))?;
    let target = children
        .iter()
        .copied()
        .find(|shape| matches!(shape, crate::shape::Shape::Auto(_)))
        .ok_or_else(|| Error::Invalid("transferred group target disappeared".into()))?;
    let connector = children
        .iter()
        .copied()
        .find(|shape| matches!(shape, crate::shape::Shape::Connector(_)))
        .ok_or_else(|| Error::Invalid("transferred group connector disappeared".into()))?;
    let picture_id = picture
        .id()
        .ok_or_else(|| Error::Invalid("transferred group picture has no identity".into()))?;
    let target_id = target
        .id()
        .ok_or_else(|| Error::Invalid("transferred group target has no identity".into()))?;
    let connector_id = connector
        .id()
        .ok_or_else(|| Error::Invalid("transferred group connector has no identity".into()))?;
    let transferred_ids = [transferred_group_id, picture_id, target_id, connector_id];
    assert_eq!(
        transferred_ids
            .into_iter()
            .collect::<std::collections::HashSet<_>>()
            .len(),
        4
    );
    assert!(transferred_ids.iter().all(|id| !(20..=23).contains(id)));
    let connector_xml =
        std::str::from_utf8(connector.xml()?).map_err(|error| Error::Xml(error.to_string()))?;
    assert!(connector_xml.contains(&format!("<a:stCxn id=\"{picture_id}\" idx=\"0\"/>")));
    assert!(connector_xml.contains(&format!("<a:endCxn id=\"{target_id}\" idx=\"0\"/>")));
    let external_connector_xml = std::str::from_utf8(external_connector.xml()?)
        .map_err(|error| Error::Xml(error.to_string()))?;
    assert!(external_connector_xml.contains(&format!(
        "<a:stCxn id=\"{transferred_group_id}\" idx=\"0\"/>"
    )));
    assert!(external_connector_xml.contains(&format!("<a:endCxn id=\"{target_id}\" idx=\"0\"/>")));
    assert!(picture.name().is_some_and(|name| name.contains("Copy")));
    assert!(connector.name().is_some_and(|name| name.contains("Copy")));

    let mut copied_image = None;
    for relationship in destination_slide.rels().iter() {
        if !crate::parts::is_relationship_type(
            relationship.reltype(),
            litchi_opc::constants::relationship_type::IMAGE,
            "image",
        ) {
            continue;
        }
        let target_name = relationship.target_partname()?;
        if reopened.opc.get_part(&target_name)?.blob() == [137, 80, 78, 71, 9, 8, 7, 6] {
            copied_image = Some(target_name);
            break;
        }
    }
    assert!(copied_image.is_some());
    let mut copied_diagram_types = std::collections::BTreeSet::new();
    for relationship in destination_slide.rels().iter() {
        if relationship.is_external() {
            continue;
        }
        let target_name = relationship.target_partname()?;
        let part = reopened.opc.get_part(&target_name)?;
        if part
            .content_type()
            .starts_with("application/vnd.openxmlformats-officedocument.drawingml.diagram")
        {
            copied_diagram_types.insert(part.content_type().to_owned());
        }
    }
    assert_eq!(
        copied_diagram_types,
        [
            litchi_opc::constants::content_type::DML_DIAGRAM_COLORS.to_owned(),
            litchi_opc::constants::content_type::DML_DIAGRAM_DATA.to_owned(),
            litchi_opc::constants::content_type::DML_DIAGRAM_LAYOUT.to_owned(),
            litchi_opc::constants::content_type::DML_DIAGRAM_STYLE.to_owned(),
        ]
        .into_iter()
        .collect()
    );
    let mut copied_ole = false;
    for relationship in destination_slide.rels().iter() {
        if relationship.is_external() {
            continue;
        }
        let target_name = relationship.target_partname()?;
        let part = reopened.opc.get_part(&target_name)?;
        if part.content_type() == litchi_opc::constants::content_type::OFC_OLE_OBJECT
            && part.blob() == [0xD0, 0xCF, 0x11, 0xE0, 1, 2, 3, 4]
        {
            copied_ole = true;
            break;
        }
    }
    assert!(copied_ole);
    assert_eq!(
        crate::chart::related(&reopened.opc, destination_slide)?.len(),
        1
    );
    assert_eq!(
        reopened
            .notes()?
            .ok_or_else(|| Error::Invalid("reopened notes disappeared".into()))?
            .slides()[0]
            .text(crate::notes::Limits::DEFAULT)?
            .as_deref(),
        Some("Disjoint grouped-transfer note")
    );

    let after = part_states(&reopened);
    let mut history = History::new(Limits::default());
    history.push(durable.clone())?;
    let undo = history
        .pop_undo()
        .ok_or_else(|| Error::Invalid("group transfer undo disappeared".into()))?;
    assert_eq!(undo, durable.inverse());
    reopened = reopened.apply(&undo)?.into_package();
    assert_eq!(part_states(&reopened), before);
    let redo = history
        .pop_redo()
        .ok_or_else(|| Error::Invalid("group transfer redo disappeared".into()))?;
    reopened = reopened.apply(&redo)?.into_package();
    assert_eq!(part_states(&reopened), after);
    Ok(())
}

#[test]
fn disjoint_new_shape_and_modern_comment_changes_merge_automatically() -> Result<()> {
    const AUTHOR: &str = "{0B2043D4-0908-4C42-8A79-51EA2CC309F7}";
    const COMMENT: &str = "{8F23E89D-A0D4-4AB0-AF88-6DEEA19D812A}";
    let mut package = opened_two_slide_package()?;
    let base = package.opened_presentation()?;
    let mut shape = base.edit();
    shape.add_rectangle(0_usize, (10, 10, 500_000, 500_000), Some("00AAFF"))?;
    let shape = shape.commit()?.into_patch();
    let mut modern = base.edit();
    modern.add_modern_comment_author(modern_author(AUTHOR, "Merge Author"))?;
    modern.add_modern_comment(1_usize, modern_comment(COMMENT, AUTHOR, "Merge comment"))?;
    let modern = modern.commit()?.into_patch();
    assert!(!shape.conflicts_with(&modern));
    let merged = Patch::three_way(&base, &shape, &modern)?.finish()?;
    package = package.apply(&merged)?.into_package();
    let reopened = Package::from_bytes(&package.to_bytes()?)?;
    assert!(
        crate::modern_comments::load_modern_comment_graph(&reopened.opc)?
            .authors
            .is_some()
    );
    assert!(
        crate::shape::Scene::read(
            reopened
                .opc
                .get_part(reopened.opened_presentation()?.slides()[0].part_name())?
                .blob(),
            crate::shape::Limits::DEFAULT
        )?
        .iter()
        .any(|shape| shape
            .name()
            .is_some_and(|name| name.starts_with("Rectangle ")))
    );
    Ok(())
}

fn attach_signature_graph(package: &mut Package) -> Result<PackURI> {
    let origin = PackURI::new("/_xmlsignatures/origin.sigs").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        origin.clone(),
        litchi_opc::constants::content_type::OPC_DIGITAL_SIGNATURE_ORIGIN.into(),
        b"origin".to_vec(),
    )))?;
    std::sync::Arc::make_mut(&mut package.opc)
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::DIGITAL_SIGNATURE_ORIGIN.into(),
            "_xmlsignatures/origin.sigs".into(),
            "rIdSignature".into(),
            TargetMode::Internal,
        )?;
    assert!(package.opc.is_signed());
    Ok(origin)
}

/// A changed commit invalidates every signature, so it refuses a signed
/// package instead of stripping it. After an explicit
/// `Package::unsign` the commit binds the unsigned package it publishes.
#[test]
fn changed_commit_refuses_a_signed_package_until_it_is_unsigned() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let origin = attach_signature_graph(&mut package)?;

    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(0_usize, 0_usize, "Signed edit")?);
    assert!(matches!(
        edit.commit(),
        Err(Error::Opc(
            litchi_opc::OpcError::SignedSourceRequiresExplicitPolicy
        ))
    ));
    assert!(package.opc.get_part(&origin).is_ok());
    assert!(package.opc.is_signed());

    package = package.unsign()?;
    assert!(package.opc.get_part(&origin).is_err());
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(0_usize, 0_usize, "Signed edit")?);
    let commit = edit.commit()?;
    let committed = commit.snapshot().revision();
    assert!(!commit.snapshot().package.is_signed());
    assert_eq!(
        committed,
        super::model::package_fingerprint(commit.snapshot().package.as_ref())?
    );
    assert_ne!(committed, source.revision());

    let published = commit.snapshot().clone();
    package = commit.into_package();
    assert!(!package.opc.is_signed());
    assert_eq!(published.revision(), committed);
    assert_eq!(
        published.revision(),
        super::model::package_fingerprint(&package.opc)?
    );
    Ok(())
}

#[test]
fn commit_revision_binds_the_staged_package_without_a_signature_graph() -> Result<()> {
    let package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(1_usize, 0_usize, "Plain edit")?);
    let commit = edit.commit()?;
    assert_eq!(
        commit.snapshot().revision(),
        super::model::package_fingerprint(commit.snapshot().package.as_ref())?
    );
    assert_ne!(commit.snapshot().revision(), source.revision());
    Ok(())
}

fn assert_snapshot_fields_match(
    published: &super::Snapshot,
    fresh: &super::Snapshot,
) -> Result<()> {
    assert_eq!(published.revision(), fresh.revision());
    assert_eq!(published.presentation_name, fresh.presentation_name);
    assert_eq!(published.slides(), fresh.slides());
    assert_eq!(published.limits, fresh.limits);
    assert_eq!(
        published.physical_source_provenance,
        fresh.physical_source_provenance
    );
    assert!(super::model::packages_equal(
        published.package.as_ref(),
        fresh.package.as_ref()
    ));
    for slide in fresh.slides() {
        assert_eq!(
            published
                .slide_name_index
                .resolve(published.slides(), slide.name())
                .map(|resolved| resolved.id())
                .ok(),
            fresh
                .slide_name_index
                .resolve(fresh.slides(), slide.name())
                .map(|resolved| resolved.id())
                .ok()
        );
    }
    Ok(())
}

#[test]
fn published_commit_snapshot_equals_a_fresh_capture() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(0_usize, 0_usize, "Published text")?);
    edit.move_slide(0, litchi_core::Position::new(1))?;
    edit.set_notes_text(0_usize, "Published notes")?;
    let commit = edit.commit()?;
    let committed = commit.snapshot().revision();
    let published = commit.snapshot().clone();
    package = commit.into_package();
    let fresh = package.opened_presentation()?;
    assert_eq!(published.revision(), committed);
    assert_snapshot_fields_match(&published, &fresh)?;

    // An exact no-op commit publishes the source snapshot through the same
    // route and must still agree with a fresh capture.
    let unchanged = package.opened_presentation()?;
    let noop = unchanged.edit().commit()?;
    assert!(!noop.diagnostics().changed());
    let published = noop.snapshot().clone();
    package = noop.into_package();
    let fresh = package.opened_presentation()?;
    assert_snapshot_fields_match(&published, &fresh)?;
    Ok(())
}

#[test]
fn committed_package_is_independent_of_later_source_drift() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(0_usize, 0_usize, "Drift target")?);
    let commit = edit.commit()?;
    let committed = commit.snapshot().revision();

    // A resource the patch never names moves between commit and publication.
    let drifted = PackURI::new("/docProps/drift.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(BlobPart::new(
        drifted.clone(),
        "application/octet-stream".into(),
        b"drift".to_vec(),
    )))?;

    assert!(package.opc.get_part(&drifted).is_ok());
    let published = commit.snapshot().clone();
    let package = commit.into_package();
    assert_eq!(published.revision(), committed);
    assert_eq!(
        published.revision(),
        super::model::package_fingerprint(&package.opc)?
    );
    assert!(published.package.get_part(&drifted).is_err());
    let fresh = package.opened_presentation()?;
    assert_snapshot_fields_match(&published, &fresh)?;
    Ok(())
}

#[test]
fn stale_write_set_still_refuses_a_committed_publication() -> Result<()> {
    let mut package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let mut edit = source.edit();
    assert!(edit.set_shape_text(0_usize, 0_usize, "Stale commit")?);
    let commit = edit.commit()?;
    let slide = commit
        .patch()
        .resources()
        .find(|name| name.as_str().contains("/slides/"))
        .cloned()
        .ok_or_else(|| Error::Invalid("shape patch has no slide resource".into()))?;
    let mut changed = package.opc.get_part(&slide)?.blob().to_vec();
    changed.extend_from_slice(b" ");
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&slide)?
        .set_blob(changed.clone());
    let before = super::model::package_fingerprint(&package.opc)?;

    assert!(package.apply(commit.patch()).is_err());
    assert_eq!(package.opc.get_part(&slide)?.blob(), changed);
    assert_eq!(super::model::package_fingerprint(&package.opc)?, before);
    Ok(())
}

#[test]
fn packages_equal_tracks_every_fingerprint_input() -> Result<()> {
    let package = opened_two_slide_package()?;
    let base = (*package.opc).clone();
    assert!(super::model::packages_equal(&package.opc, &base));
    assert_eq!(
        super::model::package_fingerprint(&package.opc)?,
        super::model::package_fingerprint(&base)?
    );

    let slide = package.opened_presentation()?.slides()[0]
        .part_name()
        .clone();
    let main = PackURI::new("/ppt/presentation.xml").map_err(Error::Uri)?;
    let added = PackURI::new("/docProps/extra.bin").map_err(Error::Uri)?;

    let mutations: Vec<(
        &str,
        fn(&mut litchi_opc::OpcPackage, &PackURI, &PackURI) -> Result<()>,
    )> = vec![
        ("payload", |opc, slide, _added| {
            let mut blob = opc.get_part(slide)?.blob().to_vec();
            blob.extend_from_slice(b" ");
            opc.get_part_mut(slide)?.set_blob(blob);
            Ok(())
        }),
        ("content type", |opc, slide, _added| {
            opc.get_part_mut(slide)?
                .set_content_type("application/octet-stream".into())?;
            Ok(())
        }),
        ("added part", |opc, _slide, added| {
            opc.try_add_part(Box::new(BlobPart::new(
                added.clone(),
                "application/octet-stream".into(),
                b"extra".to_vec(),
            )))?;
            Ok(())
        }),
        ("removed part", |opc, slide, _added| {
            assert!(opc.remove_part(slide));
            Ok(())
        }),
        ("part relationship", |opc, slide, _added| {
            opc.get_part_mut(slide)?.rels_mut().try_add_relationship(
                "urn:producer:probe".into(),
                "../media/probe.bin".into(),
                "rIdProbe".into(),
                TargetMode::Internal,
            )?;
            Ok(())
        }),
        ("root relationship", |opc, _slide, _added| {
            opc.rels_mut().try_add_relationship(
                "urn:producer:probe".into(),
                "docProps/probe.bin".into(),
                "rIdRootProbe".into(),
                TargetMode::Internal,
            )?;
            Ok(())
        }),
        ("external relationship", |opc, _slide, _added| {
            opc.rels_mut().try_add_relationship(
                "urn:producer:probe".into(),
                "https://example.invalid/probe".into(),
                "rIdExternalProbe".into(),
                TargetMode::External,
            )?;
            Ok(())
        }),
    ];

    for (label, mutate) in mutations {
        let mut mutated = base.clone();
        mutate(&mut mutated, &slide, &added)?;
        assert!(
            !super::model::packages_equal(&base, &mutated),
            "{label} escaped the complete-package comparison"
        );
        assert!(
            !super::model::packages_equal(&mutated, &base),
            "{label} escaped the reversed complete-package comparison"
        );
        assert_ne!(
            super::model::package_fingerprint(&base)?,
            super::model::package_fingerprint(&mutated)?,
            "{label} escaped the complete-package fingerprint"
        );
    }

    // A part rewritten to its own bytes is a different allocation with the same
    // content: the comparison must still accept it.
    let mut rewritten = base.clone();
    let blob = rewritten.get_part(&main)?.blob().to_vec();
    rewritten.get_part_mut(&main)?.set_blob(blob);
    assert!(super::model::packages_equal(&base, &rewritten));
    assert_eq!(
        super::model::package_fingerprint(&base)?,
        super::model::package_fingerprint(&rewritten)?
    );
    Ok(())
}

#[test]
fn package_identity_ignores_opaque_member_insertion_order() -> Result<()> {
    let base = opened_plain_slide_package()?.to_bytes()?;
    let with_first = add_unknown_member(&base, "scratch-first.bin")?;
    let with_both = add_unknown_member(&with_first, "scratch-second.bin")?;
    let reordered = reverse_archive_member_order(&with_both)?;
    let left = Package::from_reader(std::io::Cursor::new(with_both))?;
    let right = Package::from_reader(std::io::Cursor::new(reordered))?;

    assert!(super::model::packages_equal(&left.opc, &right.opc));
    assert!(left.same_content(&right)?);
    Ok(())
}

// The admission gates of the memoized per-part revision proof. Each one is
// written so that a later change can fail it.

/// One package plus nine single-input mutations of it, the corpus the pairwise
/// verdict oracle runs over.
///
/// The first two members are the base and a byte-identical re-allocation of
/// it, so the oracle also proves that allocation identity is not an input.
fn mutation_corpus(base: &litchi_opc::OpcPackage) -> Result<Vec<(String, litchi_opc::OpcPackage)>> {
    let mut names: Vec<PackURI> = base
        .iter_parts()
        .map(|part| part.partname().clone())
        .collect();
    names.sort_by(|left, right| left.as_str().cmp(right.as_str()));
    let Some(first) = names.first().cloned() else {
        return Ok(vec![("base".to_owned(), base.clone())]);
    };
    let second = names.get(1).cloned().unwrap_or_else(|| first.clone());
    let added = PackURI::new("/docProps/litchi-probe-extra.bin").map_err(Error::Uri)?;

    let mut corpus = Vec::new();
    corpus.push(("base".to_owned(), base.clone()));

    // A re-allocated but byte-identical package: equal content, no shared Arc.
    let mut rewritten = base.clone();
    let blob = rewritten.get_part(&first)?.blob().to_vec();
    rewritten.get_part_mut(&first)?.set_blob(blob);
    corpus.push(("rewritten in place".to_owned(), rewritten));

    let mutations: Vec<(
        &str,
        fn(&mut litchi_opc::OpcPackage, &PackURI, &PackURI, &PackURI) -> Result<bool>,
    )> = vec![
        ("payload grows", |opc, first, _second, _added| {
            let mut blob = opc.get_part(first)?.blob().to_vec();
            blob.extend_from_slice(b" ");
            opc.get_part_mut(first)?.set_blob(blob);
            Ok(true)
        }),
        ("payload shrinks", |opc, first, _second, _added| {
            let mut blob = opc.get_part(first)?.blob().to_vec();
            if blob.pop().is_none() {
                return Ok(false);
            }
            opc.get_part_mut(first)?.set_blob(blob);
            Ok(true)
        }),
        ("content type", |opc, first, _second, _added| {
            if opc.get_part(first)?.content_type() == "application/octet-stream" {
                return Ok(false);
            }
            Ok(opc
                .get_part_mut(first)?
                .set_content_type("application/octet-stream".into())
                .is_ok())
        }),
        ("added part", |opc, _first, _second, added| {
            opc.try_add_part(Box::new(BlobPart::new(
                added.clone(),
                "application/octet-stream".into(),
                b"extra".to_vec(),
            )))?;
            Ok(true)
        }),
        ("removed part", |opc, first, _second, _added| {
            Ok(opc.remove_part(first))
        }),
        ("part relationship", |opc, first, _second, _added| {
            opc.get_part_mut(first)?.rels_mut().try_add_relationship(
                "urn:producer:probe".into(),
                "../media/probe.bin".into(),
                "rIdProbePart".into(),
                TargetMode::Internal,
            )?;
            Ok(true)
        }),
        ("root relationship", |opc, _first, _second, _added| {
            opc.rels_mut().try_add_relationship(
                "urn:producer:probe".into(),
                "docProps/probe.bin".into(),
                "rIdProbeRoot".into(),
                TargetMode::Internal,
            )?;
            Ok(true)
        }),
        ("external relationship", |opc, _first, _second, _added| {
            opc.rels_mut().try_add_relationship(
                "urn:producer:probe".into(),
                "https://example.invalid/probe".into(),
                "rIdProbeExternal".into(),
                TargetMode::External,
            )?;
            Ok(true)
        }),
        // The transposition case: two parts swap payloads. The per-part
        // digests are the same multiset; only their binding to names changes.
        ("payload transposition", |opc, first, second, _added| {
            if first == second {
                return Ok(false);
            }
            let first_blob = opc.get_part(first)?.blob().to_vec();
            let second_blob = opc.get_part(second)?.blob().to_vec();
            if first_blob == second_blob {
                return Ok(false);
            }
            opc.get_part_mut(first)?.set_blob(second_blob);
            opc.get_part_mut(second)?.set_blob(first_blob);
            Ok(true)
        }),
    ];

    for (label, mutate) in mutations {
        let mut mutated = base.clone();
        if mutate(&mut mutated, &first, &second, &added)? {
            corpus.push(((*label).to_owned(), mutated));
        }
    }
    Ok(corpus)
}

/// Assert that `packages_equal`, the superseded `litchi-pptx-opened-v1`
/// revision and the `litchi-pptx-opened-v2` revision agree on every ordered
/// pair of `corpus`, and return the number of pairs compared.
fn assert_pairwise_verdicts_agree(
    label: &str,
    corpus: &[(String, litchi_opc::OpcPackage)],
) -> Result<usize> {
    let mut revisions = Vec::with_capacity(corpus.len());
    for (_name, package) in corpus {
        revisions.push((
            super::model::package_fingerprint_v1(package)?,
            super::model::package_fingerprint(package)?,
        ));
    }
    let mut compared = 0_usize;
    for (left_index, (left_label, left)) in corpus.iter().enumerate() {
        for (right_index, (right_label, right)) in corpus.iter().enumerate() {
            let oracle = super::model::packages_equal(left, right);
            let v1 = revisions[left_index].0 == revisions[right_index].0;
            let v2 = revisions[left_index].1 == revisions[right_index].1;
            assert_eq!(
                oracle, v1,
                "{label}: v1 disagreed with the content oracle on ({left_label}, {right_label})"
            );
            assert_eq!(
                v1, v2,
                "{label}: v2 changed the verdict on ({left_label}, {right_label})"
            );
            compared += 1;
        }
    }
    Ok(compared)
}

/// Every pairwise verdict of the v2 revision equals the v1 verdict and the
/// content oracle's verdict, over the synthetic mutation corpus.
#[test]
fn revision_v2_preserves_every_pairwise_verdict_of_v1() -> Result<()> {
    let package = opened_two_slide_package()?;
    let corpus = mutation_corpus(&package.opc)?;
    assert_eq!(corpus.len(), 11);
    assert_eq!(assert_pairwise_verdicts_agree("synthetic", &corpus)?, 121);
    Ok(())
}

/// The same oracle over every `.pptx` fixture in the repository, which is the
/// corpus-wide form of the same check.
#[test]
fn revision_v2_preserves_every_pairwise_verdict_over_the_pptx_corpus() -> Result<()> {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let mut fixtures = Vec::new();
    collect_pptx_fixtures(&root, &mut fixtures);
    fixtures.sort();
    assert!(
        fixtures.len() >= 70,
        "expected the repository PPTX corpus, found {} fixtures",
        fixtures.len()
    );
    let mut packages = 0_usize;
    let mut pairs = 0_usize;
    for fixture in &fixtures {
        let Ok(bytes) = std::fs::read(fixture) else {
            continue;
        };
        let Ok(opc) = litchi_opc::OpcPackage::from_vec(bytes, litchi_opc::SourceLimits::default())
        else {
            continue;
        };
        let corpus = mutation_corpus(&opc)?;
        packages += corpus.len();
        pairs += assert_pairwise_verdicts_agree(&fixture.display().to_string(), &corpus)?;
    }
    println!(
        "digest-oracle fixtures={} packages={} ordered_pairs={} disagreements=0",
        fixtures.len(),
        packages,
        pairs
    );
    assert!(pairs > 0);
    Ok(())
}

fn collect_pptx_fixtures(directory: &std::path::Path, found: &mut Vec<std::path::PathBuf>) {
    let Ok(entries) = std::fs::read_dir(directory) else {
        return;
    };
    for entry in entries.flatten() {
        let path = entry.path();
        if path.is_dir() {
            collect_pptx_fixtures(&path, found);
        } else if path
            .extension()
            .is_some_and(|extension| extension == "pptx")
        {
            found.push(path);
        }
    }
}

/// A memoized recapture returns exactly the revision a cold one returns, and
/// every memo entry names an allocation the owning snapshot's package holds —
/// after a capture, after a rebind and after a publication.
#[test]
fn memoized_recapture_equals_a_cold_recapture() -> Result<()> {
    let mut package = opened_plain_slides_package(8)?;
    let source = package.opened_presentation()?;
    assert_eq!(source.part_digests.len(), package.opc.part_count());
    assert_memo_names_only_its_own_package("capture", &source);

    let mut edit = source.edit();
    edit.set_shape_text(0, crate::shape::Key::Index(0), "memoized")?;
    let commit = edit.commit()?;
    let forward = commit.patch().clone();
    let committed = commit.snapshot().revision();
    assert_eq!(
        committed,
        super::model::package_fingerprint(commit.snapshot().package.as_ref())?
    );
    assert_ne!(committed, source.revision());
    assert_memo_names_only_its_own_package("commit", commit.snapshot());

    // The publication rebinds the committed capture onto the facade's package.
    let published = commit.snapshot().clone();
    package = commit.into_package();
    assert_eq!(
        published.revision(),
        super::model::package_fingerprint(&package.opc)?
    );
    assert_memo_names_only_its_own_package("publication", &published);
    assert!(published.part_digests.len() > 0);

    // A bare durable-patch replay runs through the facade's retained memo: it
    // holds no snapshot, so without the carry it would hash from cold.
    let inverse = Patch::from_bytes(&forward.inverse().to_bytes()?, Limits::default())?;
    package = package.apply(&inverse)?.into_package();
    let replayed = package.opened_presentation()?;
    assert_eq!(replayed.revision(), source.revision());
    assert_memo_names_only_its_own_package("replay", &replayed);
    Ok(())
}

/// The retention gate: every memo entry names a payload allocation the
/// snapshot's own package holds, so the process retains no payload solely
/// because a memo names it.
fn assert_memo_names_only_its_own_package(stage: &str, snapshot: &super::Snapshot) {
    let live: std::collections::HashSet<(usize, usize)> = snapshot
        .package
        .try_iter_parts()
        .filter_map(|part| {
            let part = part.expect("validated memo package payload");
            let blob = part.blob_arc();
            std::ptr::eq(blob.as_slice(), part.blob()).then(|| (blob.as_ptr() as usize, blob.len()))
        })
        .collect();
    for key in snapshot.part_digests.keys() {
        assert!(
            live.contains(&key),
            "{stage}: the part-digest memo names an allocation its snapshot does not hold"
        );
    }
    // Every retained payload has at least one owner besides the memo: the
    // package's own part. A count of one would mean the memo is the sole
    // owner, which is the retention this gate exists to exclude.
    for strong in snapshot.part_digests.strong_counts() {
        assert!(
            strong >= 2,
            "{stage}: the part-digest memo is the only owner of a payload allocation"
        );
    }
}

/// The memo's own resident cost, bounded and reported for the record.
#[test]
fn part_digest_memo_resident_bytes() -> Result<()> {
    for parts in [8_usize, 64, 200] {
        let package = opened_plain_slides_package(parts)?;
        let snapshot = package.opened_presentation()?;
        let entries = snapshot.part_digests.len();
        let bytes = snapshot.part_digests.resident_bytes();
        assert_eq!(entries, package.opc.part_count());
        // One slot is a 16-byte key, a 40-byte value and one control byte, and
        // `HashMap` keeps its load factor under one, so a memo can never cost
        // more than 228 bytes per memoized payload.
        assert!(
            bytes <= entries * 228,
            "memo resident bytes {bytes} exceed the stated bound for {entries} entries"
        );
        println!(
            "digest-memo parts={} entries={} resident_bytes={} per_entry={:.1}",
            package.opc.part_count(),
            entries,
            bytes,
            bytes as f64 / entries as f64
        );
    }
    Ok(())
}

/// The alias gate: a `Part` whose `blob_arc()` does not alias its `blob()` is
/// never memoized, and the revision it produces is exactly the revision the
/// non-memoizing path produces.
#[test]
fn a_mismatched_blob_arc_part_is_never_memoized() -> Result<()> {
    let package = opened_plain_slides_package(2)?;
    let honest = PackURI::new("/docProps/litchi-probe-honest.bin").map_err(Error::Uri)?;
    let liar = PackURI::new("/docProps/litchi-probe-liar.bin").map_err(Error::Uri)?;

    let mut with_honest = (*package.opc).clone();
    with_honest.try_add_part(Box::new(BlobPart::new(
        honest.clone(),
        "application/octet-stream".into(),
        b"visible payload".to_vec(),
    )))?;

    let mut with_liar = (*package.opc).clone();
    with_liar.try_add_part(Box::new(MismatchedBlobArcPart::new(
        liar.clone(),
        "application/octet-stream".into(),
        b"visible payload".to_vec(),
        std::sync::Arc::new(b"a completely different payload".to_vec()),
    )))?;

    // The dishonest part is not memoized at all.
    let (_revision, memo) = super::model::package_fingerprint_with_memo(&with_liar, None)?;
    assert_eq!(
        memo.len(),
        with_liar.part_count() - 1,
        "the mismatched part must not be memoized"
    );

    // Its revision is a function of the bytes `blob()` returns, so renaming
    // the honest part to the dishonest one's name gives the same revision.
    let mut honest_named_like_liar = (*package.opc).clone();
    honest_named_like_liar.try_add_part(Box::new(BlobPart::new(
        liar.clone(),
        "application/octet-stream".into(),
        b"visible payload".to_vec(),
    )))?;
    assert_eq!(
        super::model::package_fingerprint(&with_liar)?,
        super::model::package_fingerprint(&honest_named_like_liar)?,
        "a mismatched blob_arc must not change the revision"
    );
    assert_eq!(
        super::model::package_fingerprint_v1(&with_liar)?,
        super::model::package_fingerprint_v1(&honest_named_like_liar)?
    );
    assert_ne!(
        super::model::package_fingerprint(&with_honest)?,
        super::model::package_fingerprint(&with_liar)?
    );

    // A parent memo taken over the dishonest package answers nothing for it.
    let (with_parent, _memo) =
        super::model::package_fingerprint_with_memo(&with_liar, Some(&memo))?;
    assert_eq!(with_parent, super::model::package_fingerprint(&with_liar)?);
    Ok(())
}

/// The ABA gate: the memo retains every payload it names, so the allocation a
/// key names cannot be freed and re-used by a different payload while the
/// entry lives. A dropped package therefore cannot make a memo answer for
/// bytes that no longer exist.
#[test]
fn the_memo_retains_every_allocation_it_keys() -> Result<()> {
    let package = opened_plain_slides_package(4)?;
    let probe = PackURI::new("/docProps/litchi-probe-aba.bin").map_err(Error::Uri)?;
    let mut opc = (*package.opc).clone();
    opc.try_add_part(Box::new(BlobPart::new(
        probe.clone(),
        "application/octet-stream".into(),
        vec![0xAB_u8; 4096],
    )))?;
    let (_revision, memo) = super::model::package_fingerprint_with_memo(&opc, None)?;
    let key = {
        let part = opc.get_part(&probe)?;
        let blob = part.blob_arc();
        (blob.as_ptr() as usize, blob.len())
    };
    let memoized = memo.get_for_test(key).expect("the probe part is memoized");

    // Drop the package that owned the payload, then churn the allocator with
    // same-sized payloads of different bytes. The memo still holds the
    // original allocation, so no replacement can occupy its address.
    drop(opc);
    let mut churn = Vec::new();
    for index in 0..64_u8 {
        churn.push(std::sync::Arc::new(vec![index; 4096]));
    }
    for replacement in &churn {
        let address = (replacement.as_ptr() as usize, replacement.len());
        if address == key {
            panic!("a retained memo key was recycled by a different payload");
        }
        assert_ne!(
            memo.get_for_test(address),
            Some(memoized),
            "a different payload answered from the memo"
        );
    }
    // The entry still describes the bytes it was taken over.
    assert_eq!(memo.get_for_test(key), Some(memoized));
    Ok(())
}

/// A part whose visible payload differs from the `Arc` it returns.
///
/// `litchi-opc` carries the same shape in its payload-reuse tests; this copy
/// exists so the pptx revision proof can be gated against it directly.
#[derive(Clone, Debug)]
struct MismatchedBlobArcPart {
    inner: BlobPart,
    arc: std::sync::Arc<Vec<u8>>,
}

impl MismatchedBlobArcPart {
    fn new(
        partname: PackURI,
        content_type: String,
        visible: Vec<u8>,
        arc: std::sync::Arc<Vec<u8>>,
    ) -> Self {
        Self {
            inner: BlobPart::new(partname, content_type, visible),
            arc,
        }
    }
}

impl litchi_opc::Part for MismatchedBlobArcPart {
    fn blob(&self) -> &[u8] {
        self.inner.blob()
    }

    fn blob_arc(&self) -> std::sync::Arc<Vec<u8>> {
        std::sync::Arc::clone(&self.arc)
    }

    fn content_type(&self) -> &str {
        self.inner.content_type()
    }

    fn partname(&self) -> &PackURI {
        self.inner.partname()
    }

    fn rels(&self) -> &litchi_opc::Relationships {
        self.inner.rels()
    }

    fn rels_mut(&mut self) -> &mut litchi_opc::Relationships {
        self.inner.rels_mut()
    }

    fn set_blob(&mut self, blob: Vec<u8>) {
        self.inner.set_blob(blob);
    }

    fn set_content_type(&mut self, content_type: String) -> litchi_opc::Result<()> {
        self.inner.set_content_type(content_type)
    }
}

/// Rewrite the eight-byte durable magic of `bytes` in place.
fn with_magic(bytes: &[u8], magic: &[u8; 8]) -> Vec<u8> {
    let mut rewritten = bytes.to_vec();
    rewritten[..magic.len()].copy_from_slice(magic);
    rewritten
}

/// A durable slide-removal patch serialized under the superseded `LPRM0001`
/// magic is refused by name, in `from_bytes` and `from_bytes_with_limits`,
/// before any header field is read and without any package.
#[test]
fn a_superseded_slide_removal_patch_is_refused_by_name() -> Result<()> {
    let package = opened_plain_slides_package(3)?;
    let plan = package.opened_presentation()?.plan_slide_removal(1_usize)?;
    let current = plan.patch().to_bytes()?;
    assert_eq!(
        &current[..8],
        crate::DurablePatchFormat::SlideRemovalV2.magic(),
        "the current durable slide-removal magic must be LPRM0002"
    );
    // A v2 patch still round-trips to an equal value.
    assert_eq!(
        crate::slide_removal::Patch::from_bytes(&current, Limits::default())?,
        *plan.patch()
    );

    let inverse = plan.patch().inverse().to_bytes()?;
    for (label, encoded) in [("forward", &current), ("inverse", &inverse)] {
        let superseded = with_magic(encoded, crate::DurablePatchFormat::SlideRemovalV1.magic());
        for parsed in [
            crate::slide_removal::Patch::from_bytes(&superseded, Limits::default()),
            crate::slide_removal::Patch::from_bytes(&superseded, Limits::default()),
        ] {
            let error = parsed.expect_err("a superseded durable patch must be refused");
            assert!(
                matches!(error, Error::PatchConflict),
                "{label}: expected the superseded-format refusal, got {error}"
            );
            assert_eq!(
                error.to_string(),
                "PPTX patch base does not match the target package"
            );
        }
    }

    // An unrecognized magic keeps the refusal it has today.
    let unknown = with_magic(&current, b"LPRM9999");
    assert!(matches!(
        crate::slide_removal::Patch::from_bytes(&unknown, Limits::default()),
        Err(Error::Invalid(_))
    ));
    Ok(())
}

/// The same for the cross-presentation copy family and both of its
/// superseded magics, `LPCP0002` and `LPCP0003`.
#[test]
fn a_superseded_cross_slide_copy_patch_is_refused_by_name() -> Result<()> {
    let mut builder = crate::builder::Builder::new()?;
    builder
        .presentation()?
        .add_slide()?
        .set_title("cross-source");
    let authored_source = builder.build()?;
    let mut source = Package::from_reader(std::io::Cursor::new(authored_source.to_bytes()?))?;
    rename_slide(&mut source, 0, "cross-source")?;
    let mut destination = opened_plain_slides_package(2)?;
    rename_slide(&mut destination, 0, "destination-first")?;
    rename_slide(&mut destination, 1, "destination-second")?;
    let source = Package::from_reader(std::io::Cursor::new(source.to_bytes()?))?;
    let destination = Package::from_reader(std::io::Cursor::new(destination.to_bytes()?))?;
    let source_snapshot = source.opened_presentation()?;
    let destination_snapshot = destination.opened_presentation()?;
    let plan = destination_snapshot.plan_cross_slide_copy(&source_snapshot, 0, 1, 1)?;
    let current = plan.patch().to_bytes()?;
    assert_eq!(
        &current[..8],
        crate::DurablePatchFormat::CrossSlideCopyV4.magic(),
        "the current durable cross-copy magic must be LPCP0004"
    );
    assert_eq!(
        crate::cross_slide_copy::Patch::from_bytes(&current, Limits::default())?,
        *plan.patch()
    );

    let inverse = plan.patch().inverse().to_bytes()?;
    for (label, encoded) in [("forward", &current), ("inverse", &inverse)] {
        for found in [
            crate::DurablePatchFormat::CrossSlideCopyV2,
            crate::DurablePatchFormat::CrossSlideCopyV3,
        ] {
            let superseded = with_magic(encoded, found.magic());
            for parsed in [
                crate::cross_slide_copy::Patch::from_bytes(&superseded, Limits::default()),
                crate::cross_slide_copy::Patch::from_bytes(&superseded, Limits::default()),
            ] {
                let error = parsed.expect_err("a superseded durable patch must be refused");
                assert!(
                    matches!(error, Error::PatchConflict),
                    "{label}: expected the {found} refusal, got {error}"
                );
                assert_eq!(
                    error.to_string(),
                    "PPTX patch base does not match the target package"
                );
            }
        }
    }

    let unknown = with_magic(&current, b"LPCP9999");
    assert!(matches!(
        crate::cross_slide_copy::Patch::from_bytes(&unknown, Limits::default()),
        Err(Error::Invalid(_))
    ));
    Ok(())
}

/// A superseded patch is refused before its own limit check can be reached
/// only when it is within the durable byte bound: the malformed-input defence
/// still runs first.
#[test]
fn the_superseded_refusal_does_not_displace_the_durable_byte_limit() -> Result<()> {
    let package = opened_plain_slides_package(3)?;
    let plan = package.opened_presentation()?.plan_slide_removal(1_usize)?;
    let superseded = with_magic(
        &plan.patch().to_bytes()?,
        crate::DurablePatchFormat::SlideRemovalV1.magic(),
    );
    let tight = Limits::new(1, 1, 1, 1, 1, 1).expect("a finite nonzero policy");
    assert!(matches!(
        crate::slide_removal::Patch::from_bytes(&superseded, tight),
        Err(Error::Limit {
            kind: crate::opened::LimitKind::PatchBytes,
            ..
        })
    ));
    Ok(())
}

/// The facade's retained memo names only allocations its own graph holds,
/// after a capture, after a publication and after a mutation that publishes
/// no snapshot.
#[test]
fn the_facade_memo_never_outlives_the_graph_it_describes() -> Result<()> {
    let mut package = opened_plain_slides_package(4)?;
    assert_eq!(facade_memo_len(&package), 0, "a fresh package has no memo");

    // A capture of the current graph offers its memo to a package holding
    // none; it names only the package's own allocations.
    let source = package.opened_presentation()?;
    assert_eq!(
        facade_memo_len(&package),
        package.opc.part_count(),
        "a capture fills an empty memo"
    );
    assert_facade_memo_names_only_its_own_package("after a capture", &package);
    let mut edit = source.edit();
    edit.set_shape_text(0, crate::shape::Key::Index(0), "facade memo")?;
    let commit = edit.commit()?;
    package = commit.into_package();
    assert!(facade_memo_len(&package) > 0, "publication fills the memo");
    assert_facade_memo_names_only_its_own_package("after publication", &package);

    // A typed edit publishes no opened-presentation snapshot, so the memo of
    // the previous graph is released rather than carried across it.
    let mut props = package.custom_props()?;
    props
        .insert("LitchiMemoProbe", "released")
        .map_err(|error| Error::Invalid(error.to_string()))?;
    package.put_custom_props(props)?;
    assert_eq!(
        facade_memo_len(&package),
        0,
        "a typed edit must release the memo of the graph it replaced"
    );
    assert_facade_memo_names_only_its_own_package("after a typed edit", &package);

    // A slide-removal patch publishes a snapshot, so its exact memo is adopted.
    let plan = package.opened_presentation()?.plan_slide_removal(0_usize)?;
    assert_facade_memo_names_only_its_own_package("after a second capture", &package);
    let patch =
        crate::slide_removal::Patch::from_bytes(&plan.patch().to_bytes()?, Limits::default())?;
    package.apply_slide_removal_patch(&patch)?;
    assert!(facade_memo_len(&package) > 0);
    assert_facade_memo_names_only_its_own_package("after a removal patch", &package);

    // A slide-removal plan publishes a snapshot too, and adopts its memo
    // rather than keeping the capture's memo of the graph it replaced.
    let plan = package.opened_presentation()?.plan_slide_removal(0_usize)?;
    package.apply_slide_removal_plan(&plan)?;
    assert_eq!(facade_memo_len(&package), package.opc.part_count());
    assert_facade_memo_names_only_its_own_package("after a removal plan", &package);

    // A facade holding a caller-defined part that copies its payload when
    // cloned. Its captures and publications name that copy; the facade keeps
    // neither the copy nor an entry naming it.
    let mut removal = opened_plain_slides_package(3)?;
    let custom = with_copying_part(&mut removal)?;
    let plan = removal.opened_presentation()?.plan_slide_removal(0_usize)?;
    assert_facade_memo_names_only_its_own_package("after a capture, caller-defined part", &removal);
    assert_eq!(facade_memo_len(&removal), removal.opc.part_count() - 1);
    assert_publication_keeps_no_copy("removal plan", &mut removal, &custom, |package| {
        package.apply_slide_removal_plan(&plan)
    })?;
    drop(plan);

    // The cross-copy route into such a destination records the recompressing
    // route and publishes by clone-and-apply, by plan and by durable patch.
    let mut builder = crate::builder::Builder::new()?;
    builder
        .presentation()?
        .add_slide()?
        .set_title("memo-cross-source");
    let authored = builder.build()?;
    let mut source = Package::from_bytes(&authored.to_bytes()?)?;
    rename_slide(&mut source, 0, "memo-cross-source")?;
    let source = Package::from_reader(std::io::Cursor::new(source.to_bytes()?))?;
    let mut destination = opened_plain_slides_package(2)?;
    rename_slide(&mut destination, 0, "memo-destination-first")?;
    rename_slide(&mut destination, 1, "memo-destination-second")?;
    let destination_bytes = destination.to_bytes()?;
    let mut by_plan = Package::from_reader(std::io::Cursor::new(destination_bytes.clone()))?;
    let custom = with_copying_part(&mut by_plan)?;
    let plan = by_plan.opened_presentation()?.plan_cross_slide_copy(
        &source.opened_presentation()?,
        0,
        1,
        1,
    )?;
    assert!(!plan.transfers_source_compressed_media());
    let durable =
        crate::cross_slide_copy::Patch::from_bytes(&plan.patch().to_bytes()?, Limits::default())?;
    assert_publication_keeps_no_copy("cross-copy plan", &mut by_plan, &custom, |package| {
        package.apply_cross_slide_copy_plan(&source, &plan)
    })?;
    let mut by_patch = Package::from_reader(std::io::Cursor::new(destination_bytes))?;
    let custom = with_copying_part(&mut by_patch)?;
    assert_publication_keeps_no_copy("cross-copy patch", &mut by_patch, &custom, |package| {
        package.apply_cross_slide_copy_patch(&source, &durable)
    })?;
    assert_publication_keeps_no_copy("cross-copy inverse", &mut by_patch, &custom, |package| {
        package.apply_cross_slide_copy_patch(&source, &durable.inverse())
    })?;
    Ok(())
}

fn facade_memo_len(package: &Package) -> usize {
    package.part_digest_memo().map_or(0, |memo| memo.len())
}

fn assert_facade_memo_names_only_its_own_package(stage: &str, package: &Package) {
    if let Some(memo) = package.part_digest_memo() {
        assert_memo_retains_only_allocations_of(stage, memo, &package.opc);
    }
}

/// Every entry of `memo` names an allocation `opc` holds and retains `opc`'s
/// own `Arc` for it, not an `Arc` of a copy with the same bytes.
pub(crate) fn assert_memo_retains_only_allocations_of(
    stage: &str,
    memo: &super::PartDigests,
    opc: &litchi_opc::OpcPackage,
) {
    let live: HashMap<(usize, usize), std::sync::Arc<Vec<u8>>> = opc
        .try_iter_parts()
        .filter_map(|part| {
            let part = part.expect("validated memo package payload");
            let blob = part.blob_arc();
            std::ptr::eq(blob.as_slice(), part.blob())
                .then(|| ((blob.as_ptr() as usize, blob.len()), blob))
        })
        .collect();
    for (key, retained) in memo.retained() {
        let held = live.get(&key).unwrap_or_else(|| {
            panic!("{stage}: the memo names an allocation the package does not hold")
        });
        assert!(
            std::sync::Arc::ptr_eq(held, retained),
            "{stage}: the memo retains an `Arc` the package does not hold"
        );
    }
}

/// A caller-defined part that copies its payload whenever it is cloned: a
/// snapshot of a package holding one holds a copy of the payload, so the
/// snapshot's memo names an allocation the package itself does not hold.
pub(crate) struct CopyingPart {
    inner: BlobPart,
}

impl CopyingPart {
    pub(crate) fn new(name: PackURI, bytes: Vec<u8>) -> Self {
        Self {
            inner: BlobPart::new(name, "application/octet-stream".to_owned(), bytes),
        }
    }
}

impl Clone for CopyingPart {
    fn clone(&self) -> Self {
        Self::new(
            litchi_opc::Part::partname(&self.inner).clone(),
            litchi_opc::Part::blob(&self.inner).to_vec(),
        )
    }
}

impl litchi_opc::Part for CopyingPart {
    fn blob(&self) -> &[u8] {
        litchi_opc::Part::blob(&self.inner)
    }
    fn blob_arc(&self) -> std::sync::Arc<Vec<u8>> {
        litchi_opc::Part::blob_arc(&self.inner)
    }
    fn content_type(&self) -> &str {
        litchi_opc::Part::content_type(&self.inner)
    }
    fn partname(&self) -> &PackURI {
        litchi_opc::Part::partname(&self.inner)
    }
    fn rels(&self) -> &litchi_opc::Relationships {
        litchi_opc::Part::rels(&self.inner)
    }
    fn rels_mut(&mut self) -> &mut litchi_opc::Relationships {
        litchi_opc::Part::rels_mut(&mut self.inner)
    }
    fn set_blob(&mut self, blob: Vec<u8>) {
        litchi_opc::Part::set_blob(&mut self.inner, blob);
    }
}

/// Add a 64 KiB [`CopyingPart`] to `package`; returns its part name.
fn with_copying_part(package: &mut Package) -> Result<PackURI> {
    let name = PackURI::new("/custom/copying.bin").map_err(Error::Uri)?;
    std::sync::Arc::make_mut(&mut package.opc).try_add_part(Box::new(CopyingPart::new(
        name.clone(),
        vec![0x5a; 64 * 1024],
    )))?;
    assert!(!package.opc.holds_only_built_in_parts());
    Ok(name)
}

/// After `publish` returns its snapshot and the snapshot is dropped, nothing
/// keeps the snapshot's copy of the caller-defined payload alive: the facade
/// kept the published memo only as re-projected onto its own allocations.
fn assert_publication_keeps_no_copy(
    stage: &str,
    package: &mut Package,
    part: &PackURI,
    publish: impl FnOnce(&mut Package) -> Result<super::Snapshot>,
) -> Result<()> {
    let published = publish(package)?;
    let held = package.opc.get_part(part)?.blob_arc();
    let snapshot_copy = published.package.get_part(part)?.blob_arc();
    assert!(
        !std::sync::Arc::ptr_eq(&held, &snapshot_copy),
        "{stage}: the part copies its payload when cloned"
    );
    assert!(
        published
            .part_digests
            .get_for_test((snapshot_copy.as_ptr() as usize, snapshot_copy.len()))
            .is_some(),
        "{stage}: the snapshot's own memo names its copy"
    );
    let copy = std::sync::Arc::downgrade(&snapshot_copy);
    drop(snapshot_copy);
    drop(held);
    drop(published);
    assert!(
        copy.upgrade().is_none(),
        "{stage}: the facade's memo keeps the snapshot's copy of a caller-defined payload alive"
    );
    assert_facade_memo_names_only_its_own_package(stage, package);
    assert_eq!(
        facade_memo_len(package),
        package.opc.part_count() - 1,
        "{stage}: every entry but the caller-defined part's is kept"
    );
    Ok(())
}

fn authored_chart(
    title: &str,
    categories: &[&str],
    values: Vec<f64>,
) -> litchi_drawingml::chart::authoring::Spec {
    use litchi_drawingml::chart::authoring::{Kind, Series, Spec, Variant};
    Spec::new(Variant::new(Kind::Column))
        .with_title(title)
        .with_categories(categories.iter().copied())
        .with_series(Series::new("Revenue", values))
}

#[test]
fn authored_charts_carry_a_deterministic_embedded_workbook_and_edit_in_place() -> Result<()> {
    use litchi_drawingml::chart::authoring::{Kind, Variant};
    let package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let chart = authored_chart("Sales", &["Q1", "Q2", "Q3"], vec![1.0, 2.0, 3.0]);
    let mut edit = source.edit();
    let id = edit.add_chart(
        0_usize,
        &chart,
        "Sales chart",
        (10, 20, 3_000_000, 2_000_000),
    )?;
    let committed = edit.commit()?.into_package();
    let mut again = source.edit();
    again.add_chart(
        0_usize,
        &chart,
        "Sales chart",
        (10, 20, 3_000_000, 2_000_000),
    )?;
    // Deterministic: the same input produces the same package bytes.
    let repeated = again.commit()?.into_package();
    assert_eq!(committed.to_bytes()?, repeated.to_bytes()?);

    let reopened = Package::from_bytes(&committed.to_bytes()?)?;
    let root = reopened.opened_presentation()?;
    let slide = reopened.opc.get_part(root.slides()[0].part_name())?;
    let scene = crate::shape::Scene::read(slide.blob(), crate::shape::Limits::DEFAULT)?;
    let position = scene
        .iter()
        .position(|shape| shape.id() == Some(id))
        .expect("chart frame");
    assert!(matches!(
        scene.at(position).expect("frame"),
        crate::shape::Shape::Chart(_)
    ));
    let mut edit = root.edit();
    let (xml, workbook) = edit.chart(0_usize, position)?;
    let workbook = workbook.expect("embedded workbook");
    assert!(workbook.starts_with(b"PK"));
    let parsed =
        litchi_drawingml::chart::reader::read(&xml[..], &litchi_drawingml::chart::Limits::DEFAULT)
            .expect("chart");
    assert_eq!(Variant::of(&parsed), Some(Variant::new(Kind::Column)));
    assert!(parsed.external_data.is_some());
    // Identical bytes are an exact no-op; a new title changes only the chart part.
    assert!(!edit.set_chart(0_usize, position, xml.clone(), None)?);
    let snapshot = litchi_drawingml::chart::edit::Package::from_xml(xml)
        .map_err(|error| Error::Invalid(error.to_string()))?;
    let mut chart_edit = snapshot.edit();
    chart_edit
        .set_title(Some(litchi_drawingml::chart::TitleText::from_string(
            "Revenue",
        )))
        .map_err(|error| Error::Invalid(error.to_string()))?;
    let retitled = chart_edit
        .commit()
        .map_err(|error| Error::Invalid(error.to_string()))?
        .into_package();
    assert!(edit.set_chart(0_usize, position, retitled.xml_bytes().to_vec(), None)?);
    assert!(
        edit.set_chart(0_usize, position, b"<x/>".to_vec(), None)
            .is_err()
    );
    let after = edit.commit()?.into_package();
    let mut check = after.opened_presentation()?.edit();
    let (xml, _) = check.chart(0_usize, position)?;
    assert!(String::from_utf8_lossy(&xml).contains("Revenue"));
    // Removing the frame removes the chart part and its workbook.
    check.remove_shape(0_usize, position)?;
    let removed = check.commit()?.into_package();
    assert!(
        !removed
            .opc
            .iter_parts()
            .any(|part| part.partname().as_str().starts_with("/ppt/charts/")
                || part.partname().as_str().starts_with("/ppt/embeddings/"))
    );
    Ok(())
}

#[test]
fn smartart_add_replace_and_remove_keep_the_part_graph_consistent() -> Result<()> {
    use litchi_drawingml::diagram::authoring::{Layout, Spec};
    use litchi_drawingml::diagram::edit::Outline;

    let package = opened_two_slide_package()?;
    let before = part_states(&package);
    let spec = Spec::parse_outline(
        Layout::Process,
        "Plan\n\tScope\nBuild\nShip",
        &DiagramLimits::default(),
    )
    .map_err(|error| Error::Invalid(error.to_string()))?;
    let mut edit = package.opened_presentation()?.edit();
    let id = edit.add_smartart(
        0_usize,
        &spec,
        "Diagram 1",
        (100, 200, 4_000_000, 2_000_000),
    )?;
    assert!(id > 0);
    let (added, patch) = edit.commit()?.into_parts();
    let names = |package: &Package| -> Vec<String> {
        package
            .opc
            .iter_parts()
            .map(|part| part.partname().to_string())
            .filter(|name| name.starts_with("/ppt/diagrams/"))
            .collect()
    };
    let mut diagram_parts = names(&added);
    diagram_parts.sort();
    assert_eq!(
        diagram_parts,
        [
            "/ppt/diagrams/colors1.xml",
            "/ppt/diagrams/data1.xml",
            "/ppt/diagrams/drawing1.xml",
            "/ppt/diagrams/layout1.xml",
            "/ppt/diagrams/quickStyle1.xml",
        ]
    );
    // Deterministic.
    let mut again = package.opened_presentation()?.edit();
    again.add_smartart(
        0_usize,
        &spec,
        "Diagram 1",
        (100, 200, 4_000_000, 2_000_000),
    )?;
    assert_eq!(
        part_states(&again.commit()?.into_parts().0),
        part_states(&added)
    );

    // The parts read back, and the data names the slide's drawing relationship.
    let mut edit = added.opened_presentation()?.edit();
    let parts = edit.smartart(0_usize, "Diagram 1")?;
    let outline = Outline::read(&parts.data, &DiagramLimits::default())
        .map_err(|error| Error::Invalid(error.to_string()))?;
    assert_eq!(outline.entries.len(), 4);
    assert!(parts.drawing.is_some());
    assert!(!edit.set_smartart(0_usize, "Diagram 1", parts.clone())?);

    // Removing the cached drawing removes its part and relationship.
    let mut without = parts.clone();
    without.drawing = None;
    assert!(edit.set_smartart(0_usize, "Diagram 1", without)?);
    let (dropped, _) = edit.commit()?.into_parts();
    assert_eq!(names(&dropped).len(), 4);
    let read = dropped
        .opened_presentation()?
        .edit()
        .smartart(0_usize, "Diagram 1")?;
    assert!(read.drawing.is_none());
    assert_eq!(
        Outline::read(&read.data, &DiagramLimits::default())
            .map_err(|error| Error::Invalid(error.to_string()))?
            .drawing_relationship,
        None
    );
    // A new drawing is related again.
    let mut edit = dropped.opened_presentation()?.edit();
    assert!(edit.set_smartart(0_usize, "Diagram 1", parts)?);
    let (restored, _) = edit.commit()?.into_parts();
    assert_eq!(names(&restored).len(), 5);

    // Removing the frame removes every diagram part, the drawing included.
    let mut edit = added.opened_presentation()?.edit();
    assert!(edit.remove_shape(0_usize, "Diagram 1")?);
    let (removed, _) = edit.commit()?.into_parts();
    assert!(names(&removed).is_empty());
    assert_eq!(
        part_states(
            &package
                .apply(&patch)?
                .into_package()
                .apply(&patch.inverse())?
                .into_package()
        ),
        before
    );
    Ok(())
}

#[test]
fn extended_charts_are_chartex_parts_with_their_companions() -> Result<()> {
    use litchi_drawingml::chart::authoring::{self, Kind, Series, Spec, Variant};
    use litchi_drawingml::chart::chartex;
    let package = opened_two_slide_package()?;
    let source = package.opened_presentation()?;
    let spec = Spec::new(Variant::new(Kind::Waterfall))
        .with_title("Cash")
        .with_categories(["Start", "Q1", "End"])
        .with_series(Series::new("Cash", vec![100.0, -30.0, 70.0]));
    let mut edit = source.edit();
    let id = edit.add_chart(0_usize, &spec, "Cash", (10, 20, 3_000_000, 2_000_000))?;
    let committed = edit.commit()?.into_package();
    let mut again = source.edit();
    again.add_chart(0_usize, &spec, "Cash", (10, 20, 3_000_000, 2_000_000))?;
    assert_eq!(
        committed.to_bytes()?,
        again.commit()?.into_package().to_bytes()?
    );

    let reopened = Package::from_bytes(&committed.to_bytes()?)?;
    let content_types: Vec<String> = reopened
        .opc
        .iter_parts()
        .map(|part| part.content_type().to_owned())
        .collect();
    for expected in [
        chartex::CONTENT_TYPE,
        chartex::STYLE_CONTENT_TYPE,
        chartex::COLORS_CONTENT_TYPE,
    ] {
        assert!(content_types.iter().any(|ct| ct == expected), "{expected}");
    }
    let root = reopened.opened_presentation()?;
    let slide = reopened.opc.get_part(root.slides()[0].part_name())?;
    let scene = crate::shape::Scene::read(slide.blob(), crate::shape::Limits::DEFAULT)?;
    let position = scene
        .iter()
        .position(|shape| shape.id() == Some(id))
        .expect("chart frame");
    assert!(matches!(
        scene.at(position).expect("frame"),
        crate::shape::Shape::Chart(_)
    ));
    let mut edit = root.edit();
    let (xml, workbook) = edit.chart(0_usize, position)?;
    assert!(workbook.expect("embedded workbook").starts_with(b"PK"));
    let parsed = authoring::read(&xml, &litchi_drawingml::chart::Limits::DEFAULT)
        .map_err(|error| Error::Invalid(error.to_string()))?;
    assert_eq!(parsed.spec.variant().kind, Kind::Waterfall);
    assert!(parsed.is_authored(&xml, &litchi_drawingml::chart::Limits::DEFAULT,));
    // A rebuilt part replaces the old one; a classic part does not.
    let retitled = parsed
        .spec
        .clone()
        .with_title("Cash flow")
        .to_xml(parsed.external_data.as_deref())
        .map_err(|error| Error::Invalid(error.to_string()))?;
    assert!(edit.set_chart(0_usize, position, retitled, None)?);
    let classic = authored_chart("x", &["a"], vec![1.0])
        .to_xml(None)
        .map_err(|error| Error::Invalid(error.to_string()))?;
    assert!(edit.set_chart(0_usize, position, classic, None).is_err());
    edit.remove_shape(0_usize, position)?;
    let removed = edit.commit()?.into_package();
    assert!(
        !removed
            .opc
            .iter_parts()
            .any(|part| part.partname().as_str().starts_with("/ppt/charts/")
                || part.partname().as_str().starts_with("/ppt/embeddings/"))
    );
    Ok(())
}

#[test]
fn shape_transfer_preserves_inherited_drawing_namespace_and_text() -> Result<()> {
    let mut source = opened_plain_slide_package()?;
    rewrite_slide_xml(&mut source, 0, |xml| {
        xml.replace("xmlns:a=", "xmlns=")
            .replace("<a:", "<")
            .replace("</a:", "</")
    })?;
    let source = source.opened_presentation()?;
    let destination = opened_plain_slide_package()?;
    let mut edit = destination.edit()?;
    let id = edit.transfer_shape(&source, 0usize, 0usize, 0usize)?;
    let changed = edit.commit()?.into_package();
    let reopened = Package::from_bytes(&changed.to_bytes()?)?;
    let xml = reopened
        .opc
        .get_part(&PackURI::new("/ppt/slides/slide1.xml").map_err(Error::Uri)?)?
        .blob();
    let scene = crate::shape::Scene::read(xml, crate::shape::Limits::DEFAULT)?;
    let copied = scene.iter().find(|shape| shape.id() == Some(id)).unwrap();
    assert_eq!(copied.text(), Some("Copy source"));
    Ok(())
}

#[test]
fn shape_transfer_refuses_mixed_conformance_without_publication() -> Result<()> {
    let mut source = opened_plain_slide_package()?;
    make_package_strict(&mut source)?;
    let source = source.opened_presentation()?;
    let destination = opened_plain_slide_package()?;
    let mut edit = destination.edit()?;
    assert_refused_kind!(
        edit.transfer_shape(&source, 0usize, 0usize, 0usize),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );
    assert!(edit.commit()?.patch().is_noop());
    Ok(())
}

#[test]
fn shape_transfer_keeps_original_refusals_for_ignored_and_extension_payloads() -> Result<()> {
    let endpoint = r#"<q:wrapper><a:stCxn id="3" idx="0"/></q:wrapper>"#;
    let sibling = r#"<p:sp><p:nvSpPr><p:cNvPr id="3" name="Sibling"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#;
    for local in [true, false] {
        let mut source = opened_plain_slide_package()?;
        rewrite_slide_xml(&mut source, 0, |xml| {
            let xml = xml.replace("<p:spTree>", r#"<p:spTree xmlns:q="urn:vendor" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006">"#)
                .replace("</p:spTree>", &format!("{sibling}</p:spTree>"));
            if local {
                xml.replacen("<p:sp>", r#"<p:sp xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" m:Ignorable="q">"#, 1)
                    .replacen("<p:spPr>", &format!("{endpoint}<p:spPr>"), 1)
            } else {
                xml.replacen(
                    "</p:sp>",
                    &format!(
                        r#"<p:extLst><p:ext uri="urn:test">{endpoint}</p:ext></p:extLst></p:sp>"#
                    ),
                    1,
                )
            }
        })?;
        let source = source.opened_presentation()?;
        let destination = opened_plain_slide_package()?;
        let original = destination.to_bytes()?;
        let mut edit = destination.edit()?;
        let result = edit
            .transfer_shape(&source, 0usize, 0usize, 0usize)
            .and_then(|_| edit.commit());
        assert!(
            result.is_err(),
            "unexpected publication with local directive {local}"
        );
        assert_eq!(destination.to_bytes()?, original);
    }
    Ok(())
}

#[test]
fn shape_transfer_uses_original_bytes_for_compatibility_destinations() -> Result<()> {
    let source = opened_plain_slide_package()?.opened_presentation()?;
    for (directives, payload) in [
        (
            r#" m:Ignorable="v""#,
            "<v:other><p:extLst/></v:other><!--ProcessContent-->",
        ),
        (
            "",
            r#"<m:AlternateContent><m:Choice Requires="v"><p:extLst/></m:Choice><m:Fallback><p:extLst/></m:Fallback></m:AlternateContent>"#,
        ),
        (
            r#" m:Ignorable="v" m:ProcessContent="v:wrapper""#,
            "<v:wrapper><p:extLst/></v:wrapper>",
        ),
        (r#" m:MustUnderstand="a""#, ""),
    ] {
        let mut destination = opened_plain_slide_package()?;
        rewrite_slide_xml(&mut destination, 0, |xml| {
            let tree = format!(
                r#"<p:spTree xmlns:v="urn:vendor" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"{directives}>"#
            );
            xml.replace("<p:spTree>", &tree)
                .replacen(r#"<p:cNvPr id="1""#, r#"<p:cNvPr id="40""#, 1)
                .replace("</p:spTree>", &format!("{payload}</p:spTree>"))
        })?;
        let name = source.slides()[0].part_name();
        let original = std::str::from_utf8(destination.opc.get_part(name)?.blob()).unwrap();
        let src = std::str::from_utf8(source.package.get_part(name)?.blob()).unwrap();
        let shape =
            &src[src.find("<p:sp>").unwrap()..src.find("</p:sp>").unwrap() + "</p:sp>".len()];
        let copied = shape.replace(
            r#"id="2" name="TextBox""#,
            r#"id="3" name="TextBox Copy 3""#,
        );
        let expected = original.replace("</p:spTree>", &format!("{copied}</p:spTree>"));
        let mut edit = destination.edit()?;
        assert_eq!(edit.transfer_shape(&source, 0usize, 0usize, 0usize)?, 3);
        let result = edit.commit()?.into_package();
        assert_eq!(
            std::str::from_utf8(result.opc.get_part(name)?.blob()).unwrap(),
            expected
        );
    }
    Ok(())
}

#[test]
fn shape_transfer_uses_original_closure_when_an_endpoint_has_compatibility_markup() -> Result<()> {
    let mut source = opened_plain_slide_package()?;
    rewrite_slide_xml(&mut source, 0, |xml| {
        xml.replace("<p:sp>", r#"<p:sp xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:vendor" mc:Ignorable="v">"#)
            .replace("</p:spTree>", r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="8" name="Link"/><p:cNvCxnSpPr><a:stCxn id="2" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp></p:spTree>"#)
    })?;
    let source = source.opened_presentation()?;
    let mut destination = opened_plain_slide_package()?;
    rewrite_slide_xml(&mut destination, 0, |xml| {
        xml.replacen(r#"<p:cNvPr id="1""#, r#"<p:cNvPr id="40""#, 1)
    })?;
    let mut edit = destination.edit()?;
    assert_eq!(edit.transfer_shape(&source, 0usize, 1usize, 0usize)?, 4);
    Ok(())
}

#[test]
fn plain_transfer_ignores_directive_names_in_text_comments_and_unused_bindings() -> Result<()> {
    let mut source = opened_plain_slide_package()?;
    rewrite_slide_xml(&mut source, 0, |xml| {
        xml.replace("Copy source", "ProcessContent mc:Ignorable")
            .replace("<p:spTree>", r#"<p:spTree xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><!--mc:MustUnderstand-->"#)
    })?;
    let mut destination = opened_plain_slide_package()?;
    rewrite_slide_xml(&mut destination, 0, |xml| {
        xml.replace("Copy source", "AlternateContent").replacen(
            r#"<p:cNvPr id="1""#,
            r#"<p:cNvPr id="40""#,
            1,
        )
    })?;
    let mut edit = destination.edit()?;
    assert_eq!(
        edit.transfer_shape(&source.opened_presentation()?, 0usize, 0usize, 0usize)?,
        41
    );
    Ok(())
}

#[test]
fn transferred_namespace_references_select_original_route_even_on_unselected_siblings() -> Result<()>
{
    for referenced_source in [true, false] {
        let mut source = opened_plain_slide_package()?;
        let mut destination = opened_plain_slide_package()?;
        rewrite_slide_xml(&mut destination, 0, |xml| {
            xml.replacen(r#"<p:cNvPr id="1""#, r#"<p:cNvPr id="40""#, 1)
        })?;
        let owner = if referenced_source {
            &mut source
        } else {
            &mut destination
        };
        rewrite_slide_xml(owner, 0, |xml| {
            xml.replace("</p:spTree>", r#"<p:sp xmlns:q="urn:&#97;"><p:nvSpPr><p:cNvPr id="3" name="Sibling"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree>"#)
        })?;
        let mut edit = destination.edit()?;
        let id = edit.transfer_shape(&source.opened_presentation()?, 0usize, 0usize, 0usize)?;
        assert_eq!(id, if referenced_source { 3 } else { 4 });
    }
    Ok(())
}

#[test]
fn transfers_keep_their_original_placement_and_text_boxes_precede_the_extension() -> Result<()> {
    for extension in [
        "<p:extLst/>",
        r#"<x:extLst xmlns:x="http://schemas.openxmlformats.org/presentationml/2006/ma&#105;n"/>"#,
    ] {
        let mut source = opened_plain_slide_package()?;
        // Force the namespace-preserving transfer route.
        rewrite_slide_xml(&mut source, 0, |s| {
            s.replacen("<p:sld ", r#"<p:sld xmlns:q="urn:&#97;" "#, 1)
        })?;
        let mut destination = opened_plain_slide_package()?;
        rewrite_slide_xml(&mut destination, 0, |s| {
            s.replace("</p:spTree>", &format!("{extension}</p:spTree>"))
        })?;
        let before = destination.opened_presentation()?;
        let mut edit = before.edit();
        edit.transfer_shape(&source.opened_presentation()?, 0usize, 0usize, 0usize)?;
        edit.add_text_box(0usize, "New", (1, 2, 90000, 190000))?;
        let (after, patch) = edit.commit()?.into_parts();
        let part = PackURI::new("/ppt/slides/slide1.xml").map_err(Error::Uri)?;
        let expected = after.opc.get_part(&part)?.blob();
        let xml = std::str::from_utf8(expected).unwrap();
        // Compaction keeps the namespace binding as spelled.
        let boundary = xml.find(extension).unwrap();
        assert!(xml[..boundary].contains(">New<"));
        assert!(xml[boundary..].contains("<p:sp>"));
        let decoded = Patch::from_bytes(&patch.to_bytes()?, Limits::default())?;
        let inverse = Patch::from_bytes(&patch.inverse().to_bytes()?, Limits::default())?;
        let replay = destination.apply(&decoded)?.into_package();
        assert_eq!(replay.opc.get_part(&part)?.blob(), expected);
        let reverted = replay.apply(&inverse)?.into_package();
        assert_eq!(
            reverted.opc.get_part(&part)?.blob(),
            destination.opc.get_part(&part)?.blob()
        );
    }
    Ok(())
}
