//! Compare the admission bound to the retained packages in both batch modes.
use super::{bound, trial};
use crate::{BatchMode, create, open_bytes};
use litchi_core::FileFormat;
use std::fmt::Write;

fn check(slides: usize, boxes: usize, runs: usize, seed: u32) {
    verify(deck(slides, boxes, runs, seed), slides);
}

fn deck(slides: usize, boxes: usize, runs: usize, mut seed: u32) -> String {
    let varied = seed != 0;
    let mut random = || {
        seed ^= seed << 13;
        seed ^= seed >> 17;
        seed ^= seed << 5;
        seed as usize
    };
    let mut xml=r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:m="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.presentation" office:version="1.3">
<office:automatic-styles>
<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
<style:style style:name="dp" style:family="drawing-page"><style:drawing-page-properties m:type="fade" m:subtype="crossfade"/></style:style>
</office:automatic-styles><office:body><office:presentation>"#.to_owned();
    for i in 0..slides {
        write!(xml,r#"<d:page d:name="Slide{i}" d:style-name="dp" d:master-page-name="Default" p:presentation-page-layout-name="AL1T0">"#).unwrap();
        for j in 0..boxes + random() % 4 {
            let class = if j == 0 { r#"p:class="title""# } else { "" };
            write!(xml,r#"<d:frame svg:x="{j}cm" svg:y="1cm" svg:width="9cm" svg:height="3cm" {class}><d:text-box><text:p>Box{j}</text:p></d:text-box></d:frame>"#).unwrap();
        }
        xml.push_str(r#"<p:notes><d:frame p:class="notes"><d:text-box>"#);
        for _ in 0..=random() % 3 {
            xml.push_str("<text:p>");
            if runs == 0 || varied && random().is_multiple_of(3) {
                xml.push_str("Plain");
            } else {
                for j in 0..runs + random() % 6 {
                    let style = if (random() + j).is_multiple_of(2) {
                        "B"
                    } else {
                        "I"
                    };
                    write!(
                        xml,
                        r#"<text:span text:style-name="{style}">w{j} {}</text:span>"#,
                        random()
                    )
                    .unwrap();
                }
            }
            xml.push_str("</text:p>");
        }
        xml.push_str("</d:text-box></d:frame></p:notes></d:page>");
    }
    xml.push_str("</office:presentation></office:body></office:document>");
    xml
}

fn verify(xml: String, slides: usize) {
    let source = open_bytes(xml.into_bytes()).unwrap();
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0, "{slides} slides");
    assert_eq!(
        dump.items()
            .iter()
            .filter(|x| x.kind.as_deref() == Some("notes"))
            .count(),
        slides
    );
    let upper = bound(dump.items());
    let blank = create(FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|i| matches!(i, crate::ItemResult::Applied(_)))
        );
        let charge = replay.diagnostics().snapshot_bytes();
        assert!(charge <= upper, "{charge} > {upper} in {mode:?}");
    }
}

#[test]
fn ordinary_notes_do_not_trigger_trial_replay() {
    check(1, 1, 300, 0);
    check(50, 5, 3, 0);
    check(100, 5, 0, 0);
    check(1, 700, 700, 0);
}

#[test]
fn random_note_history_stays_within_the_bound() {
    for seed in 1usize..=8 {
        check(seed, seed % 5, seed % 9, seed as u32);
    }
}

#[test]
fn interleaved_comments_and_links_need_no_trial() {
    let comments = r#"<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Ann</dc:creator><text:p>Check</text:p></office:annotation>"#.repeat(3);
    let links = r#"<text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="https://example.com">link</text:a>"#;
    let xml = deck(50, 1, 0, 0).replace("Plain", &format!("See {links} and {links}"));
    verify(xml, 50);
    verify(
        deck(100, 1, 0, 0).replace("<p:notes>", &format!("{comments}<p:notes>")),
        100,
    );
}
