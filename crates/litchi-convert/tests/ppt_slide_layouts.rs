//! Check the slide layout hint grammar in authored binary presentations.
#![cfg(feature = "slide")]

use litchi_convert::{Category, Options, Reason};
use litchi_ppt::{Package, RecordType};
use litchi_pptx::authoring::{
    self, Deck, Layout, LayoutRole, Master, Placeholder, PlaceholderKind as P, Shape, ShapeKind,
    Slide, Xfrm,
};

fn valid(geometry: u32, hints: &[u8]) -> bool {
    // Independent wire oracle for presentation slides, [MS-PPT] 2.5.10.
    let end = hints.iter().rposition(|&v| v != 0).map_or(0, |i| i + 1);
    let slots = &hints[..end];
    match geometry {
        // The specification also allows [13, 14], but PowerPoint can then not
        // print or export a slide without these placeholders.
        0 => slots == [15, 16],
        1 => matches!(slots, [13, 14 | 18 | 19 | 20 | 21 | 23]),
        7 => slots == [13],
        8 => matches!(
            slots,
            [13, 14, 14 | 19 | 20 | 22 | 24]
                | [13, 19 | 20 | 22 | 24, 14]
                | [13, 22, 18]
                | [13, 19, 19]
        ),
        9 => matches!(slots, [13, 14, 19] | [13, 19, 14]),
        10 => matches!(slots, [13, 14 | 19, 19, 19]),
        11 => matches!(slots, [13, 19, 19, 14 | 19]),
        13 => matches!(slots, [13, 19, 19, 14]),
        14 => slots == [13, 19, 19, 19, 19],
        15 => slots == [19],
        16 => matches!(
            slots,
            [] | [13, 14] | [13, 14, 19, 14, 19] | [13, 19, 14] | [13, 26, 14]
        ),
        17 => slots == [17, 18],
        18 => slots == [17, 18, 20],
        _ => false,
    }
}

fn hints(package: &Package) -> Vec<(u32, [u8; 8])> {
    let presentation = package.presentation().unwrap();
    presentation
        .slides()
        .unwrap()
        .iter()
        .map(|slide| {
            let atom = slide.record().find_child(RecordType::SlideAtom).unwrap();
            let geometry = u32::from_le_bytes(atom.data[..4].try_into().unwrap());
            let slots: [u8; 8] = atom.data[4..12].try_into().unwrap();
            assert!(
                valid(geometry, &slots),
                "slide {}: kind {geometry}, slots {slots:?}",
                slide.slide_number()
            );
            (geometry, slots)
        })
        .collect()
}

#[test]
fn layouts_order_slots_and_report_a_missing_title() {
    let layouts = [
        (LayoutRole::Title, vec![P::SubTitle, P::CenterTitle]),
        (LayoutRole::TitleAndContent, vec![P::Object, P::Title]),
        (LayoutRole::TwoContent, vec![P::Object, P::Body, P::Title]),
        (LayoutRole::TitleAndContent, vec![P::Body]),
        (LayoutRole::Title, vec![P::Title, P::Body]),
    ];
    let mut master = Master::default();
    let mut slides = Vec::new();
    for (index, (role, kinds)) in layouts.into_iter().enumerate() {
        let shapes = kinds
            .into_iter()
            .enumerate()
            .map(|(n, kind)| {
                let mut shape = Shape::new(2 + n as u32, ShapeKind::Shape { text_box: false });
                shape.placeholder = Some(Placeholder {
                    kind,
                    index: n as u32,
                });
                shape.xfrm = Some(Xfrm {
                    x: (n as i64) * 914400,
                    cx: 914400,
                    cy: 457200,
                    ..Default::default()
                });
                shape
            })
            .collect();
        master.layouts.push(Layout {
            name: None,
            role,
            shapes,
            background: None,
            hide_master_shapes: false,
        });
        slides.push(Slide {
            layout: Some(index),
            ..Default::default()
        });
    }
    let source = authoring::write(&Deck {
        masters: vec![master],
        slides,
        ..Default::default()
    })
    .unwrap();
    let converted = litchi_convert::slide::pptx_to_ppt(&source, &Options::new()).unwrap();
    assert_eq!(
        hints(&converted.output),
        [
            (0, [15, 16, 0, 0, 0, 0, 0, 0]),
            (1, [13, 19, 0, 0, 0, 0, 0, 0]),
            (8, [13, 19, 14, 0, 0, 0, 0, 0]),
            (16, [0; 8]),
            (1, [13, 14, 0, 0, 0, 0, 0, 0]),
        ]
    );
    assert!(
        converted
            .report
            .findings_in(Category::MastersLayouts)
            .any(|f| f.reason == Reason::Approximated)
    );
}

#[test]
#[ignore = "requires a directory of converted PPT corpus files"]
fn every_converted_corpus_slide_has_valid_layout_hints() {
    let dir = std::env::var_os("LITCHI_PPT_LAYOUT_CORPUS").expect("set LITCHI_PPT_LAYOUT_CORPUS");
    let mut files = 0;
    let mut slides = 0;
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        if path.extension().is_some_and(|ext| ext == "ppt") {
            let package = Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
            slides += hints(&package).len();
            files += 1;
        }
    }
    assert!(files > 0 && slides > 0);
    eprintln!("Validated {slides} slide layouts in {files} presentations");
}
