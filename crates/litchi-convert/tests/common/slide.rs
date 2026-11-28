//! Snapshots of PPT and PPTX presentations: slide text in slide order.

use litchi_convert::FileFormat;

use super::{Block, Snapshot, normalize};

/// The snapshot of a PPT or PPTX presentation.
pub(crate) fn snapshot(bytes: &[u8], format: FileFormat) -> Snapshot {
    let texts: Vec<String> = match format {
        FileFormat::Ppt => {
            let package = litchi_ppt::Package::from_bytes(bytes).expect("PPT opens");
            let presentation = package.presentation().expect("PPT presentation");
            presentation
                .slides()
                .expect("PPT slides")
                .iter()
                .map(|slide| slide.text().expect("PPT slide text").to_string())
                .collect()
        },
        FileFormat::Pptx => {
            let package = litchi_pptx::Package::from_bytes(bytes).expect("PPTX opens");
            let presentation = package.presentation().expect("PPTX presentation");
            presentation
                .slides()
                .expect("PPTX slides")
                .iter()
                .map(|slide| slide.text().expect("PPTX slide text"))
                .collect()
        },
        other => panic!("{other:?} is not a presentation format"),
    };
    Snapshot {
        blocks: texts
            .iter()
            .map(|text| Block::Slide(normalize(text)))
            .collect(),
    }
}
