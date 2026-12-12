#![no_main]

//! Office and OpenDocument packages whose ZIP framing disagrees with itself,
//! opened, read, published and converted through the facade and read by each
//! format's package reader under limits placed at the declared sizes.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;
#[path = "structure/contract.rs"]
mod contract;
#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/zip.rs"]
mod zip;

use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use litchi::{Code, FileFormat, OpenOptions, open_bytes_with};
use zip::{Member, Plan};

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

const SAMPLES: &[(FileFormat, FileFormat, &[u8])] = &[
    (
        FileFormat::Docx,
        FileFormat::Doc,
        include_bytes!("../../../../test-data/ooxml/docx/documentProperties.docx"),
    ),
    (
        FileFormat::Xlsx,
        FileFormat::Xls,
        include_bytes!("../../../../test-data/ooxml/xlsx/SimpleNormal.xlsx"),
    ),
    (
        FileFormat::Xlsb,
        FileFormat::Xlsx,
        include_bytes!("../../../../test-data/ooxml/xlsb/Simple.xlsb"),
    ),
    (
        FileFormat::Pptx,
        FileFormat::Ppt,
        include_bytes!("../../../../test-data/ooxml/pptx/sample.pptx"),
    ),
    (
        FileFormat::Odt,
        FileFormat::Docx,
        include_bytes!("../../../../test-data/odf/corpus/writer-table.odt"),
    ),
    (
        FileFormat::Ods,
        FileFormat::Xlsx,
        include_bytes!("../../../../test-data/odf/corpus/calc-formulas.ods"),
    ),
    (
        FileFormat::Odp,
        FileFormat::Pptx,
        include_bytes!("../../../../test-data/odf/corpus/impress-basic.odp"),
    ),
];

fn is_odf(format: FileFormat) -> bool {
    matches!(format, FileFormat::Odt | FileFormat::Ods | FileFormat::Odp)
}

/// Facade options whose member-count and expanded-size limits sit at the
/// archive's declared values plus `slack`.
fn options(format: FileFormat, members: usize, expanded: u64, slack: i64) -> Option<OpenOptions> {
    let count = members.checked_add_signed(slack as isize)?;
    let total = expanded.checked_add_signed(slack)?;
    Some(if is_odf(format) {
        let limits = litchi::odf_common::SourceLimits::builder()
            .max_members(count)
            .ok()?
            .max_aggregate_bytes(total)
            .ok()?
            .build()
            .ok()?;
        OpenOptions::new().odf_options(litchi::odf_common::OpenOptions::new().source_limits(limits))
    } else {
        let limits = litchi::opc::SourceLimits::builder()
            .max_members(count)
            .ok()?
            .max_archive_total_entries(count)
            .ok()?
            // Part and relationship-part ceilings may not exceed the member
            // ceiling, so they follow it down.
            .max_parts(count)
            .ok()?
            .max_relationship_parts(count)
            .ok()?
            .max_aggregate_bytes(total)
            .ok()?
            .build()
            .ok()?;
        OpenOptions::new().ooxml_limits(limits)
    })
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let Ok(&(format, sibling, source)) = u.choose(SAMPLES) else {
        return;
    };
    let mut members = zip::members(source).expect("sample archives are consistent");
    let (Ok(padding), Ok(ratio), Ok(nest)) = (
        u.int_in_range(0..=48usize),
        u.int_in_range(0..=(1usize << 20)),
        u.ratio(1, 4),
    ) else {
        return;
    };
    // Extra members go after the members a reader identifies the format by.
    if ratio > 0 {
        members.push(zip::ratio_member("customXml/ratio.xml", ratio));
    }
    if nest {
        let Ok(inner) = Plan::arbitrary(&mut u, 2, 2) else {
            return;
        };
        members.push(Member::stored("customXml/nested.zip", &zip::nested(&inner)));
    }
    members.extend(zip::padding(padding));
    let Ok(plan) = Plan::arbitrary(&mut u, members.len(), 3) else {
        return;
    };
    let Ok(slack) = u.int_in_range(-1i64..=1) else {
        return;
    };
    let bytes = zip::build(&members, &plan);
    let expanded: u64 = members.iter().map(|m| m.expanded).sum();
    let bound = (64 << 20) + 32 * (bytes.len() + expanded as usize);
    budget::within(bound, "framing", || {
        let Some(options) = options(format, members.len(), expanded, slack) else {
            assert!(
                slack < 0,
                "limits at the declared {format:?} members refused"
            );
            return;
        };
        let opened = contract::facade(&bytes, &options, sibling);
        if plan.is_clean() && slack < 0 {
            // One fewer member or expanded byte than the archive declares.
            let error = open_bytes_with(bytes.as_slice(), &options).err();
            assert_eq!(error.map(|e| e.code()), Some(Code::LimitExceeded));
        }
        if plan.is_clean() && slack >= 0 {
            assert!(opened, "clean {format:?} archive refused at its own limits");
        }
        let _ = contract::format_reader(&bytes, format);
    });
});
