//! The embedded files that may travel with the stories: one document of a
//! known kind, without macros, without a further file inside it, and without
//! a reference to anything outside it but an ordinary link.
use litchi_docx::ImageFormat;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, Relationship};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};

const ZIP: &[u8] = b"PK\x03\x04";
const COMPOUND: &[u8] = b"\xd0\xcf\x11\xe0";

// Extension, content type, root element and its namespaces.
type Main = (&'static str, &'static str, &'static str, [&'static str; 2]);
static MAINS: &[Main] = &[
    (
        "docx",
        ct::WML_DOCUMENT_MAIN,
        "document",
        [
            super::super::WORD,
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
        ],
    ),
    (
        "xlsx",
        ct::SML_SHEET_MAIN,
        "workbook",
        [
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "http://purl.oclc.org/ooxml/spreadsheetml/main",
        ],
    ),
    (
        "pptx",
        ct::PML_PRESENTATION_MAIN,
        "presentation",
        [
            "http://schemas.openxmlformats.org/presentationml/2006/main",
            "http://purl.oclc.org/ooxml/presentationml/main",
        ],
    ),
];

pub(super) fn admits(ext: &str, content_type: &str, data: &[u8]) -> bool {
    if !super::super::super::ole::content::matches_type(ext, content_type) {
        return false;
    }
    match MAINS.iter().find(|main| main.0 == ext) {
        Some(main) => package(main, data).is_some(),
        None => compound(ext, data).is_some(),
    }
}

fn compound(ext: &str, data: &[u8]) -> Option<()> {
    let ole = litchi_cfb::OleFile::open_slice(data, Default::default()).ok()?;
    let mut found = false;
    for path in ole.list_streams() {
        if path.iter().any(|name| {
            let name = name.to_ascii_lowercase();
            name.contains("vba")
                || name == "macros"
                // The places where Office keeps a further embedded file.
                || name == "objectpool"
                || name == "package"
                || name.starts_with("mbd")
                || name.ends_with("ole10native")
        }) {
            return None;
        }
        if let [stream] = path.as_slice() {
            found |= matches!(
                (ext, stream.as_str()),
                ("doc", "WordDocument")
                    | ("xls", "Workbook" | "Book")
                    | ("ppt", "PowerPoint Document")
                    | ("bin", "Equation Native")
            );
        }
    }
    found.then_some(())
}

fn package(&(_, expected, root, namespaces): &Main, data: &[u8]) -> Option<()> {
    let limits = litchi_opc::SourceLimits::builder()
        .max_total_part_bytes(64 * 1024 * 1024)
        .and_then(|limits| limits.build())
        .ok()?;
    let pkg = OpcPackage::from_bytes(data, limits).ok()?;
    let main = pkg.main_document_part().ok()?;
    let safe = main.content_type() == expected
        && pkg.rels().iter().all(contained)
        && pkg.iter_parts().all(|part| {
            let own = part.partname() == main.partname();
            (own || pkg
                .get_part(part.partname())
                .is_ok_and(|data| inert(part.content_type(), data.blob())))
                && !part
                    .partname()
                    .as_str()
                    .to_ascii_lowercase()
                    .contains("vba")
                && part.rels().iter().all(contained)
        });
    if !safe {
        return None;
    }
    litchi_opc::validate_source_xml_bytes(main.partname(), main.blob(), Default::default()).ok()?;
    let mut reader = quick_xml::NsReader::from_reader(main.blob());
    loop {
        match reader.read_resolved_event().ok()? {
            (ResolveResult::Bound(Namespace(uri)), Event::Start(tag) | Event::Empty(tag)) => {
                return (tag.local_name().as_ref() == root.as_bytes()
                    && namespaces.iter().any(|name| name.as_bytes() == uri))
                .then_some(());
            },
            (_, Event::Start(_) | Event::Empty(_) | Event::Eof) => return None,
            _ => {},
        }
    }
}

/// Whether a relationship stays in the package without naming a further file
/// or active content, or is a link that only a reader can follow.
fn contained(relationship: &Relationship) -> bool {
    if relationship.is_external() {
        let (kind, target) = (relationship.reltype(), relationship.target_ref());
        return (kind == rt::HYPERLINK || kind.ends_with("/relationships/hyperlink"))
            && super::web_link(target);
    }
    let kind = relationship
        .reltype()
        .rsplit('/')
        .next()
        .unwrap_or_default();
    !["package", "oleobject", "afchunk", "control", "subdocument"]
        .iter()
        .any(|refused| kind.eq_ignore_ascii_case(refused))
        && !kind.to_ascii_lowercase().contains("vba")
        && !kind.to_ascii_lowercase().contains("activex")
}

/// Whether a part beside the main one is markup, a picture or the settings of
/// a printer. Its first bytes must not contradict that.
fn inert(content_type: &str, data: &[u8]) -> bool {
    let kind = content_type.to_ascii_lowercase();
    let markup = !kind.starts_with("image/")
        && (kind.ends_with("+xml") || kind.ends_with("/xml"))
        && !["main+xml", "macro", "vba", "activex", "oleobject"]
            .iter()
            .any(|refused| kind.contains(refused));
    (markup
        || kind == "image/svg+xml" && super::svg::is_contained(data)
        || kind.ends_with(".printersettings")
        || kind.starts_with("image/") && ImageFormat::detect_from_bytes(data).is_some())
        && !data.starts_with(ZIP)
        && !data.starts_with(COMPOUND)
}
