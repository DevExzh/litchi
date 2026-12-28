//! Public getter and selector projections frozen from an independent reader.
//! Include absent properties and error codes, so a default transform becoming
//! visible or a previously readable frame disappearing changes the digest.
#![cfg(all(
    feature = "pptx",
    feature = "markdown",
    feature = "encryption",
    feature = "equation"
))]

use litchi_ops::{Key, OpenOptions, SourceMode, open_bytes_with, props};
use sha2::{Digest, Sha256};
use std::collections::BTreeMap;
use std::path::Path;

// Observe physical IDs independently of the outline parser. Each node
// receives the same unique label in a separate edit of the original deck.
fn edited_ids(bytes: &[u8]) -> Vec<(String, String)> {
    use quick_xml::events::Event;
    let package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let mut result = Vec::new();
    for part in package.iter_parts() {
        let name = part.partname();
        if !name.as_str().starts_with("/ppt/diagrams/data") || !name.as_str().ends_with(".xml") {
            continue;
        }
        let mut reader = quick_xml::Reader::from_reader(package.get_part(name).unwrap().blob());
        let mut point = None;
        loop {
            match reader.read_event().unwrap() {
                Event::Start(tag) if tag.local_name().as_ref() == b"pt" => {
                    point = tag
                        .try_get_attribute("modelId")
                        .unwrap()
                        .map(|id| String::from_utf8_lossy(&id.value).into_owned());
                },
                Event::End(tag) if tag.local_name().as_ref() == b"pt" => point = None,
                Event::Text(text) if text.as_ref() == MARK.as_bytes() => {
                    if let Some(id) = point.as_ref() {
                        result.push((name.as_str().to_owned(), id.clone()));
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
    }
    result.sort();
    result
}
const MARK: &str = "PhysicalPointForSelectionCheck";

fn projection(bytes: &[u8]) -> String {
    let mut hash = Sha256::new();
    let mut record = |item: &dyn std::fmt::Debug| {
        hash.update(format!("{item:?}\n").as_bytes());
    };
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = match open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)) {
            Ok(file) => file,
            Err(e) => {
                record(&e.code());
                continue;
            },
        };
        for selector in [
            "shape",
            "placeholder",
            "picture",
            "group",
            "connector",
            "table",
            "tr",
            "tc",
            "smartart",
            "node",
            "run",
            "paragraph",
            "chart",
            "series",
            "shape[rotation=0]",
            "shape[flipH=false]",
            "shape[flipV=false]",
            "table[rows=3]",
            "table[cols=4]",
            "table[style]",
            "table[style=medium2-accent1]",
            "table[style=medium2-accent2]",
        ] {
            record(&selector);
            let selected = match file.query(selector) {
                Ok(nodes) => nodes,
                Err(e) => {
                    record(&e.code());
                    continue;
                },
            };
            for (index, node) in selected.enumerate() {
                let node = match node {
                    Ok(node) => node,
                    Err(e) => {
                        record(&e.code());
                        continue;
                    },
                };
                let path = node.positional_path().to_string();
                record(&path);
                if selector.contains('[') {
                    continue;
                }
                if selector == "node" {
                    record(&node.view().text().map_err(|e| e.code()));
                    let edited = file
                        .set(path.as_str(), props! {Key::wire("text")=>MARK})
                        .and_then(|out| out.to_bytes())
                        .map_err(|e| e.code());
                    record(&edited.map(|bytes| edited_ids(&bytes)));
                }
                // Keep the original registry domain, including absent
                // entries, independently of new setter registrations.
                let fields: &[&str] = match selector {
                    "shape" => &[
                        "name",
                        "phType",
                        "alt",
                        "isTitle",
                        "x",
                        "y",
                        "width",
                        "height",
                        "font",
                        "font.latin",
                        "font.ea",
                        "font.cs",
                        "size",
                        "bold",
                        "italic",
                        "cap",
                        "underline",
                        "strike",
                        "highlight",
                        "spacing",
                        "color",
                        "flipH",
                        "flipV",
                        "zorder",
                        "rotation",
                        "align",
                        "lineSpacing",
                        "spaceBefore",
                        "spaceAfter",
                        "indent",
                        "marginLeft",
                        "marginRight",
                        "direction",
                        "link",
                        "tooltip",
                        "list",
                        "fill",
                        "line",
                        "lineWidth",
                        "geometry",
                    ],
                    "placeholder" => &[
                        "name",
                        "phType",
                        "alt",
                        "isTitle",
                        "x",
                        "y",
                        "width",
                        "height",
                        "font",
                        "font.latin",
                        "font.ea",
                        "font.cs",
                        "size",
                        "bold",
                        "italic",
                        "cap",
                        "underline",
                        "strike",
                        "highlight",
                        "spacing",
                        "color",
                        "flipH",
                        "flipV",
                        "zorder",
                        "rotation",
                        "align",
                        "lineSpacing",
                        "spaceBefore",
                        "spaceAfter",
                        "indent",
                        "marginLeft",
                        "marginRight",
                        "direction",
                        "link",
                        "tooltip",
                        "list",
                        "fill",
                        "line",
                        "lineWidth",
                        "geometry",
                    ],
                    "picture" => &[
                        "name",
                        "alt",
                        "x",
                        "y",
                        "width",
                        "height",
                        "rotation",
                        "flipH",
                        "flipV",
                        "zorder",
                        "link",
                        "tooltip",
                        "crop",
                        "cropLeft",
                        "cropTop",
                        "cropRight",
                        "cropBottom",
                    ],
                    "group" => &[
                        "name", "alt", "x", "y", "width", "height", "rotation", "flipH", "flipV",
                        "zorder", "link", "tooltip",
                    ],
                    "connector" => &[
                        "name", "alt", "x", "y", "width", "height", "rotation", "flipH", "flipV",
                        "zorder",
                    ],
                    "table" => &[
                        "name",
                        "rows",
                        "cols",
                        "style",
                        "firstRow",
                        "lastRow",
                        "firstCol",
                        "lastCol",
                        "bandedRows",
                        "bandedCols",
                        "x",
                        "y",
                        "width",
                        "height",
                        "zorder",
                    ],
                    "tr" => &["height"],
                    "tc" => &[
                        "fill",
                        "valign",
                        "padding.left",
                        "padding.right",
                        "padding.top",
                        "padding.bottom",
                        "colspan",
                        "rowspan",
                        "hmerge",
                        "vmerge",
                    ],
                    "smartart" => &[
                        "name",
                        "x",
                        "y",
                        "width",
                        "height",
                        "zorder",
                        "layout",
                        "layoutId",
                        "nodeCount",
                    ],
                    "node" => &["level"],
                    "run" => &[
                        "font.latin",
                        "font.ea",
                        "font.cs",
                        "size",
                        "bold",
                        "italic",
                        "underline",
                        "strike",
                        "spacing",
                        "baseline",
                        "color",
                        "highlight",
                        "cap",
                        "kern",
                        "lang",
                        "link",
                        "tooltip",
                    ],
                    "paragraph" => &[
                        "align",
                        "level",
                        "indent",
                        "marginLeft",
                        "marginRight",
                        "direction",
                        "lineSpacing",
                        "spaceBefore",
                        "spaceAfter",
                        "size",
                        "list",
                    ],
                    "chart" => &[
                        "name",
                        "alt",
                        "x",
                        "y",
                        "width",
                        "height",
                        "rotation",
                        "flipH",
                        "flipV",
                        "zorder",
                        "chartType",
                        "title",
                        "legend",
                        "categories",
                        "catTitle",
                        "colors",
                        "dataLabels",
                        "labelPos",
                        "varyColors",
                        "gapWidth",
                        "overlap",
                        "holeSize",
                        "firstSliceAngle",
                        "scatterStyle",
                        "radarStyle",
                        "smooth",
                        "explosion",
                        "legend.overlay",
                        "autoTitleDeleted",
                        "axisMin",
                        "axisMax",
                        "majorUnit",
                        "gridlines",
                        "minorGridlines",
                        "comboTypes",
                        "marker",
                        "markerSize",
                        "showMarkers",
                        "lineWidth",
                        "view3d",
                        "increaseColor",
                        "decreaseColor",
                        "totalColor",
                        "binCount",
                        "binSize",
                        "intervalClosed",
                        "overflowBin",
                        "underflowBin",
                        "quartileMethod",
                        "parentLabelLayout",
                    ],
                    "series" => &["name", "values", "categories", "color"],
                    _ => unreachable!(),
                };
                let read = |node: &litchi_ops::node::Node<'_>| {
                    node.view()
                        .format()
                        .map(|format| {
                            let mut name_reference = None;
                            let mut values = format
                                .inspect(|p| {
                                    if p.key() == "nameRef" {
                                        name_reference = Some(p.to_string());
                                    }
                                })
                                .filter(|p| fields.contains(&p.key()))
                                .map(|p| (p.key().to_owned(), p.to_string()))
                                .collect::<BTreeMap<_, _>>();
                            // The frozen reader reported the formula of a
                            // series name that refers to a cell. The name is
                            // now the cached text, and `nameRef` the formula.
                            if let Some(reference) = name_reference
                                && fields.contains(&"values")
                            {
                                let text = values.insert("name".into(), reference.clone());
                                assert_ne!(text, Some(reference), "{path}");
                            }
                            // The frozen reader reported only root stacking
                            // positions. Check the new group-local positions
                            // directly against the parent's document order.
                            if fields.contains(&"zorder")
                                && let Some((parent, _)) = path.rsplit_once('/')
                                && parent.contains("/group[")
                            {
                                let group = file.get(parent).expect("readable parent group");
                                let index = group
                                    .children()
                                    .position(|child| {
                                        child.unwrap().positional_path().to_string() == path
                                    })
                                    .expect("group contains the queried drawing");
                                assert_eq!(
                                    values.remove("zorder"),
                                    Some((index + 1).to_string()),
                                    "{path}"
                                );
                            }
                            values
                        })
                        .map_err(|e| e.code())
                };
                record(&read(&node));
                if index == 0 {
                    record(
                        &file
                            .get(path.as_str())
                            .map_err(|e| e.code())
                            .and_then(|n| read(&n)),
                    );
                }
            }
        }
    }
    hash.finalize().iter().map(|b| format!("{b:02x}")).collect()
}

fn check(root: &Path, external: bool) {
    let expected: BTreeMap<String, String> =
        serde_json::from_str(include_str!("golden/pptx_queries.json")).unwrap();
    let mut checked = 0;
    let mut differences = Vec::new();
    for (name, digest) in expected {
        let tracked = name.starts_with("test-data/") || name.starts_with("crates/");
        if tracked == external {
            continue;
        }
        let bytes = std::fs::read(root.join(&name)).unwrap_or_else(|e| panic!("{name}: {e}"));
        if projection(&bytes) != digest {
            differences.push(name);
        }
        checked += 1;
    }
    assert!(differences.is_empty(), "{differences:?}");
    assert_eq!(checked, if external { 3161 } else { 100 });
}

#[test]
fn tracked_getters_and_queries_keep_their_results() {
    check(&Path::new(env!("CARGO_MANIFEST_DIR")).join("../.."), false);
}

#[test]
#[ignore = "requires the external PowerPoint producer and spelling corpus"]
fn producer_and_spelling_queries_keep_their_results() {
    let root = std::env::var_os("LITCHI_PPTX_READ_CORPUS")
        .expect("set LITCHI_PPTX_READ_CORPUS to the external corpus root");
    check(Path::new(&root), true);
}

#[path = "pptx_projection_compatibility/attribute.rs"]
mod attribute;

fn check_attribute_spellings(root: &Path, external: bool) {
    let cases: Vec<[String; 8]> =
        serde_json::from_str(include_str!("golden/pptx_scalar_spellings.json")).unwrap();
    let mut checked = 0;
    let mut changed = Vec::new();
    for deck in cases.chunk_by(|a, b| a[0] == b[0]) {
        let file = &deck[0][0];
        if file.starts_with("gov/") != external {
            continue;
        }
        let input = std::fs::read(root.join(file)).unwrap_or_else(|e| panic!("{file}: {e}"));
        let package = litchi_opc::OpcPackage::from_bytes(&input, Default::default()).unwrap();
        for [_, part, tag, key, value, whitespace, entity, unicode] in deck {
            let observed = attribute::variants(package.clone(), part, tag, key, value);
            for (i, (old, new)) in [whitespace, entity, unicode]
                .into_iter()
                .zip(observed)
                .enumerate()
            {
                if *old != new {
                    changed.push(format!("{file} {part} {tag}@{key} spelling {i}"));
                }
            }
            checked += 1;
        }
    }
    assert!(changed.is_empty(), "{changed:?}");
    assert_eq!(checked, if external { 109 } else { 561 });
}

#[test]
fn numeric_and_boolean_spelling_variants_keep_their_projection_and_edit_targets() {
    check_attribute_spellings(&Path::new(env!("CARGO_MANIFEST_DIR")).join("../.."), false);
}

#[test]
#[ignore = "requires original external PowerPoint producer decks"]
fn additional_producer_attribute_spellings_keep_their_projection_and_edit_targets() {
    let root = std::env::var_os("LITCHI_PPTX_READ_CORPUS")
        .expect("set LITCHI_PPTX_READ_CORPUS to the external corpus root");
    check_attribute_spellings(Path::new(&root), true);
}
