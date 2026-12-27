//! Freeze native PowerPoint readers and the existing unified read surface.
//! Each entry is the SHA-256 of an ordered stream of public values. The
//! per-deck lists identify the fields actually returned by each getter.
//! Additive fields have their own independent write and readback tests.
//! Regenerate value hashes with `LITCHI_BLESS=1` after reviewing a change.
#![cfg(all(
    feature = "pptx",
    feature = "markdown",
    feature = "encryption",
    feature = "equation"
))]
use litchi_core::OwnedSource;
use litchi_drawingml::diagram::edit::{Limits, Outline};
use litchi_ops::{File, OpenOptions, SourceMode, markdown::ToMarkdown, open_bytes_with};
use litchi_pptx as pptx;
use pptx::shape::{Shape, owned::Scene};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};
use std::{
    collections::{BTreeMap, BTreeSet},
    fmt::Debug,
    path::Path,
    sync::Arc,
};

/// The ordered mask sequence is separate from the value hashes. A field
/// that disappears or changes value still fails the comparison.
struct Fields<'a> {
    masks: &'a Value,
    order: std::slice::Iter<'a, Value>,
    themes: std::slice::Iter<'a, Value>,
}

impl<'a> Fields<'a> {
    fn new(saved: &'a Value) -> Self {
        Self {
            masks: &saved["masks"],
            order: saved["order"].as_array().unwrap().iter(),
            themes: saved["themes"].as_array().unwrap().iter(),
        }
    }

    fn had_theme<T>(&mut self, result: &litchi_ops::Result<T>) -> bool {
        let expected = self.themes.next().unwrap();
        let observed = result.as_ref().err().map(|e| e.code().as_str());
        assert_eq!(
            observed,
            expected.as_str(),
            "theme availability or error code changed"
        );
        result.is_ok()
    }

    fn project(&mut self, map: &mut BTreeMap<String, String>) {
        let mask = self.order.next().unwrap().as_u64().unwrap() as usize;
        let keys = self.masks[mask].as_array().unwrap();
        map.retain(|key, _| keys.iter().any(|v| v == key.as_str()));
    }

    fn finish(&mut self, name: &str) {
        assert!(
            self.order.next().is_none() && self.themes.next().is_none(),
            "{name} lost a read target"
        );
    }
}

#[derive(Default)]
struct Readings(BTreeMap<&'static str, Sha256>);

impl Readings {
    fn record(&mut self, key: &'static str, value: impl Debug) {
        let stream = self.0.entry(key).or_default();
        let bytes = format!("{value:?}");
        stream.update((bytes.len() as u64).to_le_bytes());
        stream.update(bytes.as_bytes());
    }
    fn finish(self) -> Value {
        let values: BTreeMap<_, _> = self
            .0
            .into_iter()
            .map(|(k, h)| {
                use std::fmt::Write as _;
                let mut hex = String::with_capacity(64);
                for byte in h.finalize() {
                    write!(&mut hex, "{byte:02x}").unwrap();
                }
                (k, hex)
            })
            .collect();
        json!(values)
    }
    fn scene(&mut self, scene: &Scene) {
        self.record("shapes", scene.len());
        for handle in scene.iter() {
            let v = handle.view();
            self.record(
                "standalone",
                v.self_contained_xml()
                    .map(|xml| Sha256::digest(&xml).to_vec()),
            );
            self.record(
                "shapes",
                (
                    std::mem::discriminant(&v),
                    handle.parent().map(|p| p.position().get()),
                    v.id(),
                    v.name(),
                    v.text(),
                    v.bounds(),
                    v.placeholder(),
                    v.description(),
                    v.title(),
                    v.hidden(),
                    v.transform(),
                ),
            );
            self.record(
                "bodies",
                v.text_body()
                    .map(|body| body.map(|b| (b.text(), b.properties, b.paragraphs))),
            );
            self.record(
                "textIndex",
                v.common().read_text_index().map(|index| {
                    index.map(|i| {
                        (0..i.paragraph_count())
                            .map(|p| (0..).map_while(|r| i.text_run(p, r)).collect::<Vec<_>>())
                            .collect::<Vec<_>>()
                    })
                }),
            );
            if let Shape::Table(_) = v {
                let table = handle.table();
                self.record("table", table.as_ref().err());
                if let Ok(t) = table {
                    self.record(
                        "table",
                        (
                            t.row_count(),
                            t.column_count(),
                            t.properties(),
                            t.grid_columns(),
                            t.row_cell_counts(),
                        ),
                    );
                    let rows = t.rows();
                    self.record("rows", rows.as_ref().err());
                    if let Ok(rows) = rows {
                        for row in rows {
                            self.record("rows", (row.height(), row.cell_count()));
                            let cells = row.cells();
                            self.record("cells", cells.as_ref().err());
                            if let Ok(cells) = cells {
                                for cell in cells {
                                    self.record(
                                        "cells",
                                        (
                                            cell.text(),
                                            cell.fill(),
                                            cell.properties()
                                                .map(|p| (p.fill, p.anchor, p.margins)),
                                        ),
                                    );
                                    self.record(
                                        "cellBody",
                                        cell.text_body().map(|b| {
                                            b.map(|x| (x.text(), x.properties, x.paragraphs))
                                        }),
                                    );
                                }
                            }
                        }
                    }
                }
            }
        }
    }
    fn source(&mut self, src: &[u8]) -> pptx::Result<()> {
        let p = pptx::source::Package::from_read_at(Arc::new(OwnedSource::new(src.to_vec())))?;
        let pres = p.presentation()?;
        self.record("native", pres.slide_count()?);
        for i in 0..pres.slide_count()? {
            let slide = match pres.slide(i) {
                Err(e) => {
                    self.record("native", e);
                    continue;
                },
                Ok(s) => s,
            };
            let text = slide
                .text_with_line_breaks()
                .map(|t| (t.text, t.name, t.line_breaks));
            self.record(
                "slide",
                (slide.text(), slide.text_and_name(), text, slide.is_hidden()),
            );
            match slide.scene() {
                Ok(sc) => {
                    self.scene(&sc);
                    for view in sc.views() {
                        if let Shape::Diagram(_) = view {
                            let payload = pptx::shape::raw::payload(view);
                            self.record("diagram", payload.as_ref().err());
                            if let Ok(Some(payload)) = payload {
                                self.record(
                                    "diagram",
                                    payload.relationship_id().map(|id| {
                                        slide.diagram_xml(&id).map(|d| {
                                            d.map(|data| Outline::read(&data, &Limits::default()))
                                        })
                                    }),
                                );
                            }
                        }
                    }
                },
                Err(e) => self.record("shapes", e),
            }
            self.record(
                "notes",
                slide.notes().map(|n| {
                    n.map(|n| {
                        (
                            n.text().map(String::from),
                            n.scene()
                                .views()
                                .map(|v| {
                                    (
                                        v.id(),
                                        v.name().map(String::from),
                                        v.text().map(String::from),
                                    )
                                })
                                .collect::<Vec<_>>(),
                        )
                    })
                }),
            );
        }
        Ok(())
    }
    fn eager(&mut self, src: &[u8]) -> pptx::Result<()> {
        let p = pptx::Package::from_bytes(src)?;
        self.record("theme", p.theme());
        self.record("ink", p.ink_actions().map(|actions| actions.len()));
        let pres = p.presentation()?;
        self.record("ink", pres.ink_actions().map(|actions| actions.len()));
        self.record(
            "overrides",
            pres.slide_layouts().map(|layouts| {
                layouts
                    .iter()
                    .map(|layout| layout.theme_override())
                    .collect::<Vec<_>>()
            }),
        );

        self.record(
            "presentation",
            (pres.slide_size(), pres.slide_count(), pres.text()),
        );
        self.record(
            "notesGraph",
            p.notes().map(|g| {
                g.map(|g| {
                    g.slides()
                        .iter()
                        .map(|sl| sl.text(pptx::notes::Limits::DEFAULT))
                        .collect::<Vec<_>>()
                })
            }),
        );
        for s in pres.slides()? {
            // The original relationship map has no defined iteration order.
            self.record(
                "eagerCharts",
                s.charts().map(|cs| {
                    let mut charts = cs
                        .into_iter()
                        .map(|c| format!("{:?}", c.chart_info()))
                        .collect::<Vec<_>>();
                    charts.sort();
                    charts
                }),
            );
            if let Ok(sc) = s.scene() {
                for v in sc.views() {
                    if let Shape::Diagram(_) = v
                        && let Ok(Some(p)) = pptx::shape::raw::payload(v)
                    {
                        self.record(
                            "eagerDiagram",
                            p.relationship_id().map(|id| {
                                s.diagram_xml(&id).map(|data| {
                                    data.map(|data| Outline::read(data, &Limits::default()))
                                })
                            }),
                        );
                    }
                }
            }
            self.record(
                "eagerSlides",
                (
                    s.name(),
                    s.text(),
                    s.notes().map(|n| n.map(|n| n.text().map(String::from))),
                ),
            );
            self.record(
                "eagerShapes",
                s.scene().map(|sc| {
                    sc.views()
                        .map(|v| {
                            (
                                v.id(),
                                v.name().map(String::from),
                                v.text().map(String::from),
                                v.bounds(),
                            )
                        })
                        .collect::<Vec<_>>()
                }),
            );
        }
        Ok(())
    }
    fn direct(&mut self, src: &[u8]) -> pptx::Result<()> {
        let p =
            pptx::SourceBackedPresentation::from_read_at(Arc::new(OwnedSource::new(src.to_vec())))?;
        self.record("sourceTheme", p.theme());
        self.record("direct", (p.slide_count(), p.slide_size()));
        for sl in p.slides() {
            self.record(
                "charts",
                sl.charts().map(|cs| {
                    cs.iter()
                        .map(|c| (c.kind(), c.title().map(String::from), c.has_legend()))
                        .collect::<Vec<_>>()
                }),
            );
            self.record(
                "directText",
                (
                    sl.text(),
                    sl.text_and_name(),
                    sl.text_with_line_breaks()
                        .map(|t| (t.text, t.name, t.line_breaks)),
                    sl.authored_name(),
                    sl.is_hidden(),
                ),
            );
            self.record(
                "directNotes",
                sl.notes().map(|n| {
                    n.map(|n| {
                        (
                            n.text().map(String::from),
                            n.scene()
                                .views()
                                .map(|v| {
                                    (
                                        v.id(),
                                        v.name().map(String::from),
                                        v.text().map(String::from),
                                    )
                                })
                                .collect::<Vec<_>>(),
                        )
                    })
                }),
            );
            self.record(
                "directScene",
                sl.scene().map(|sc| {
                    sc.views()
                        .map(|v| {
                            (
                                v.id(),
                                v.name().map(String::from),
                                v.text().map(String::from),
                                v.bounds(),
                            )
                        })
                        .collect::<Vec<_>>()
                }),
            );
        }
        Ok(())
    }
    fn tree(&mut self, file: &File, fields: &mut Fields<'_>) {
        let mut pending = vec!["/".to_owned(), "/theme".to_owned()];
        let mut seen = BTreeSet::new();
        while let Some(path) = pending.pop() {
            if !seen.insert(path.clone()) {
                continue;
            }
            let result = file.get(path.as_str());
            // The optional theme used to be unavailable on some producers.
            // Its absence is distinct from an empty set of format values.
            if path == "/theme" && !fields.had_theme(&result) {
                continue;
            }
            let node = match result {
                Ok(node) => node,
                Err(e) => {
                    self.record("get", (&path, e.code()));
                    continue;
                },
            };
            let kind = node.kind().as_str();
            let view = node.view();
            self.record(
                "get",
                (
                    &path,
                    kind,
                    node.path().to_string(),
                    view.text().map_err(|e| e.code()),
                ),
            );
            let values = view
                .format()
                .map(|v| {
                    let mut map = v
                        .map(|p| (p.key().to_string(), p.to_string()))
                        .collect::<BTreeMap<_, _>>();
                    // The frozen reader reported the formula of a series name
                    // that refers to a cell. The name is now the cached text,
                    // and `nameRef` the formula.
                    if kind == "series"
                        && let Some(reference) = map.get("nameRef").cloned()
                    {
                        let text = map.insert("name".into(), reference.clone());
                        assert_ne!(text, Some(reference), "{path}");
                    }
                    fields.project(&mut map);
                    map
                })
                .map_err(|e| e.code());
            self.record("format", (&path, values));
            for child in node.children() {
                match child {
                    Ok(child) => pending.push(child.positional_path().to_string()),
                    Err(e) => self.record("children", (&path, e.code())),
                }
            }
            let descendants: &[&str] = match kind {
                "slide" => &[
                    "notes",
                    "comment",
                    "modernComment",
                    "placeholder",
                    "equation",
                ],
                "modernComment" => &["reply"],
                "table" => &["col"],
                "notes" | "tc" => &["paragraph"],
                "shape" | "run" => &["hyperlink"],
                _ => &[],
            };
            for child in descendants {
                for n in 1.. {
                    let location = format!("{path}/{child}[{n}]");
                    if file.get(location.as_str()).is_err() {
                        break;
                    }
                    pending.push(location);
                    if matches!(*child, "notes" | "hyperlink") {
                        break;
                    }
                }
            }
        }
    }
    fn read(&mut self, src: &[u8], fields: &mut Fields<'_>) {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            match open_bytes_with(src.to_vec(), &OpenOptions::new().source_mode(mode)) {
                Err(e) => self.record("open", (mode, e.code())),
                Ok(f) => {
                    self.record("open", (mode, f.format()));
                    self.record("text", f.text().map_err(|e| e.code()));
                    self.record("markdown", f.to_markdown().map_err(|e| e.code()));
                    self.record("metadata", f.metadata().map_err(|e| e.code()));
                    self.tree(&f, fields);
                },
            }
        }
        let direct = self.direct(src);
        let source = self.source(src);
        let eager = self.eager(src);
        self.record("owners", (direct, source, eager));
    }
}

fn checked_read(bytes: &[u8], name: &str, golden: &Value) -> Value {
    let mut readings = Readings::default();
    let mut fields = Fields::new(&golden["fields"][name]);
    readings.read(bytes, &mut fields);
    fields.finish(name);
    readings.finish()
}

fn collect(dir: &Path, root: &Path, golden: &Value, cases: &mut BTreeMap<String, Value>) {
    for entry in std::fs::read_dir(dir).unwrap() {
        let entry = entry.unwrap();
        let path = entry.path();
        if entry.file_type().unwrap().is_dir() {
            collect(&path, root, golden, cases);
        } else if path
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("pptx"))
        {
            let mut bytes = std::fs::read(&path).unwrap();
            if path.ends_with("powerpoint-encrypted.pptx") {
                bytes = litchi_crypto::ooxml::open(
                    bytes,
                    "OfficeFixture42!",
                    &litchi_crypto::ooxml::Limits::default(),
                )
                .unwrap()
                .bytes()
                .to_vec();
            }

            let name = path
                .strip_prefix(root)
                .unwrap()
                .to_str()
                .unwrap()
                .replace('\\', "/");
            let hashes = checked_read(&bytes, &name, golden);
            cases.insert(name, hashes);
        }
    }
}

#[test]
fn existing_presentation_reads_match_the_frozen_fixture_values() {
    let golden: Value = serde_json::from_str(include_str!("golden/pptx_read.json")).unwrap();
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let mut cases = BTreeMap::new();
    collect(&root, &root, &golden, &mut cases);
    let actual = json!(cases);
    let expected = &golden["decks"];
    if std::env::var("LITCHI_BLESS").as_deref() == Ok("1") {
        // Only refresh the values of existing getters. Keep the field masks,
        // visit order and theme availability independent of the new results.
        let keys = |value: &Value| {
            value
                .as_object()
                .unwrap()
                .keys()
                .cloned()
                .collect::<BTreeSet<_>>()
        };
        assert_eq!(keys(&actual), keys(expected));
        for (name, values) in &cases {
            assert_eq!(keys(values), keys(&expected[name]), "{name}");
        }
        let decks = serde_json::to_string_pretty(&actual)
            .unwrap()
            .replace('\n', "\n  ");
        let fields = golden["fields"]
            .as_object()
            .unwrap()
            .iter()
            .map(|(name, values)| format!("    {}: {values}", json!(name)))
            .collect::<Vec<_>>()
            .join(",\n");
        let output = format!("{{\n  \"decks\": {decks},\n  \"fields\": {{\n{fields}\n  }}\n}}\n");
        let target = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/golden/pptx_read.json");
        std::fs::write(target, output).unwrap();
        return;
    }
    let mut differences = Vec::new();
    for (name, results) in cases {
        for (api, hash) in results.as_object().unwrap() {
            if *hash != expected[&name][api] {
                differences.push(format!("{name} {api}"));
            }
        }
    }
    assert!(differences.is_empty(), "{differences:#?}");
    assert!(actual == *expected, "fixture or API missing");
}

/// The external corpus contains all the decks whose namespace URIs were
/// encoded and the original GovDocs1 decks with color or theme differences.
/// The directory holding those two collections is supplied at test time.
fn check_corpus(directory: &str, golden: &str, count: usize) {
    let root = std::env::var_os("LITCHI_PPTX_READ_CORPUS")
        .expect("set LITCHI_PPTX_READ_CORPUS to the corpus directory");
    let root = Path::new(&root).join(directory);
    let golden: Value = serde_json::from_str(golden).unwrap();
    let decks = golden["decks"].as_object().unwrap();
    assert_eq!(decks.len(), count);
    for (name, expected) in decks {
        let bytes = std::fs::read(root.join(name)).unwrap_or_else(|e| panic!("{name}: {e}"));
        let observed = checked_read(&bytes, name, &golden);
        assert_eq!(&observed, expected, "{name}");
    }
}

#[test]
#[ignore = "requires the encoded PowerPoint XML corpus"]
fn encoded_declarations_match_the_lexical_readers() {
    check_corpus(
        "encoded",
        include_str!("golden/pptx_encoded_read.json"),
        425,
    );
}

#[test]
#[ignore = "requires the original GovDocs1 presentation corpus"]
fn producer_paints_and_themes_match_the_document_readers() {
    check_corpus("gov", include_str!("golden/pptx_govdocs_read.json"), 27);
}

#[test]
#[ignore = "requires the original GovDocs1 presentation corpus"]
fn an_unrelated_theme_override_is_preserved_during_a_color_edit() {
    let dir = std::env::var_os("LITCHI_PPTX_READ_CORPUS").unwrap();
    let bytes = std::fs::read(Path::new(&dir).join("gov/598937.pptx")).unwrap();
    let override_name = litchi_opc::PackURI::new("/ppt/theme/themeOverride1.xml").unwrap();
    let before = pptx::Package::from_bytes(&bytes).unwrap();
    let theme = pptx::shape::theme::presentation_theme(before.opc().unwrap())
        .unwrap()
        .unwrap();
    let original = before
        .opc()
        .unwrap()
        .get_part(&override_name)
        .unwrap()
        .blob();
    assert!(
        before.presentation().unwrap().slide_layouts().unwrap()[0]
            .theme_override()
            .is_err()
    );
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode)).unwrap();
        let edited = file
            .set(
                "/",
                litchi_ops::props! {litchi_ops::Key::wire("theme.color.accent1")=>"336699"},
            )
            .unwrap();
        let result = pptx::Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
        let opc = result.opc().unwrap();
        assert_eq!(opc.get_part(&override_name).unwrap().blob(), original);
        assert!(
            result.presentation().unwrap().slide_layouts().unwrap()[0]
                .theme_override()
                .is_err()
        );
        let model = litchi_drawingml::theme::codec::read_for_edit(
            opc.get_part(&theme).unwrap().blob(),
            Default::default(),
        )
        .unwrap();
        assert_eq!(
            model.colors.color(litchi_drawingml::theme::Slot::Accent1),
            Some(&litchi_drawingml::theme::Color::rgb("336699").unwrap())
        );
    }
}

#[path = "pptx_read_compatibility/spellings.rs"]
mod spellings;
