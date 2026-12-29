//! Each example exercises the operation named by its gap. Unusual source
//! records without a small reproducer are listed separately.
use super::*;
use litchi_core::{FileFormat::*, Metadata};
use litchi_ops::{Conformance, CreateOptions, Flavor, Result, capabilities::Subject, open_bytes};

type Operation = (&'static str, &'static str, &'static str);

fn rejected_batch(file: &File, json: &str) -> Result<()> {
    batch(file, json).map(drop)
}

fn creation(fmt: FileFormat, context: &str) -> Result<()> {
    let opts = CreateOptions::new();
    let opts = match context {
        "template" => opts.flavor(Flavor::Template),
        "strict" | "strict-conformance" => opts.conformance(Conformance::Strict),
        "initial-metadata" => opts.metadata(Metadata::default()),
        "noncore-initial-metadata" => opts.metadata(Metadata {
            page_count: Some(1),
            ..Default::default()
        }),
        "unrepresentable-initial-metadata" | "unrepresentable-metadata" => {
            opts.metadata(match fmt {
                Xlsx | Xlsb | Pptx => Metadata {
                    content_type: Some("example".into()),
                    ..Default::default()
                },
                _ => Metadata {
                    identifier: Some("example".into()),
                    ..Default::default()
                },
            })
        },
        _ => panic!("{fmt:?} create {context}"),
    };
    litchi_ops::create_with(fmt, &opts).map(drop)
}

fn change(file: &File, path: &str, props: &[&str]) -> Result<()> {
    file.set(path, wire_entries(props)).map(drop)
}

fn insert(file: &File, parent: &str, kind: &str, props: &[&str]) -> Result<()> {
    file.add(parent, NewNode::wire(kind).with_props(wire_entries(props))?)
        .map(drop)
}

fn structural(file: &File, verb: &str, a: &str, b: &str) -> Result<()> {
    match verb {
        "remove" => file.remove(a),
        "move" => file.move_to(a, Placement::after(b)?),
        "swap" => file.swap(a, b),
        _ => panic!("unexpected structural operation {verb}"),
    }
    .map(drop)
}

#[cfg(feature = "encryption")]
fn encrypted(fmt: FileFormat) -> File {
    let path = match fmt {
        Xlsx => "microsoft-office/excel/excel-encrypted.xlsx",
        Xlsb => "microsoft-office/excel/excel-encrypted.xlsb",
        Docx => "microsoft-office/word/word-encrypted.docx",
        _ => unreachable!(),
    };
    let File::Locked(locked) = fixture(path) else {
        panic!("{fmt:?} expected encrypted input")
    };
    locked
        .unlock(litchi_ops::Password::new(
            if fmt == Docx {
                "Office42!"
            } else {
                "OfficeFixture42!"
            }
            .into(),
        ))
        .unwrap()
}

#[cfg(feature = "encryption")]
fn protected(file: &File, verb: &str) -> Result<()> {
    let word = file.format() == Some(Docx);
    let (parent, kind, target) = if word {
        ("/body", "paragraph", "/body/p[1]")
    } else {
        ("/", "sheet", "/sheet[1]")
    };
    match verb {
        "set" => change(
            file,
            target,
            if word { &["text=New"] } else { &["name=New"] },
        ),
        "add" => insert(file, parent, kind, &[]),
        "edit" => file.edit(|_| Ok(())).map(drop),
        "batch" => rejected_batch(
            file,
            r#"[{"command":"set","path":"/","props":{"title":"New"}}]"#,
        ),
        "save" => file
            .save_as(
                tempfile::tempdir()
                    .unwrap()
                    .path()
                    .join(match file.format() {
                        Some(Docx) => "edited.docx",
                        Some(Xlsb) => "edited.xlsb",
                        _ => "edited.xlsx",
                    }),
            )
            .map(drop),
        _ => structural(file, verb, target, "/body/p[2]"),
    }
}

fn word(f: &File, (verb, element, context): Operation) -> Result<()> {
    let p = "/body/p[1]";
    let a = add(f, "/body", "paragraph", &["text=First"]);
    let b = add(&a, "/body", "paragraph", &["text=Second"]);
    if verb == "batch" {
        return rejected_batch(
            &b,
            match context {
                "read-and-extended-commands" => r#"[{"command":"get","path":"/"}]"#,
                "non-v2-dump-metadata" => r#"[{"command":"meta","dumpVersion":1}]"#,
                "add-from" => r#"[{"command":"add","parent":"/body","from":"/body/p[1]"}]"#,
                "move-properties" => {
                    r#"[{"command":"move","path":"/body/p[1]","index":1,"props":{"text":"New"}}]"#
                },
                "move-parent-and-relative-anchor" => {
                    r#"[{"command":"move","path":"/body/p[1]","to":"/body","after":"/body/p[2]"}]"#
                },
                _ => panic!("DOCX batch {context}"),
            },
        );
    }
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let wrapped = || {
        xml(
            &b,
            "/word/document.xml",
            "<w:body>",
            r#"<w:body><w:customXml w:element="test"><w:p><w:r><w:t>Wrapped</w:t></w:r></w:p></w:customXml>"#,
        )
    };
    match (verb, element, context) {
        ("set", _, "mixed-paragraph-run-fanout") => change(&b, "/body/p, r", &["align=center"]),
        ("set", _, "wrapped-or-unproven-selection") => change(
            &wrapped(),
            if element == "run" {
                "/body/p[1]/r[1]"
            } else {
                p
            },
            &["text=New"],
        ),
        ("set", _, "complex-leaf-content") => {
            let file =
                fixture("libreoffice-core/sw/qa/extras/layout/data/inline-textbox-position.docx");
            change(
                &file,
                if element == "run" {
                    "/body/p[1]/r[1]"
                } else {
                    p
                },
                &["text=Other"],
            )
        },
        ("add", "paragraph", "wrapped-or-unproven-parent") => {
            insert(&b, p, element, &["text=Nested"])
        },
        ("add", "run", "wrapped-or-unproven-parent") => {
            let link = add(
                &b,
                p,
                "hyperlink",
                &["url=https://example.org", "text=Link"],
            );
            insert(&link, "/body/p[1]/hyperlink[1]", element, &["text=Nested"])
        },
        (_, _, "complex-leaf-content") => {
            let marked = add(&b, p, "bookmark", &["name=Start"]);
            let open = marked.remove("/bookmarkEnd[1]").unwrap();
            structural(&open, verb, p, "/body/p[2]")
        },
        ("move", "paragraph/run", "wrapped-or-unproven-selection") => {
            wrapped().move_to(p, Placement::End).map(drop)
        },
        ("remove", "paragraph/run", "wrapped-or-unproven-selection")
        | ("swap", "paragraph/run", "nested-or-unproven-selection") => {
            let table = add(
                &b,
                "/body",
                "table",
                &["rows=2", "cols=2", "data=a,b;context,d"],
            );
            structural(&table, verb, cell, p)
        },
        _ => panic!("DOCX {element} {verb} {context}"),
    }
}

fn rtf((verb, element, context): Operation) -> Result<()> {
    let body = br"{\rtf1\ansi{\stylesheet{\s0 Normal;}}{\header First\par Second\par}\pard One {\b two}\par Other\par}";
    let file = open_bytes(body.as_slice()).unwrap();
    let run = "/body/p[1]/r[1]";
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    let grid = || {
        open_bytes(
            br"{\rtf1\ansi\trowd\clmgf\cellx1000\clmrg\cellx2000\pard\intbl A\cell B\cell\row}"
                .as_slice(),
        )
        .unwrap()
    };
    match (verb, element, context) {
        ("set", "run", "style-application") => change(&file, run, &["rStyle=Normal"]),
        ("move" | "swap", "run", "native-run-edit") => {
            structural(&file, verb, run, "/body/p[2]/r[1]")
        },
        ("get", "paragraph", "table-cell-paragraphs") => {
            grid().get(format!("{cell}/p[1]").as_str()).map(drop)
        },
        ("set", "cell", "nested-table-cells") => change(
            &grid(),
            &format!("{cell}/tbl[1]/tr[1]/tc[1]"),
            &["text=New"],
        ),
        ("set", "cell", "native-source-closure") => {
            let reset = br"{\rtf1\ansi\trowd\cellx1000\pard\intbl A\par\pard\intbl B\cell\row}";
            let text = change(&open_bytes(reset.as_slice()).unwrap(), cell, &["text=New"]);
            let formatting = change(&grid(), cell, &["valign=center"]);
            assert_eq!(
                text.as_ref().unwrap_err().code(),
                formatting.unwrap_err().code()
            );
            text
        },
        ("set", "table", "native-table-structure") => {
            change(&grid(), "/body/tbl[1]", &["align=center"])
        },
        ("set", "header", "native-source-closure") => change(&file, "/header[1]", &["text=New"]),
        ("set", "footnote", "native-source-closure") => change(
            &open_bytes(br"{\rtf1\ansi Body{\footnote First\page Last}\par}".as_slice()).unwrap(),
            "/footnote[1]",
            &["text=New"],
        ),
        ("set", "hyperlink", "native-field-editor") => {
            let f = add(
                &file,
                "/body/p[1]",
                "hyperlink",
                &["url=https://example.org", "text=Link"],
            );
            change(&f, "/body/p[1]/hyperlink[1]", &["url=https://example.com"])
        },
        ("set", "style", "native-stylesheet-editor") => {
            change(&file, "/styles/Normal", &["name=New"])
        },
        ("add", "style", "native-stylesheet-editor") => {
            insert(&file, "/styles", element, &["name=New"])
        },
        ("add" | "set", "abstractNum", "native-list-editor") => {
            let list = fixture("rtf/cjklist12.rtf");
            if verb == "add" {
                insert(&list, "/numbering", element, &[])
            } else {
                change(&list, "/numbering/abstractNum[1]", &["name=New"])
            }
        },
        ("set" | "remove", "run", "native-source-closure") => {
            let detached =
                open_bytes(br"{\rtf1\ansi\pard {\fldrslt Answer} Next\par}".as_slice()).unwrap();
            if verb == "set" {
                change(&detached, run, &["text=New"])
            } else {
                detached.remove(run).map(drop)
            }
        },
        ("set", "paragraph", "native-source-closure") => {
            let field = br"{\rtf1\ansi\pard One{\field{\*\fldinst PAGE}{\fldrslt 42}}Two\par}";
            change(
                &open_bytes(field.as_slice()).unwrap(),
                "/body/p[1]",
                &["text=New"],
            )
        },
        ("remove", "paragraph", "native-source-closure") => {
            let unknown = br"{\rtf1\ansi\pard Text\future42 More\par Next\par}";
            open_bytes(unknown.as_slice())
                .unwrap()
                .remove("/body/p[1]")
                .map(drop)
        },
        ("add", "paragraph", "native-source-closure")
        | ("swap", "body", "native-source-closure") => {
            let unfinished =
                open_bytes(br"{\rtf1\ansi\pard One\par\pard {\i Two}}".as_slice()).unwrap();
            if verb == "add" {
                insert(&unfinished, "/body", element, &["text=New"])
            } else {
                unfinished.swap("/body/p[1]", "/body/p[2]").map(drop)
            }
        },
        ("remove", "picture", "native-source-closure") => {
            let revised = br"{\rtf1\ansi\pard First{\revised Lead}{\i {\pict\pngblip\picw10\pich10 89504e470d0a1a0a0000000d49484452}} End\par}";
            open_bytes(revised.as_slice())
                .unwrap()
                .remove("/body/p[1]/picture[1]")
                .map(drop)
        },
        _ => panic!("RTF {element} {verb} {context}"),
    }
}

fn ppt(f: &File, (verb, element, context): Operation) -> Result<()> {
    let s = "/slide[1]";
    let deck = add(f, "/", "slide", &["layout=Blank"]);
    let table = "/slide[1]/table[1]";
    let shapes = || fixture("unified-ops/acceptance-fixtures/elements.ppt");
    let text = || fixture("ole/ppt/text_shapes.ppt");
    let other = || fixture("poi/test-data/slideshow/bug61881.ppt");
    match (verb, context) {
        ("set", "background-fill") => change(
            &fixture("ole/ppt/text-margins.ppt"),
            s,
            &["background=123456"],
        ),
        ("remove", "native-slide-dependencies") => {
            fixture("microsoft-office/powerpoint/powerpoint-navigation-review.ppt")
                .remove("/slide[5]")
                .map(drop)
        },
        ("set", "title-placeholder") => change(&deck, s, &["title=New"]),
        ("set", "stacking-order") => {
            let input = match element {
                "shape" | "placeholder" => text(),
                "picture" => fixture("ole/ppt/ppt_with_png.ppt"),
                "table" | "chart" | "ole" => shapes(),
                "connector" => fixture("unified-ops/acceptance-fixtures/connectors.ppt"),
                "group" => other(),
                "audio" | "media" => fixture("poi/test-data/slideshow/sound.ppt"),
                "video" => fixture("unified-ops/acceptance-fixtures/video.ppt"),
                _ => panic!("PPT {element} set {context}"),
            };
            let slide = if element == "group" { 3 } else { 1 };
            change(
                &input,
                &format!("/slide[{slide}]/{element}[1]"),
                &["zorder=1", "name=New"],
            )
        },
        ("add", "notes-page") => insert(&deck, s, element, &["text=Notes"]),
        ("set", "layout-inheritance") => change(&other(), "/slide[2]", &["layout=Blank"]),
        ("add", "layout-placeholders") => {
            insert(&deck, "/", element, &["duplicateFrom=1", "title=New"])
        },
        ("set", "shared-text-ruler") => {
            let a = add(
                &deck,
                s,
                "shape",
                &["text=One\nTwo", "width=1in", "height=1in"],
            );
            change(&a, "/slide[1]/shape[1]/p[1]", &["marginLeft=1cm"])
        },
        ("set", "print-options-creation") => change(f, "/", &["print.what=notes"]),
        ("set", "metadata-and-preferences") => change(f, "/", &["title=New", "rtl=true"]),
        ("add", "object-storage" | "media-objects") => insert(&deck, s, element, &[]),
        ("set", "object-storage") => change(&shapes(), "/slide[1]/ole[1]", &["src=object.bin"]),
        ("set", "media-objects") => change(
            &fixture("poi/test-data/slideshow/sound.ppt"),
            "/slide[1]/media[1]",
            &["volume=50"],
        ),
        ("set", "theme-package") => change(
            &fixture("poi/test-data/slideshow/headers_footers_2007.ppt"),
            "/theme",
            &["accent1=FF0000"],
        ),
        ("set", "graph-object") => change(&other(), "/slide[27]/chart[1]", &["title=New"]),
        (_, "text-positions") => {
            let a = add(
                &deck,
                s,
                "shape",
                &["text=Hello", "width=1in", "height=1in"],
            );
            if verb == "remove" {
                a.remove("/slide[1]/shape[1]/p[1]/r[1]").map(drop)
            } else {
                insert(&a, "/slide[1]/shape[1]/p[1]", element, &[])
            }
        },
        (_, "table-layout") => {
            // Rotate the table group by 90 degrees in its OfficeArt properties.
            let mut data = fixture("ole/ppt/table-options.ppt").to_bytes().unwrap();
            let opt = [0x13, 0, 0x0b, 0xf0, 6, 0, 0, 0, 4, 0, 0, 0, 0, 0];
            let offset = data.windows(opt.len()).position(|w| w == opt).unwrap();
            data[offset + 10..offset + 14].copy_from_slice(&(90i32 << 16).to_le_bytes());
            let rotated = open_bytes(data).unwrap();
            if verb == "add" {
                insert(&rotated, table, element, &[])
            } else {
                rotated
                    .remove(format!("{table}/{element}[1]").as_str())
                    .map(drop)
            }
        },
        ("set", "native-cell-text") => {
            let first = "/slide[1]/table[1]/tr[1]/tc[1]";
            let second = "/slide[1]/table[1]/tr[1]/tc[2]";
            let cleared = set(&shapes(), second, &["text="]);
            let merged = set(&cleared, first, &["colspan=2"]);
            change(&merged, second, &["text=New"])
        },
        ("set", "table-merge") => {
            change(&shapes(), "/slide[1]/table[1]/tr[1]/tc[1]", &["colspan=2"])
        },
        ("set", "native-visibility-record") => change(&deck, s, &["transitionSpeed=fast"]),
        ("set", "native-shape-preservation") => change(
            &fixture("microsoft-office/powerpoint/powerpoint-visual-objects.ppt"),
            "/slide[5]/group[1]/shape[1]",
            &["x=1in"],
        ),
        _ => panic!("PPT {element} {verb} {context}"),
    }
}

fn pptx(f: &File, (verb, element, context): Operation) -> Result<()> {
    let deck = add(f, "/", "slide", &["layout=Blank"]);
    match (verb, context) {
        ("add", "non-append-placement" | "non-slide-parent") => {
            let mut node =
                NewNode::wire("shape").with_props(wire_entries(["width=1in", "height=1in"]))?;
            let parent = if context == "non-append-placement" {
                node = node.at(Placement::Start);
                "/slide[1]"
            } else {
                "/slideMaster[1]"
            };
            deck.add(parent, node).map(drop)
        },
        ("remove", "master-or-layout") => deck.remove("/slideMaster[1]/shape[1]").map(drop),
        ("remove", "dependency-topology") if element == "slide" => {
            let second = add(&deck, "/", "slide", &["layout=Blank"]);
            let link = add(
                &second,
                "/slide[1]",
                "shape",
                &["width=1in", "height=1in", "text=Jump", "link=slide[2]"],
            );
            open_bytes(link.to_bytes()?)
                .unwrap()
                .remove("/slide[2]")
                .map(drop)
        },
        ("move" | "swap", "positional-owner") => {
            let second = add(&deck, "/", "slide", &["layout=Blank"]);
            let deck = xml(
                &second,
                "/ppt/presentation.xml",
                "</p:presentation>",
                r#"<p:extLst><p:ext uri="{00000000-0000-0000-0000-000000000001}"><p:unknown/></p:ext></p:extLst></p:presentation>"#,
            );
            structural(&deck, verb, "/slide[1]", "/slide[2]")
        },
        ("set", "native-shape-text-preservation") => change(
            &fixture("libreoffice-core/sd/qa/unit/data/pptx/tdf89064.pptx"),
            "/slide[1]/shape[1]",
            &["bold=true"],
        ),
        ("set", "merged-cell-formatting") => {
            let grid = add(&deck, "/slide[1]", "table", &["rows=2", "cols=2"]);
            let merged = set(&grid, "/slide[1]/table[1]/tr[1]/tc[1]", &["colspan=2"]);
            change(&merged, "/slide[1]/table[1]/tr[1]/tc[2]", &["text=New"])
        },
        ("remove", "dependency-topology") if element == "shape" => {
            fixture("ooxml/pptx/connectorConnection.pptx")
                .remove("/slide[1]/shape[1]")
                .map(drop)
        },
        _ => panic!("PPTX {element} {verb} {context}"),
    }
}

fn xml(f: &File, part: &str, from: &str, to: &str) -> File {
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&f.to_bytes().unwrap(), Default::default()).unwrap();
    let part = pkg
        .get_part_mut(&litchi_opc::PackURI::new(part).unwrap())
        .unwrap();
    let source = std::str::from_utf8(part.blob()).unwrap();
    assert!(source.contains(from), "missing XML anchor {from}");
    part.set_blob(source.replacen(from, to, 1).into_bytes());
    let mut bytes = Vec::new();
    pkg.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

fn sheets(f: &File, (verb, element, context): Operation) -> Result<()> {
    let a = "/Sheet1/A1";
    let tab = "/sheet[1]";
    let another = || add(f, "/", "sheet", &["name=Other"]);
    match (verb, element, context) {
        ("add", "conditionalFormatting", "rule-formulas") => insert(
            f,
            "/Sheet1/C1:C5",
            element,
            &["type=expression", "formula={1,2}"],
        ),
        ("add", "dataValidation", "rule-formulas") => insert(
            f,
            "/Sheet1/C1:C5",
            element,
            &["type=custom", "formula1={1,2}"],
        ),
        ("query", "row", "header-column-predicates") => f
            .query("row[Amount>1]")?
            .try_for_each(|node| node.map(drop)),
        ("get", "cell", "non-worksheet-tab") => {
            fixture("poi/test-data/spreadsheet/44010-TwoCharts.xls")
                .get("/sheet[2]/A1")
                .map(drop)
        },
        ("remove", "cell", "native-dependency-closure") => {
            set(f, a, &["formula=1+2"]).remove(a).map(drop)
        },
        ("set", "cell", "non-scalar-properties") => {
            change(&set(f, a, &["value=Hi"]), a, &["font.color=123456"])
        },
        ("set", "cell", "native-dependency-closure") => change(
            &fixture("microsoft-office/excel/excel-legacy-sheets.xls"),
            "/sheet[1]/A1",
            &["value=New"],
        ),
        ("set", "cell", "existing-formula-cells") => change(
            &fixture("poi/test-data/spreadsheet/SharedFormulaTest.xls"),
            "/sheet[1]/B2",
            &["value=New"],
        ),
        ("remove", "sheet", "native-dependency-closure") => {
            fixture("ole/xls/SimpleWithPrintArea.xls")
                .remove(tab)
                .map(drop)
        },
        ("move", "sheet", "native-dependency-closure") => {
            set(&another(), "/", &["workbook.lockStructure=true"])
                .move_to(tab, Placement::End)
                .map(drop)
        },
        ("set", "row", "layout-defaults") => change(f, "/Sheet1/row[1]", &["height=auto"]),
        ("add", "row", "native-dependency-closure") => {
            fixture("ole/xls/HyperlinksOnManySheets.xls")
                .add(tab, NewNode::wire("row").at(Placement::Start))
                .map(drop)
        },
        ("add", "workbook", "non-sheet-elements") => {
            insert(f, "/", "cell", &["ref=A1", "value=Hi"])
        },
        ("remove", "workbook", "non-sheet-elements") => f.remove("/").map(drop),
        (
            _,
            "sheet",
            "order-opaque-dependencies" | "vba-dependency" | "calculation-chain-dependency",
        ) => {
            let file = fixture(match context {
                "vba-dependency" => "microsoft-office/excel/excel-recorded-macro.xlsb",
                "calculation-chain-dependency" => {
                    "microsoft-office/excel/excel-formula-owners.xlsb"
                },
                _ => "microsoft-office/excel/excel-connections.xlsb",
            });
            if verb == "add" {
                file.add("/", NewNode::wire("sheet").at(Placement::Start))
                    .map(drop)
            } else {
                structural(&file, verb, tab, "/sheet[2]")
            }
        },
        ("remove", "sheet", "removed-scoped-names") => add(
            &another(),
            "/",
            "namedrange",
            &["name=Total", "ref=Sheet1!A1"],
        )
        .remove(tab)
        .map(drop),
        ("set", "sheet", "sheet-name-markup-compatibility" | "sheet-name-unmodeled-reference") => {
            let data = xml(
                &another(),
                "/docProps/app.xml",
                "</Properties>",
                if context == "sheet-name-markup-compatibility" {
                    r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="vt"><fmla>Sheet1!$A$1</fmla></mc:Choice></mc:AlternateContent></Properties>"#
                } else {
                    "<fmla>Sheet1!$A$1</fmla></Properties>"
                },
            );
            change(&data, tab, &["name=New"])
        },
        ("remove", "sheet", "textual-references") => {
            let chart = add(
                &another(),
                "/Other",
                "chart",
                &["chartType=column", "data=A:1,2;B:3,4"],
            );
            let data = xml(
                &chart,
                "/xl/charts/chart1.xml",
                "</c:chartSpace>",
                "<c:f>Sheet1!$A$1</c:f></c:chartSpace>",
            );
            data.remove(tab).map(drop)
        },
        ("remove", "cell", "calculation-chain") => {
            fixture("microsoft-office/excel/excel-formula-owners.xlsb")
                .remove("/sheet[1]/J3")
                .map(drop)
        },
        ("remove", "cell", "formula-groups") => {
            fixture("libreoffice-core/sc/qa/unit/data/xlsb/shared_formula.xlsb")
                .remove("/sheet[1]/A1")
                .map(drop)
        },
        ("set", "cell", "fill-replacement-opaque-content") => {
            let data = xml(
                &set(f, a, &["fill=FF0000"]),
                "/xl/styles.xml",
                "</patternFill>",
                "<extra/></patternFill>",
            );
            change(&data, a, &["fill=gradient;FF0000;0000FF;45"])
        },
        ("set", "cell", "border-opaque-content") => {
            let data = xml(
                &set(f, a, &["border.left=thin"]),
                "/xl/styles.xml",
                "</left>",
                r#"<color rgb="FF123456" custom="keep"/></left>"#,
            );
            data.set(a, litchi_ops::props! {litchi_ops::Key::wire("border.left.color") => litchi_ops::PropValue::Null}).map(drop)
        },
        ("set", "cell", "font-authoring-profile") => {
            let data = xml(
                f,
                "/xl/styles.xml",
                "<font/>",
                r#"<font><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback><b/></mc:Fallback></mc:AlternateContent></font>"#,
            );
            change(&data, a, &["font.bold=true"])
        },
        ("set", "range", "merge-native-preservation-guards") => change(
            &set(f, "/Sheet1/B1", &["value=Hi"]),
            "/Sheet1/A1:B1",
            &["merge=true"],
        ),
        ("set", "column", "unit-qualified-width-input") => {
            change(f, "/Sheet1/column[1]", &["width=2cm"])
        },
        ("set", "workbook", "row-column-table-targets") => {
            change(f, "/Sheet1/row[1]", &["value=Hi"])
        },
        ("batch", "workbook", "structural-and-coalesced-commands") => {
            rejected_batch(f, r#"[{"command":"get","path":"/"}]"#)
        },
        ("set", "cell", "officecli-input-conventions") => change(f, a, &["formula==1+2"]),
        ("set", "cell", "number-format-input-repair") => change(f, a, &["numberformat=0\""]),
        ("set", "cell", "border-color-without-line") => change(f, a, &["border.left.color=112233"]),
        ("set", "cell", "border-native-only-edges") => change(f, a, &["border.start=thin"]),
        ("remove", "sheet", "non-worksheet-tabs") => {
            fixture("microsoft-office/excel/excel-values-formulas-chart.xlsx")
                .remove(tab)
                .map(drop)
        },
        ("add", "sheet", "officecli-sheet-input-conventions") => {
            insert(f, "/", "sheet", &["name=Example", "ifExists=skip"])
        },
        _ => panic!("{:?} {element} {verb} {context}", f.format()),
    }
}

// These depend on producer records that create() cannot emit. Match the
// entire operation so another verb or target still needs its own example.
fn source_only(fmt: FileFormat, op: Operation) -> Option<&'static str> {
    Some(match (fmt, op) {
        (Ppt, ("remove", "notes", "notes-page")) => {
            "A shared or dangling notes reference requires inconsistent slide records."
        },
        (Pptx, ("remove", "slide", "canonical-target")) => {
            "The package writer normalizes relationship targets on save."
        },
        (Xlsb, ("remove", "namedrange", "opaque-name-reference")) => {
            "Requires an opaque formula referencing a shifted name index."
        },
        (Xlsb, ("set", "sheet", "print-area-opaque-name-reference")) => {
            "Requires an opaque name reference after a print area."
        },
        (Xlsb, ("add" | "move" | "swap", "sheet", "noncontiguous-3d-dependency")) => {
            "Requires a three-sheet reference without a calculation chain."
        },
        (Xlsb, ("move" | "swap", "sheet", "vba-dependency")) => {
            "The available VBA workbooks have only one sheet."
        },
        (Xlsb, ("remove", "cell", "unmodeled-cell-records")) => {
            "Requires a reserved cell record with no known coordinate layout."
        },
        (Xlsb, ("set", "sheet", "unbound-tab-visibility")) => {
            "Requires a very hidden tab with a null relationship."
        },
        (Xlsb, ("set", "sheet", "unmodeled-tab-views")) => {
            "Requires multiple workbook windows or a legacy tab view."
        },
        _ => return None,
    })
}

#[test]
fn refused_contexts_report_the_declared_code() {
    for fmt in FORMATS {
        let file = create(fmt).unwrap();
        #[cfg(feature = "encryption")]
        let mut unlocked = None;
        for gap in Capabilities::of(fmt).gaps() {
            let op = match gap.subject() {
                Subject::OperationWire {
                    verb,
                    element,
                    context,
                } => (verb, element, context),
                Subject::Operation {
                    verb,
                    element,
                    context,
                } => (verb.as_str(), element.as_str(), context),
                _ => continue,
            };
            let (verb, element, context) = op;
            if let Some(reason) = source_only(fmt, op) {
                eprintln!("{fmt:?} {element} {verb} {context} requires a source fixture. {reason}");
                continue;
            }
            let outcome = match op {
                ("create", _, _) => creation(fmt, context),
                ("get", "metadata", "path-read") => file.get("/metadata").map(drop),
                #[cfg(feature = "encryption")]
                (_, _, "encrypted-without-reencrypt" | "unlocked-encrypted-owner") => {
                    protected(unlocked.get_or_insert_with(|| encrypted(fmt)), verb)
                },
                _ => match fmt {
                    Docx => word(&file, op),
                    Rtf => rtf(op),
                    Ppt => ppt(&file, op),
                    Pptx => pptx(&file, op),
                    _ => sheets(&file, op),
                },
            };
            let Err(error) = outcome else {
                panic!("{fmt:?} {element} {verb} {context} unexpectedly succeeded")
            };
            assert_eq!(
                gap.code(),
                error.code(),
                "{fmt:?} {element} {verb} {context} {error}"
            );
        }
    }
}
