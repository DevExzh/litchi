//! Reports are generated from the same tables as production reads.
#[cfg(feature = "docx")]
#[path = "capabilities/docx.rs"]
mod docx;

use litchi_core::FileFormat;
#[cfg(any(feature = "docx", feature = "ppt", feature = "pptx"))]
use litchi_ops::Code;
use litchi_ops::capabilities::Capabilities;
#[cfg(any(
    feature = "docx",
    feature = "ppt",
    feature = "xlsx",
    feature = "pptx",
    feature = "xlsb",
    feature = "xls"
))]
use litchi_ops::capabilities::Verb;

#[test]
fn capability_goldens_follow_enabled_formats() {
    for (format, name, enabled) in [
        (FileFormat::Doc, "doc", cfg!(feature = "doc")),
        (FileFormat::Xls, "xls", cfg!(feature = "xls")),
        (FileFormat::Docx, "docx", cfg!(feature = "docx")),
        (FileFormat::Xlsx, "xlsx", cfg!(feature = "xlsx")),
        (FileFormat::Xlsb, "xlsb", cfg!(feature = "xlsb")),
        (FileFormat::Ppt, "ppt", cfg!(feature = "ppt")),
        (FileFormat::Pptx, "pptx", cfg!(feature = "pptx")),
        (FileFormat::Rtf, "rtf", cfg!(feature = "rtf")),
        (FileFormat::Ods, "ods", cfg!(feature = "ods")),
        (FileFormat::Odt, "odt", cfg!(feature = "odt")),
        (FileFormat::Odp, "odp", cfg!(feature = "odp")),
        (FileFormat::Oth, "oth", cfg!(feature = "oth")),
        (FileFormat::Odm, "odm", cfg!(feature = "odm")),
        (FileFormat::Odg, "odg", cfg!(feature = "odg")),
        (FileFormat::Odc, "odc", cfg!(feature = "odc")),
        (FileFormat::Odi, "odi", cfg!(feature = "odi")),
        (FileFormat::Odb, "odb", cfg!(feature = "odb")),
        (FileFormat::Odf, "odf", cfg!(feature = "odf-formula")),
        (FileFormat::Pages, "pages", cfg!(feature = "pages")),
        (FileFormat::Keynote, "keynote", cfg!(feature = "keynote")),
        (FileFormat::Numbers, "numbers", cfg!(feature = "numbers")),
    ] {
        if !enabled {
            continue;
        }
        let mut actual_value = serde_json::to_value(Capabilities::of(format)).unwrap();
        let golden_name = match (name, cfg!(feature = "encryption")) {
            ("docx", true) => "docx-encryption",
            ("xlsx", true) => "xlsx-encryption",
            ("xlsb", true) => "xlsb-encryption",
            _ => name,
        };
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("tests/golden/capabilities")
            .join(format!("{golden_name}.json"));
        if std::env::var_os("LITCHI_BLESS").is_some() {
            std::fs::create_dir_all(path.parent().unwrap()).unwrap();
            std::fs::write(
                &path,
                format!("{}\n", serde_json::to_string_pretty(&actual_value).unwrap()),
            )
            .unwrap();
        }
        let mut expected_value: serde_json::Value =
            serde_json::from_str(&std::fs::read_to_string(path).unwrap()).unwrap();
        if !cfg!(feature = "conversion")
            && matches!(
                format,
                FileFormat::Doc
                    | FileFormat::Docx
                    | FileFormat::Odt
                    | FileFormat::Rtf
                    | FileFormat::Xls
                    | FileFormat::Xlsx
                    | FileFormat::Xlsb
                    | FileFormat::Ppt
                    | FileFormat::Pptx
            )
        {
            let expected_export = serde_json::json!({
                "supported": false,
                "code": "unsupported_capability",
                "followUp": "enable the conversion feature and use a supported family",
                "reason": "conversion is available only for the Word, spreadsheet and presentation families"
            });
            assert_eq!(
                actual_value["verbs"]["export"], expected_export,
                "{golden_name} export capability"
            );
            actual_value["verbs"]
                .as_object_mut()
                .unwrap()
                .remove("export");
            expected_value["verbs"]
                .as_object_mut()
                .unwrap()
                .remove("export");
        }
        assert_eq!(actual_value, expected_value, "{golden_name}");
    }
}

#[test]
#[cfg(feature = "conversion")]
fn conversion_enabled_formats_advertise_export() {
    for format in [
        FileFormat::Doc,
        FileFormat::Docx,
        FileFormat::Odt,
        FileFormat::Rtf,
        FileFormat::Xls,
        FileFormat::Xlsx,
        FileFormat::Xlsb,
        FileFormat::Ppt,
        FileFormat::Pptx,
    ] {
        assert!(
            Capabilities::of(format).verb(Verb::Export).is_supported(),
            "{format:?}"
        );
    }
}

#[cfg(feature = "xls")]
#[test]
fn xls_capabilities_expose_write_surface() {
    use litchi_ops::capabilities::Subject;

    let caps = Capabilities::of(FileFormat::Xls);
    for verb in [
        Verb::Set,
        Verb::Add,
        Verb::Remove,
        Verb::Move,
        Verb::Swap,
        Verb::Edit,
        Verb::Batch,
    ] {
        assert!(caps.verb(verb).is_supported(), "XLS {verb:?}");
    }

    let cell = caps
        .element(litchi_ops::ElementKind::Cell)
        .expect("XLS cell capability");
    assert!(cell.operations().set);
    assert!(cell.operations().add);
    assert!(cell.operations().remove);
    for key in ["value", "clear", "locked"] {
        let property = cell
            .property(litchi_ops::Key::wire(key))
            .unwrap_or_else(|| panic!("{key}"));
        assert!(!property.get(), "XLS {key} is write-only");
        assert!(property.set(), "XLS {key} is settable");
        assert!(property.add(), "XLS {key} is an add payload");
    }
    let sheet = caps
        .element(litchi_ops::ElementKind::Sheet)
        .expect("XLS sheet capability");
    assert!(sheet.operations().set);
    assert!(sheet.operations().add);
    assert!(sheet.operations().remove);
    assert!(sheet.property(litchi_ops::Key::wire("name")).unwrap().set());
    assert!(sheet.property(litchi_ops::Key::wire("name")).unwrap().add());
    assert!(
        sheet
            .property(litchi_ops::Key::wire("hidden"))
            .unwrap()
            .set()
    );
    assert!(
        sheet
            .property(litchi_ops::Key::wire("visibility"))
            .unwrap()
            .set()
    );

    for (verb, element, context) in [
        ("set", "cell", "non-scalar-properties"),
        ("set", "cell", "existing-formula-cells"),
        ("set", "cell", "native-dependency-closure"),
        ("remove", "sheet", "native-dependency-closure"),
        ("move", "sheet", "native-dependency-closure"),
        ("add", "row", "native-dependency-closure"),
    ] {
        assert!(
            caps.gaps().any(|gap| {
                gap.subject()
                    == Subject::OperationWire {
                        verb,
                        element,
                        context,
                    }
            }),
            "missing XLS operation gap {verb} {element} {context}"
        );
    }
}

#[cfg(feature = "docx")]
#[test]
fn ordinary_reports_hide_native_selection_fields() {
    let caps = Capabilities::of(FileFormat::Docx);
    assert!(caps.verb(Verb::Set).is_supported());
    for verb in [Verb::Add, Verb::Remove, Verb::Move, Verb::Swap] {
        assert!(caps.verb(verb).is_supported(), "{verb:?}");
    }
    assert!(caps.verb(Verb::Save).is_supported());
    assert!(caps.verb(Verb::Create).is_supported());
    for (element, native) in [("paragraph", "paraId"), ("sdt", "sdtId")] {
        let element = caps.element_named(element).unwrap();
        assert!(element.operations().get);
        assert!(element.property(litchi_ops::Key::wire(native)).is_none());
        assert!(element.paths().all(|(path, _)| !path.contains(native)));
    }
    let serialized = serde_json::to_string(&caps).unwrap();
    assert!(!serialized.contains("paraId"));
    assert!(!serialized.contains("textId"));
    assert!(!serialized.contains("sdtId"));
    assert!(!serialized.contains("[@id="));
    assert!(!serialized.contains("<id>"));
    for element in caps.elements() {
        let writable_element = matches!(element.name(), "paragraph" | "run");
        let operations = element.operations();
        // Cells and hyperlinks take `text`; tables and rows
        // are added and removed; cells, hyperlinks and content controls are
        // removed.
        let (set, add, remove) = match element.name() {
            "paragraph" | "run" | "hyperlink" => (true, true, true),
            // Cells are added too, and grid columns are
            // set, added and removed.
            "cell" | "column" => (true, true, true),
            // Comments are added, removed and set.
            // Table borders and row height and flags are set.
            "table" | "row" => (true, true, true),
            // Pictures and SmartArt are added, set and removed, as are
            // SmartArt nodes.
            "comment" | "picture" | "smartart" | "node" => (true, true, true),
            // Chart series can also be appended.
            "series" => (true, true, false),
            "axis" => (true, false, false),
            // Charts are added, set and removed.
            "chart" => (true, true, true),
            // Equations are added, set and removed.
            "equation" => (true, true, true),
            "sdt" => (true, false, true),
            "revision" => (true, false, false),
            "section" | "shape" | "textbox" => (true, true, false),
            // The root sets the core document properties.
            "document" => (true, false, false),
            // Styles, numbering, headers, footers and notes.
            "style" | "abstractNum" | "num" | "level" | "header" | "footer" | "footnote"
            | "endnote" => (true, true, true),
            "tab" | "ptab" | "permStart" => (true, true, true),
            "break" | "bookmarkEnd" | "permEnd" => (false, true, true),
            // Bookmarks and tables of contents are set, added
            // and removed; fields are set and added.
            "bookmark" | "formfield" | "toc" => (true, true, true),
            "field" => (true, true, false),
            _ => (false, false, false),
        };
        assert_eq!(operations.set, set, "{} set", element.name());
        assert_eq!(operations.add, add, "{} add", element.name());
        assert_eq!(operations.remove, remove, "{} remove", element.name());
        for property in element.properties() {
            if writable_element {
                let paragraph_initial_run = element.name() == "paragraph"
                    && matches!(
                        property.name(),
                        "font.latin"
                            | "font.ascii"
                            | "font.hAnsi"
                            | "font.ea"
                            | "font.asciiTheme"
                            | "font.hAnsiTheme"
                            | "font.eaTheme"
                            | "font.csTheme"
                            | "font.hint"
                            | "lang.latin"
                            | "lang.ea"
                            | "lang.cs"
                            | "size"
                            | "bold"
                            | "italic"
                            | "font.cs"
                            | "size.cs"
                            | "bold.cs"
                            | "italic.cs"
                            | "color"
                            | "underline"
                            | "underline.color"
                            | "strike"
                            | "highlight"
                            | "caps"
                            | "smallcaps"
                            | "dstrike"
                            | "vanish"
                            | "outline"
                            | "shadow"
                            | "emboss"
                            | "imprint"
                            | "noproof"
                            | "superscript"
                            | "subscript"
                            | "position"
                            | "charSpacing"
                            | "rStyle"
                    );
                if paragraph_initial_run {
                    assert!(!property.get(), "{}", property.name());
                    assert!(!property.set(), "{}", property.name());
                    assert!(property.add(), "{}", property.name());
                } else if property.name() == "text" {
                    assert!(!property.get());
                    assert!(property.set());
                    assert!(property.add());
                } else if element.name() == "paragraph"
                    && matches!(property.name(), "listStyle" | "start")
                {
                    // List kinds are set through the numbering part and
                    // read back; `add` seeds a new paragraph's list.
                    assert!(property.get(), "{}", property.name());
                    assert!(property.set(), "{}", property.name());
                    assert!(property.add(), "{}", property.name());
                } else if element.name() == "paragraph" && property.name() == "numFmt" {
                    // Read through the numbering part.
                    assert!(property.get(), "{}", property.name());
                    assert!(!property.set(), "{}", property.name());
                    assert!(!property.add(), "{}", property.name());
                } else {
                    assert!(property.get(), "{}", property.name());
                    assert!(property.set(), "{}", property.name());
                    assert!(property.add(), "{}", property.name());
                }
            } else if element.name() == "hyperlink"
                && matches!(
                    property.name(),
                    "url"
                        | "anchor"
                        | "font"
                        | "size"
                        | "bold"
                        | "italic"
                        | "color"
                        | "underline"
                        | "rStyle"
                )
            {
                // The target and the run formatting seed a new
                // hyperlink; only `url` changes an existing one.
                assert!(property.get(), "hyperlink {}", property.name());
                assert!(property.add(), "hyperlink {}", property.name());
                assert_eq!(property.set(), property.name() == "url");
            } else if element.name() == "hyperlink" && property.name() == "tooltip" {
                // The screen tip is added and set.
                assert!(property.get() && property.set() && property.add());
            } else if element.name() == "cell" {
                let name = property.name();
                assert_eq!(
                    property.get(),
                    !matches!(name, "text" | "fitText"),
                    "{name}"
                );
                assert_eq!(
                    property.set(),
                    !matches!(name, "width" | "vmerge" | "hmerge"),
                    "{name}"
                );
                assert_eq!(
                    property.add(),
                    matches!(
                        name,
                        "text"
                            | "width"
                            | "nowrap"
                            | "hideMark"
                            | "tcFitText"
                            | "direction"
                            | "border.all"
                            | "border.tl2br"
                            | "border.tr2bl"
                    ),
                    "{name}"
                );
            } else if element.name() == "column" {
                // The grid column's width is read, set and
                // added; its text seeds the new cells.
                assert_eq!(property.get(), property.name() == "width");
                assert_eq!(property.set(), property.name() == "width");
                assert!(property.add(), "column {}", property.name());
            } else if element.name() == "comment"
                && matches!(
                    property.name(),
                    "anchoredTo" | "done" | "parentId" | "runStart" | "range"
                )
            {
                // OfficeCLI's comment schema.
                let name = property.name();
                assert_eq!(
                    property.get(),
                    matches!(name, "anchoredTo" | "done" | "parentId")
                );
                assert_eq!(property.set(), name == "done", "comment {name}");
                assert_eq!(property.add(), name != "anchoredTo", "comment {name}");
            } else if matches!(element.name(), "shape" | "textbox") {
                docx::drawing_property(element, property);
            } else if element.name() == "picture" {
                let name = property.name();
                let add = !matches!(name, "relId" | "floating" | "anchor.x" | "anchor.y");
                let set = add && !matches!(name, "anchor" | "hAlign" | "vAlign" | "relativeHeight");
                let get = !matches!(
                    name,
                    "src" | "cropLeft" | "cropTop" | "cropRight" | "cropBottom"
                );
                assert_eq!(
                    (property.add(), property.set(), property.get()),
                    (add, set, get),
                    "picture {name}"
                );
            } else if element.name() == "comment" && property.name() != "id" {
                // Author, initials, date and text seed a new
                // comment; `set` writes them too.
                assert!(property.get(), "comment {}", property.name());
                assert!(property.set(), "comment {}", property.name());
                assert!(property.add(), "comment {}", property.name());
            } else if matches!(
                element.name(),
                "bookmarkEnd" | "permStart" | "permEnd" | "ptab"
            ) {
                assert!(property.add());
                assert_eq!(property.get(), property.name() != "name");
                assert_eq!(property.set(), !matches!(property.name(), "name" | "id"));
            } else if element.name() == "smartart" {
                // Layout, text, name, alternative text and
                // extent seed a new graphic; the projection reads layout,
                // its identifier, the node count and the outline. `set`
                // writes the layout and the outline.
                assert_eq!(
                    property.set(),
                    matches!(property.name(), "layout" | "text"),
                    "smartart {}",
                    property.name()
                );
                assert_eq!(
                    property.add(),
                    !matches!(property.name(), "layoutId" | "nodeCount"),
                    "smartart {}",
                    property.name()
                );
                assert_eq!(
                    property.get(),
                    matches!(
                        property.name(),
                        "layout" | "layoutId" | "nodeCount" | "text"
                    ),
                    "smartart {}",
                    property.name()
                );
            } else if matches!(
                element.name(),
                "style"
                    | "abstractNum"
                    | "num"
                    | "level"
                    | "header"
                    | "footer"
                    | "footnote"
                    | "endnote"
                    | "tab"
                    | "break"
                    | "bookmark"
                    | "formfield"
                    | "field"
                    | "toc"
                    | "watermark"
            ) {
                // The part and mark registries declare each
                // key.
                assert!(
                    property.set() || property.add() || property.get(),
                    "{} {}",
                    element.name(),
                    property.name()
                );
            } else if element.name() == "equation" {
                // An equation's content is read, set and seeded as
                // LaTeX, OMML or (for an equation object) MTEF; its mode
                // and an object's ProgID are read and choose what a new
                // one is; why an object cannot be read is read only.
                let name = property.name();
                assert!(property.get(), "equation {name}");
                assert_eq!(property.add(), name != "error", "equation {name}");
                assert_eq!(
                    property.set(),
                    !matches!(name, "mode" | "progId" | "error"),
                    "equation {name}"
                );
            } else if element.name() == "document" {
                let name = property.name();
                let (get, set) = match name {
                    "theme.name"
                    | "theme.colorScheme"
                    | "theme.fontScheme"
                    | "theme.formatScheme"
                    | "protection"
                    | "protectionEnforced"
                    | "bookFoldPrintingSheets"
                    | "bookFoldReversePrinting"
                    | "doNotDisplayPageBoundaries" => (true, false),
                    "autoSpaceDE"
                    | "autoSpaceDN"
                    | "kinsoku"
                    | "overflowPunct"
                    | "embedFonts"
                    | "embedSystemFonts"
                    | "saveSubsetFonts"
                    | "mirrorMargins"
                    | "gutterAtTop"
                    | "bookFoldPrinting"
                    | "recalcFields"
                    | "defaultTabStop"
                    | "displayBackgroundShape"
                    | "removePersonalInformation"
                    | "removeDateAndTime"
                    | "printFormsData" => (false, true),
                    "extended.company" | "extended.manager" | "extended.template" => (true, true),
                    _ => (true, !name.starts_with("extended.")),
                };
                assert_eq!(property.get(), get, "document {name}");
                assert_eq!(property.set(), set, "document {name}");
                assert!(!property.add(), "document {name}");
            } else if matches!(element.name(), "series" | "axis" | "node") {
                // Chart series and axes read and set the PPTX
                // keys; a SmartArt node reads its level, and its text is
                // write-only.
                assert!(
                    property.set() || property.get(),
                    "{} {}",
                    element.name(),
                    property.name()
                );
            } else if element.name() == "chart" {
                // Chart keys seed a new chart and most are
                // also settable; the registry declares each.
                assert!(
                    property.set() || property.add() || property.get(),
                    "chart {}",
                    property.name()
                );
            } else if element.name() == "section" {
                let name = property.name();
                let read_only = name.starts_with("headerRef")
                    || name.starts_with("footerRef")
                    || name == "colSpaces"
                    || name.starts_with("pgBorders.") && name.matches('.').count() == 2;
                assert_eq!(property.get(), name != "pgBorders", "{name}");
                assert_eq!(property.set(), !read_only, "{name}");
                assert_eq!(property.add(), !read_only, "{name}");
            } else if element.name() == "revision" {
                assert_eq!(property.set(), property.name() == "action");
                assert_eq!(property.get(), property.name() != "action");
                assert!(!property.add());
            } else if element.name() == "sdt" && property.name() == "lock" {
                assert!(property.get() && property.set() && !property.add());
            } else if property.name() == "text" {
                // A hyperlink's display text is write-only.
                assert!(!property.get(), "{} text", element.name());
                assert!(property.set(), "{} text", element.name());
            } else if matches!(element.name(), "table" | "row")
                && matches!(property.name(), "cols" | "rows" | "colWidths" | "data")
            {
                // Seeds of a new table or row.
                assert!(!property.set(), "{} {}", element.name(), property.name());
                assert!(property.add(), "{} {}", element.name(), property.name());
            } else if element.name() == "table"
                && matches!(
                    property.name(),
                    "align"
                        | "layout"
                        | "width"
                        | "indent"
                        | "cellSpacing"
                        | "rowBandSize"
                        | "colBandSize"
                        | "caption"
                        | "description"
                        | "padding.top"
                        | "padding.bottom"
                        | "padding.left"
                        | "padding.right"
                )
            {
                assert!(property.get() && property.set() && !property.add());
            } else if element.name() == "table"
                && (property.name().starts_with("border.") || property.name() == "style")
            {
                // The style and the write-only borders are set
                // and seeded.
                assert_eq!(
                    property.get(),
                    property.name() == "style",
                    "table {}",
                    property.name()
                );
                assert!(property.set(), "table {}", property.name());
                assert!(property.add(), "table {}", property.name());
            } else if element.name() == "row"
                && matches!(
                    property.name(),
                    "height"
                        | "header"
                        | "cantSplit"
                        | "hidden"
                        | "height.exact"
                        | "height.atLeast"
                )
            {
                // The row height and flags are set; the height
                // rules are write-only.
                assert_eq!(
                    property.get(),
                    !property.name().starts_with("height."),
                    "row {}",
                    property.name()
                );
                assert!(property.set(), "row {}", property.name());
                assert!(!property.add(), "row {}", property.name());
            } else {
                assert!(property.get());
                assert!(!property.set());
                assert!(!property.add());
            }
        }
    }
}

#[cfg(feature = "docx")]
#[test]
fn docx_write_context_gaps_are_explicit() {
    use litchi_ops::capabilities::Subject;

    let caps = Capabilities::of(FileFormat::Docx);
    let operation_gaps: Vec<_> = caps
        .gaps()
        .filter(|gap| {
            matches!(
                gap.subject(),
                Subject::Operation { .. } | Subject::OperationWire { .. }
            )
        })
        .collect();
    assert_eq!(
        operation_gaps.len(),
        25 + if cfg!(feature = "encryption") { 8 } else { 0 }
    );

    let subjects: Vec<_> = operation_gaps.iter().map(|gap| gap.subject()).collect();
    for expected in [
        Subject::OperationWire {
            verb: "set",
            element: "paragraph",
            context: "wrapped-or-unproven-selection",
        },
        Subject::OperationWire {
            verb: "set",
            element: "run",
            context: "wrapped-or-unproven-selection",
        },
        Subject::OperationWire {
            verb: "set",
            element: "paragraph/run",
            context: "mixed-paragraph-run-fanout",
        },
        Subject::OperationWire {
            verb: "set",
            element: "paragraph/run",
            context: "managed-transaction",
        },
        Subject::OperationWire {
            verb: "set",
            element: "paragraph/run",
            context: "complex-leaf-content",
        },
        Subject::OperationWire {
            verb: "add",
            element: "paragraph/run",
            context: "managed-transaction",
        },
        Subject::OperationWire {
            verb: "add",
            element: "paragraph",
            context: "wrapped-or-unproven-parent",
        },
        Subject::OperationWire {
            verb: "add",
            element: "run",
            context: "wrapped-or-unproven-parent",
        },
        Subject::OperationWire {
            verb: "remove",
            element: "paragraph/run",
            context: "managed-transaction",
        },
        Subject::OperationWire {
            verb: "remove",
            element: "paragraph/run",
            context: "wrapped-or-unproven-selection",
        },
        Subject::OperationWire {
            verb: "remove",
            element: "paragraph/run",
            context: "complex-leaf-content",
        },
        Subject::OperationWire {
            verb: "move",
            element: "paragraph/run",
            context: "managed-transaction",
        },
        Subject::OperationWire {
            verb: "move",
            element: "paragraph/run",
            context: "wrapped-or-unproven-selection",
        },
        Subject::OperationWire {
            verb: "move",
            element: "paragraph/run",
            context: "complex-leaf-content",
        },
        Subject::OperationWire {
            verb: "swap",
            element: "paragraph/run",
            context: "managed-transaction",
        },
        Subject::OperationWire {
            verb: "swap",
            element: "paragraph/run",
            context: "nested-or-unproven-selection",
        },
        Subject::OperationWire {
            verb: "swap",
            element: "paragraph/run",
            context: "complex-leaf-content",
        },
        Subject::OperationWire {
            verb: "create",
            element: "document",
            context: "strict-conformance",
        },
        Subject::OperationWire {
            verb: "create",
            element: "document",
            context: "noncore-initial-metadata",
        },
    ] {
        assert!(subjects.contains(&expected), "missing {expected:?}");
    }
    #[cfg(feature = "encryption")]
    assert!(subjects.contains(&Subject::OperationWire {
        verb: "save",
        element: "document",
        context: "encrypted-without-reencrypt",
    }));

    let json = serde_json::to_value(caps).unwrap();
    let json_gaps = json["gaps"].as_array().unwrap();
    assert!(json_gaps.iter().any(|gap| {
        gap["subject"] == "operation"
            && gap["verb"] == "set"
            && gap["element"] == "paragraph/run"
            && gap["context"] == "mixed-paragraph-run-fanout"
    }));
    for (verb, context) in [
        ("create", "strict-conformance"),
        ("create", "noncore-initial-metadata"),
    ] {
        assert!(
            json_gaps.iter().any(|gap| {
                gap["subject"] == "operation"
                    && gap["verb"] == verb
                    && gap["element"] == "document"
                    && gap["context"] == context
                    && gap["code"] == "unsupported_capability"
            }),
            "missing serialized create gap {context}"
        );
    }
    #[cfg(feature = "encryption")]
    {
        let encrypted_gap = operation_gaps
            .iter()
            .find(|gap| {
                gap.subject()
                    == Subject::OperationWire {
                        verb: "save",
                        element: "document",
                        context: "encrypted-without-reencrypt",
                    }
            })
            .expect("missing encrypted publication gap");
        assert_eq!(encrypted_gap.code(), Code::DocumentProtected);
        assert!(json_gaps.iter().any(|gap| {
            gap["subject"] == "operation"
                && gap["verb"] == "save"
                && gap["element"] == "document"
                && gap["context"] == "encrypted-without-reencrypt"
                && gap["code"] == "document_protected"
        }));
    }
    assert!(
        caps.element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .operations()
            .set
    );
    assert!(
        caps.element(litchi_ops::ElementKind::Run)
            .unwrap()
            .operations()
            .set
    );
    assert!(
        caps.element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        caps.element(litchi_ops::ElementKind::Run)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        caps.element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        caps.element(litchi_ops::ElementKind::Run)
            .unwrap()
            .operations()
            .remove
    );
}

#[cfg(feature = "xlsx")]
#[test]
fn xlsx_reports_keep_selection_semantic_and_declare_cell_and_sheet_writes() {
    let caps = Capabilities::of(FileFormat::Xlsx);
    assert!(caps.verb(Verb::Get).is_supported());
    assert!(caps.element(litchi_ops::ElementKind::Cell).is_some());
    assert!(caps.element(litchi_ops::ElementKind::Table).is_some());
    for element in caps.elements() {
        assert!(element.paths().all(|(path, _)| {
            !path.contains("<id>") && !path.contains("[@id=") && !path.contains("[@rId=")
        }));
        // Chart writes have their own report test (`tests/charts.rs`),
        // worksheet features theirs (`tests/xlsx_features.rs`),
        // the root's metadata keys theirs (`tests/root_metadata.rs`),
        // rich-text runs theirs (`tests/xlsx_cells_runs.rs`) and
        // equations theirs (`tests/xlsx_equations.rs`).
        if matches!(
            element.name(),
            "workbook"
                | "run"
                | "equation"
                | "chart"
                | "series"
                | "axis"
                | "comment"
                | "hyperlink"
                | "picture"
                | "shape"
                | "conditionalFormatting"
                | "dataValidation"
                | "autofilter"
                | "rowbreak"
                | "colbreak"
                // Defined names, tables and the read-only worksheet objects
                // are checked after this loop.
                | "namedrange"
                | "table"
                | "mergeCell"
                | "pivottable"
                | "sparkline"
                | "slicer"
        ) {
            continue;
        }
        for property in element.properties() {
            // The display key reads the formatted cell and can set a hyperlink label.
            let link_write = (element.name() == "cell"
                && matches!(property.name(), "link" | "tooltip" | "display"))
                || (element.name() == "sheet" && property.name() == "autoFilter");
            // Sheet view, protection and print settings read and write.
            let sheet_setting = element.name() == "sheet"
                && matches!(
                    property.name(),
                    "freeze"
                        | "zoom"
                        | "tabColor"
                        | "protect"
                        | "printArea"
                        | "header"
                        | "footer"
                        | "orientation"
                );
            let cell_write = matches!(element.name(), "cell" | "range")
                && matches!(
                    property.name(),
                    "value"
                        | "formula"
                        | "clear"
                        | "font.bold"
                        | "font.italic"
                        | "strike"
                        | "underline"
                        | "font.name"
                        | "font.size"
                        | "font.color"
                        | "font.outline"
                        | "font.shadow"
                        | "font.condense"
                        | "font.extend"
                        | "font.charset"
                        | "font.family"
                        | "font.scheme"
                        | "alignment.horizontal"
                        | "alignment.vertical"
                        | "alignment.wrapText"
                        | "alignment.shrinkToFit"
                        | "alignment.textRotation"
                        | "alignment.indent"
                        | "alignment.readingOrder"
                        | "alignment.relativeIndent"
                        | "alignment.justifyLastLine"
                        | "protection.locked"
                        | "protection.hidden"
                        | "quotePrefix"
                        | "numberformat"
                        | "fill"
                        | "fillPattern"
                        | "fillBg"
                        | "border.all"
                        | "border"
                        | "border.all.color"
                        | "border.color"
                        | "border.left"
                        | "border.left.color"
                        | "border.right"
                        | "border.right.color"
                        | "border.top"
                        | "border.top.color"
                        | "border.bottom"
                        | "border.bottom.color"
                        | "border.diagonal"
                        | "border.diagonal.color"
                        | "border.diagonalUp"
                        | "border.diagonalDown"
                        | "superscript"
                        | "subscript"
                        | "merge"
                        // The cell type, rich-text runs and
                        // the address of an added cell.
                        | "type"
                        | "runs"
                        | "ref"
                );
            let layout_write = element.name() == "sheet"
                && matches!(
                    property.name(),
                    "direction"
                        | "gridlines"
                        | "headings"
                        | "protection.formatCells"
                        | "protection.insertRows"
                        | "protection.sort"
                        | "protection.autoFilter"
                        | "margin.left"
                        | "margin.right"
                        | "margin.top"
                        | "margin.bottom"
                        | "margin.header"
                        | "margin.footer"
                        | "printTitleRows"
                        | "printTitleCols"
                );
            let write_only = layout_write
                || (cell_write
                    && ((element.name() == "range" && property.name() != "merge")
                        || matches!(
                            property.name(),
                            "value"
                                | "clear"
                                | "border"
                                | "border.all"
                                | "border.color"
                                | "border.all.color"
                                | "runs"
                                | "ref"
                        )))
                || (matches!(element.name(), "row" | "column") && property.name() == "outline")
                || (element.name() == "sheet" && property.name() == "merge");
            assert_eq!(property.get(), !write_only, "{}", property.name());
            let sheet_write = element.name() == "sheet"
                && matches!(property.name(), "name" | "hidden" | "visibility");
            let dimension_write = matches!(element.name(), "row" | "column")
                && matches!(
                    property.name(),
                    "height" | "width" | "hidden" | "outline" | "outlineLevel" | "collapsed"
                );
            assert_eq!(
                property.set(),
                (cell_write && property.name() != "ref")
                    || sheet_write
                    || dimension_write
                    || link_write
                    || layout_write
                    || sheet_setting
                    || (element.name() == "sheet" && property.name() == "merge"),
                "{}",
                property.name()
            );
            // An added cell takes the cell setters; an added sheet takes its
            // tab color and auto-filter.
            let cell_add = element.name() == "cell" && (cell_write || link_write);
            let sheet_add =
                element.name() == "sheet" && matches!(property.name(), "tabColor" | "autoFilter");
            assert_eq!(
                property.add(),
                (sheet_write && property.name() != "visibility") || cell_add || sheet_add,
                "{}",
                property.name()
            );
        }
    }
    // Defined names are edited in place, added and removed.
    let named_range = caps.element(litchi_ops::ElementKind::NamedRange).unwrap();
    let operations = named_range.operations();
    assert!(operations.get && operations.set && operations.add && operations.remove);
    for property in named_range.properties() {
        // Volatility is inferred from the formula, independently of the
        // declaration's procedure flags.
        let writable = property.name() != "volatile";
        assert_eq!(
            (property.get(), property.set(), property.add()),
            (true, writable, writable),
            "namedrange.{}",
            property.name()
        );
    }
    // Table settings are editable; tables are not added through the facade.
    let table = caps.element(litchi_ops::ElementKind::Table).unwrap();
    assert!(table.operations().set);
    for key in [
        "ref",
        "style",
        "headerRow",
        "totalRow",
        "bandedRows",
        "bandedCols",
        "firstCol",
        "lastCol",
    ] {
        let property = table.property(litchi_ops::Key::wire(key)).expect(key);
        assert!(property.get() && property.set(), "table.{key}");
    }
    let pivot = caps.element(litchi_ops::ElementKind::PivotTable).unwrap();
    let operations = pivot.operations();
    assert!(operations.get && operations.query && operations.set);
    assert!(!operations.add && !operations.remove);
    for property in pivot.properties() {
        assert_eq!(property.get(), property.name() != "defaultSubtotal");
        assert!(!property.add());
        assert_eq!(
            property.set(),
            matches!(
                property.name(),
                "name"
                    | "style"
                    | "showRowHeaders"
                    | "showColHeaders"
                    | "showRowStripes"
                    | "showColStripes"
                    | "showLastColumn"
                    | "rowGrandTotals"
                    | "colGrandTotals"
                    | "grandTotalCaption"
                    | "layout"
                    | "subtotals"
                    | "repeatLabels"
                    | "defaultSubtotal"
                    | "blankRows"
                    | "grandTotals"
            )
        );
    }
    let spark = caps.element(litchi_ops::ElementKind::Sparkline).unwrap();
    let ops = spark.operations();
    assert!(ops.get && ops.query && ops.set && ops.add && ops.remove);
    assert_eq!(
        spark
            .properties()
            .filter(|p| p.get() && p.set() && p.add())
            .count(),
        21
    );
    // Merged ranges and slicers are read-only nodes.
    for kind in [
        litchi_ops::ElementKind::MergeCell,
        litchi_ops::ElementKind::Slicer,
    ] {
        let element = caps.element(kind).unwrap();
        let operations = element.operations();
        assert!(operations.get && operations.query, "{kind:?}");
        assert!(
            !operations.set && !operations.add && !operations.remove,
            "{kind:?}"
        );
        assert!(
            element
                .properties()
                .all(|property| property.get() && !property.set())
        );
    }
}

#[cfg(feature = "pptx")]
/// Rich text setters, and the shape fill, geometry and slide transition.
fn pptx_text_format_set(element: &str, property: &str) -> bool {
    let paragraph = matches!(
        property,
        "direction"
            | "level"
            | "indent"
            | "marginLeft"
            | "marginRight"
            | "lineSpacing"
            | "spaceBefore"
            | "spaceAfter"
            | "list"
    );
    let character = matches!(
        property,
        "font.ea" | "font.cs" | "highlight" | "cap" | "spacing" | "kern" | "lang"
    );
    let transform = matches!(property, "rotation" | "flipH" | "flipV");
    let frame = matches!(property, "name" | "alt" | "x" | "y" | "width" | "height");
    let outline = matches!(
        property,
        "lineWidth" | "lineDash" | "lineJoin" | "miterLimit" | "headEnd" | "tailEnd"
    );
    match element {
        "shape" | "placeholder"
            if character
                || (paragraph && property != "level")
                || transform
                || outline
                || matches!(
                    property,
                    "name"
                        | "alt"
                        | "valign"
                        | "wrap"
                        | "textDirection"
                        | "columns"
                        | "margin"
                        | "autoFit"
                        | "fontScale"
                        | "lnSpcReduction"
                        | "line"
                        | "lineCap"
                        | "lineAlign"
                        | "cmpd"
                        | "opacity"
                        | "lineOpacity"
                        | "gradient"
                        | "lineGradient"
                        | "pattern"
                        | "shadow"
                        | "innerShadow"
                        | "glow"
                        | "softEdge"
                        | "reflection"
                ) =>
        {
            true
        },
        "run" if character || property == "baseline" => true,
        "tc" if property.starts_with("border.")
            || matches!(
                property,
                "wrap" | "rowspan" | "colspan" | "merge.right" | "merge.down"
            )
            || matches!(
                property,
                "baseline"
                    | "textDirection"
                    | "direction"
                    | "lineSpacing"
                    | "spaceBefore"
                    | "spaceAfter"
            ) =>
        {
            true
        },
        "ole" if frame => true,
        "group" if frame || transform => true,
        "connector"
            if frame
                || transform
                || outline
                || matches!(
                    property,
                    "color" | "shape" | "from" | "to" | "fromIdx" | "toIdx"
                ) =>
        {
            true
        },
        // PowerPoint derives a table's size from its grid, so only its
        // position is writable through the frame.
        "table"
            if matches!(
                property,
                "style"
                    | "x"
                    | "y"
                    | "alt"
                    | "colWidths"
                    | "rowHeight"
                    | "border.horizontal"
                    | "border.vertical"
                    | "border.left"
                    | "border.right"
                    | "border.top"
                    | "border.bottom"
                    | "border.all"
            ) =>
        {
            true
        },
        "picture"
            if transform
                || matches!(
                    property,
                    "crop"
                        | "cropLeft"
                        | "cropRight"
                        | "cropTop"
                        | "cropBottom"
                        | "opacity"
                        | "compressionState"
                        | "brightness"
                        | "contrast"
                ) =>
        {
            true
        },
        "shape" | "placeholder" => matches!(
            property,
            "bold"
                | "italic"
                | "size"
                | "color"
                | "font"
                | "font.latin"
                | "align"
                | "fill"
                | "geometry"
                | "adj"
                | "link"
                | "tooltip"
                | "underline"
                | "strike"
        ),
        "paragraph" => matches!(
            property,
            "align"
                | "level"
                | "indent"
                | "marginLeft"
                | "marginRight"
                | "lineSpacing"
                | "tabs"
                | "list"
                | "lang"
                | "size"
                | "text"
                | "bold"
                | "italic"
                | "color"
                | "font"
                | "underline"
                | "strike"
        ),
        "run" => matches!(
            property,
            "font.latin"
                | "size"
                | "bold"
                | "italic"
                | "color"
                | "text"
                | "font"
                | "link"
                | "tooltip"
                | "underline"
                | "strike"
        ),
        // The click action; a picture's frame, alternative
        // text and image.
        "picture" => matches!(
            property,
            "link" | "tooltip" | "x" | "y" | "width" | "height" | "alt" | "src"
        ),
        "group" => matches!(property, "link" | "tooltip"),
        "tc" => matches!(
            property,
            "fill"
                | "text"
                | "bold"
                | "italic"
                | "size"
                | "color"
                | "font"
                | "align"
                | "valign"
                | "padding"
                | "padding.left"
                | "padding.right"
                | "padding.top"
                | "padding.bottom"
                | "underline"
                | "strike"
        ),
        "notes" => property == "text",
        "slide" => matches!(
            property,
            "notes"
                | "transition"
                | "advanceTime"
                | "advanceClick"
                | "background"
                | "background.alpha"
                | "background.mode"
                | "background.scale"
        ),
        // Modern comment threads and replies.
        "modernComment" => matches!(
            property,
            "text" | "author" | "initials" | "created" | "resolved"
        ),
        "reply" => matches!(property, "text" | "author" | "initials" | "created"),
        // Author, initials and date.
        "comment" => matches!(
            property,
            "text" | "x" | "y" | "author" | "initials" | "date"
        ),
        // Table rows.
        "tr" => property == "height",
        _ => false,
    }
}

#[cfg(feature = "pptx")]
/// What a new paragraph or run takes on `add`: its text and
/// formatting, but not a run's click action.
fn pptx_text_add(element: &str, property: &str) -> bool {
    (matches!(element, "paragraph" | "run")
        && pptx_text_format_set(element, property)
        && !matches!(property, "link" | "tooltip"))
        || (element == "tr" && pptx_row_add(property))
        || (element == "table"
            && matches!(
                property,
                "name"
                    | "rows"
                    | "cols"
                    | "x"
                    | "y"
                    | "width"
                    | "height"
                    | "data"
                    | "style"
                    | "colWidths"
                    | "rowHeight"
                    | "firstRow"
                    | "lastRow"
                    | "firstCol"
                    | "lastCol"
                    | "bandedRows"
                    | "bandedCols"
                    | "border.horizontal"
                    | "border.vertical"
                    | "border.left"
                    | "border.right"
                    | "border.top"
                    | "border.bottom"
                    | "border.all"
                    | "headerFill"
                    | "bodyFill"
            ))
}

#[cfg(feature = "pptx")]
/// A new row's keys: its height, OfficeCLI's `cols` check and
/// the `c1`…`c20` seed texts.
fn pptx_row_add(property: &str) -> bool {
    matches!(property, "height" | "cols")
        || property
            .strip_prefix('c')
            .and_then(|number| number.parse::<u8>().ok())
            .is_some_and(|number| (1..=20).contains(&number))
}

#[cfg(feature = "pptx")]
/// Text-box formatting a shape takes on `add`.
fn pptx_shape_add(property: &str) -> bool {
    matches!(property, "text" | "x" | "y" | "width" | "height")
        || (pptx_text_format_set("shape", property) && property != "alt")
}

#[cfg(feature = "pptx")]
/// Write-only rich text entries (no ordinary read of the same key).
fn pptx_write_only(element: &str, property: &str) -> bool {
    match element {
        "paragraph" => matches!(
            property,
            "text" | "bold" | "italic" | "color" | "font" | "underline" | "strike"
        ),
        "run" => matches!(property, "text" | "font"),
        "tc" => {
            !property.starts_with("border.")
                && !matches!(
                    property,
                    "fill"
                        | "baseline"
                        | "textDirection"
                        | "valign"
                        | "padding.left"
                        | "padding.right"
                        | "padding.top"
                        | "padding.bottom"
                        | "rowspan"
                        | "colspan"
                        | "hmerge"
                        | "wrap"
                        | "direction"
                        | "lineSpacing"
                        | "spaceBefore"
                        | "spaceAfter"
                        | "vmerge"
                )
        },
        "slide" => matches!(property, "notes" | "title" | "text"),
        "picture" => property == "src",
        "tr" => property != "height" && pptx_row_add(property),
        "table" => matches!(property, "data" | "headerFill" | "bodyFill"),
        "connector" => matches!(property, "from" | "to" | "fromIdx" | "toIdx"),
        // A comment's reading direction, on add.
        "comment" => property == "direction",
        _ => false,
    }
}

#[cfg(feature = "pptx")]
#[test]
fn pptx_reports_selection_and_structural_writes() {
    let caps = Capabilities::of(FileFormat::Pptx);
    assert!(caps.verb(Verb::Get).is_supported());
    assert!(caps.verb(Verb::Add).is_supported());
    for verb in [Verb::Move, Verb::Swap] {
        assert!(caps.verb(verb).is_supported(), "{verb:?}");
    }
    assert!(caps.verb(Verb::Remove).is_supported());
    assert!(caps.element(litchi_ops::ElementKind::Slide).is_some());
    assert!(caps.element(litchi_ops::ElementKind::Shape).is_some());
    for element in caps.elements() {
        assert!(element.paths().all(|(path, _)| {
            !path.contains("<id>") && !path.contains("[@id=") && !path.contains("[@rId=")
        }));
        // Chart, SmartArt and the other
        // elements' writes have their own report tests (`tests/charts.rs`,
        // `tests/smartart.rs`, `tests/pptx_elements.rs`), and so do the
        // root's metadata keys (`tests/root_metadata.rs`).
        if matches!(
            element.name(),
            "presentation"
                | "chart"
                | "series"
                | "axis"
                | "smartart"
                | "node"
                | "theme"
                | "slideMaster"
                | "slideLayout"
                | "col"
                | "hyperlink"
                | "video"
                | "audio"
                | "media"
                // Equation writes have their own test (`tests/pptx_equations.rs`).
                | "equation"
        ) {
            continue;
        }
        for property in element.properties() {
            let text_write =
                matches!(element.name(), "shape" | "placeholder") && property.name() == "text";
            assert_eq!(
                property.get(),
                !text_write && !pptx_write_only(element.name(), property.name()),
                "{}",
                property.name()
            );
            let shape_geometry_write = matches!(element.name(), "shape" | "placeholder")
                && matches!(property.name(), "x" | "y" | "width" | "height");
            assert_eq!(
                property.set(),
                text_write
                    || shape_geometry_write
                    || pptx_text_format_set(element.name(), property.name())
                    || (element.name() == "slide"
                        && matches!(property.name(), "name" | "hidden" | "layout"))
                    // A table-level set.
                    || (element.name() == "table"
                        && matches!(
                            property.name(),
                            "name"
                                | "firstRow"
                                | "lastRow"
                                | "firstCol"
                                | "lastCol"
                                | "bandedRows"
                                | "bandedCols"
                        )),
                "{}",
                property.name()
            );
            let slide_add = element.name() == "slide"
                && matches!(
                    property.name(),
                    "layout"
                        | "name"
                        | "hidden"
                        | "title"
                        | "text"
                        | "advanceTime"
                        | "advanceClick"
                        | "background"
                );
            // Notes and placeholders on add.
            let notes_add = element.name() == "notes" && property.name() == "text";
            let placeholder_add =
                element.name() == "placeholder" && matches!(property.name(), "phType" | "text");
            let shape_add = element.name() == "shape" && pptx_shape_add(property.name());
            let picture_add = element.name() == "picture"
                && (property.name() == "name" || pptx_text_format_set("picture", property.name()));
            let comment_add = element.name() == "comment"
                && matches!(
                    property.name(),
                    "text" | "author" | "initials" | "date" | "x" | "y" | "direction"
                );
            let modern_add = element.name() == "modernComment"
                && matches!(
                    property.name(),
                    "text" | "author" | "initials" | "created" | "resolved" | "parent"
                );
            assert_eq!(
                property.add(),
                slide_add
                    || (element.name() == "connector"
                        && pptx_text_format_set("connector", property.name()))
                    || shape_add
                    || picture_add
                    || comment_add
                    || modern_add
                    || notes_add
                    || placeholder_add
                    || pptx_text_add(element.name(), property.name()),
                "{} / {}",
                element.name(),
                property.name()
            );
        }
    }
    for kind in [
        "picture",
        "table",
        "chart",
        "group",
        "connector",
        "smartart",
        "ole",
    ] {
        let operations = caps.element_named(kind).unwrap().operations();
        assert!(operations.remove, "{kind}");
        // Charts and SmartArt are settable,
        // pictures and groups take a click action, and tables
        // their name and style switches.
        assert_eq!(
            operations.set,
            matches!(
                kind,
                "chart" | "smartart" | "picture" | "group" | "table" | "connector" | "ole"
            ),
            "{kind}"
        );
    }
    let slide = caps.element(litchi_ops::ElementKind::Slide).unwrap();
    assert!(slide.operations().set);
    assert!(slide.operations().add);
    assert!(slide.operations().remove);
    assert!(
        slide
            .property(litchi_ops::Key::wire("layout"))
            .unwrap()
            .add()
    );
    for property in slide.properties() {
        assert_eq!(
            property.add(),
            matches!(
                property.name(),
                "layout"
                    | "name"
                    | "hidden"
                    | "title"
                    | "text"
                    | "advanceTime"
                    | "advanceClick"
                    | "background"
            ),
            "{}",
            property.name()
        );
    }
    let shape = caps.element(litchi_ops::ElementKind::Shape).unwrap();
    assert!(shape.operations().add);
    assert!(shape.operations().remove);
    for property in shape.properties() {
        let add = pptx_shape_add(property.name());
        assert_eq!(property.add(), add, "{}", property.name());
    }
    let placeholder = caps.element(litchi_ops::ElementKind::Placeholder).unwrap();
    // Placeholder insertion.
    assert!(placeholder.operations().add);
    assert!(placeholder.operations().remove);
    for property in placeholder.properties() {
        assert_eq!(
            property.add(),
            matches!(property.name(), "phType" | "text"),
            "{}",
            property.name()
        );
        assert_eq!(
            property.set(),
            matches!(property.name(), "text" | "x" | "y" | "width" | "height")
                || pptx_text_format_set("placeholder", property.name()),
            "{}",
            property.name()
        );
    }
    assert!(
        caps.gaps()
            .find(|gap| {
                gap.subject()
                    == litchi_ops::capabilities::Subject::OperationWire {
                        verb: "add",
                        element: "slide",
                        context: "source-owner",
                    }
            })
            .is_none()
    );
    assert!(
        caps.gaps()
            .find(|gap| {
                gap.subject()
                    == litchi_ops::capabilities::Subject::OperationWire {
                        verb: "add",
                        element: "shape",
                        context: "source-owner",
                    }
            })
            .is_none()
    );
    let placement_gap = caps
        .gaps()
        .find(|gap| {
            gap.subject()
                == litchi_ops::capabilities::Subject::OperationWire {
                    verb: "add",
                    element: "shape",
                    context: "non-append-placement",
                }
        })
        .expect("non-append shape placement remains an explicit capability gap");
    assert_eq!(placement_gap.code(), Code::UnsupportedCapability);
    for (verb, context) in [("move", "positional-owner"), ("swap", "positional-owner")] {
        let gap = caps
            .gaps()
            .find(|gap| {
                gap.subject()
                    == litchi_ops::capabilities::Subject::OperationWire {
                        verb,
                        element: "slide",
                        context,
                    }
            })
            .unwrap_or_else(|| panic!("source-backed slide {verb} remains an explicit gap"));
        assert_eq!(gap.code(), Code::UnsupportedCapability);
        assert_eq!(gap.follow_up(), "PPTX positional-owner slide ordering");
        assert_eq!(
            gap.reason(),
            "source-backed PPTX slide ordering maintains p14 sections but still refuses outline slide lists, numeric presentation ranges, and unknown or opaque metadata extensions"
        );
    }
    assert!(
        caps.gaps()
            .find(|gap| {
                gap.subject()
                    == litchi_ops::capabilities::Subject::OperationWire {
                        verb: "remove",
                        element: "slide",
                        context: "source-owner",
                    }
            })
            .is_none()
    );
    for (context, follow_up, reason) in [
        (
            "dependency-topology",
            "PPTX dependency-aware slide removal",
            "native PPTX slide removal removes the notes, comments, pictures, media and other Parts the slide owns exclusively and keeps shared ones; a slide another slide jumps to, or whose relationships name a missing Part, is still refused",
        ),
        (
            "canonical-target",
            "PPTX equivalent relationship-target spellings",
            "source-backed PPTX slide removal requires canonical owner-relative relationship targets so inverse replay can restore the original OPC spelling",
        ),
    ] {
        let gap = caps
            .gaps()
            .find(|gap| {
                gap.subject()
                    == litchi_ops::capabilities::Subject::OperationWire {
                        verb: "remove",
                        element: "slide",
                        context,
                    }
            })
            .unwrap_or_else(|| panic!("slide removal gap {context} is missing"));
        assert_eq!(gap.code(), Code::UnsupportedCapability);
        assert_eq!(gap.follow_up(), follow_up);
        assert_eq!(gap.reason(), reason);
    }
    for (context, follow_up, reason) in [
        (
            "dependency-topology",
            "PPTX dependency-aware shape removal",
            "shape removal refuses retained connector or animation references to removed IDs; source-backed removal preserves unused relationships and parts, while eager removal prunes unreachable relationship closure",
        ),
        (
            "master-or-layout",
            "PPTX master and layout shape removal",
            "shape removal requires a slide-owned shape",
        ),
    ] {
        let gap = caps
            .gaps()
            .find(|gap| {
                gap.subject()
                    == litchi_ops::capabilities::Subject::OperationWire {
                        verb: "remove",
                        element: "shape",
                        context,
                    }
            })
            .unwrap_or_else(|| panic!("shape removal gap {context} is missing"));
        assert_eq!(gap.code(), Code::UnsupportedCapability);
        assert_eq!(gap.follow_up(), follow_up);
        assert_eq!(gap.reason(), reason);
    }
}

#[cfg(feature = "ppt")]
#[test]
fn ppt_reports_unified_reads_and_keeps_writes_granular() {
    let format = Capabilities::of(FileFormat::Ppt);
    for verb in [
        Verb::Get,
        Verb::Find,
        Verb::Query,
        Verb::View,
        Verb::Set,
        Verb::Edit,
        Verb::Batch,
    ] {
        assert!(format.verb(verb).is_supported(), "PPT {verb:?}");
    }
    assert!(format.verb(Verb::Save).is_supported());
    assert!(format.verb(Verb::Create).is_supported());
    for verb in [Verb::Add, Verb::Remove, Verb::Move, Verb::Swap] {
        assert!(format.verb(verb).is_supported(), "PPT {verb:?}");
    }
    for name in ["notes", "paragraph"] {
        let element = format.element_named(name).expect("text element");
        assert!(
            element.operations().get && element.operations().set,
            "PPT {name}"
        );
        assert!(
            element
                .property(litchi_ops::Key::wire("text"))
                .expect("text")
                .set(),
            "PPT {name}.text"
        );
    }
    for name in ["shape", "placeholder"] {
        let element = format.element_named(name).expect("shape element");
        let flip = element.property(litchi_ops::Key::wire("flipH")).unwrap();
        assert!(flip.get());
        assert_eq!(flip.set(), name == "shape", "PPT {name}.flipH");
        let label = element.property(litchi_ops::Key::wire("name")).unwrap();
        assert!(label.get() && label.set(), "PPT {name}.name");
        for key in [
            "text", "x", "y", "width", "height", "flipV", "rotation", "alt", "fill", "align",
        ] {
            assert!(
                element
                    .property(litchi_ops::Key::wire(key))
                    .expect("setter property")
                    .set(),
                "PPT {name}.{key}"
            );
        }
        let identity = if name == "shape" {
            "shapeType"
        } else {
            "placeholderType"
        };
        assert!(
            !element
                .property(litchi_ops::Key::wire(identity))
                .expect("read-only property")
                .set()
        );
    }
    assert!(
        format
            .element(litchi_ops::ElementKind::Slide)
            .expect("slide")
            .property(litchi_ops::Key::wire("hidden"))
            .expect("hidden")
            .set()
    );
    for name in ["presentation", "slide", "shape", "picture"] {
        let element = format
            .element_named(name)
            .unwrap_or_else(|| panic!("missing PPT {name}"));
        let operations = element.operations();
        assert!(operations.get, "PPT {name} is readable");
        assert!(operations.set, "PPT {name} setter");
        assert_eq!(
            operations.add,
            matches!(name, "slide" | "shape"),
            "PPT {name} insertion"
        );
        assert_eq!(operations.remove, name == "slide", "PPT {name} removal");
    }

    let bytes = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ole/ppt/SampleShow.ppt"
    ))
    .unwrap();
    let released = litchi_ops::open_bytes_with(
        bytes,
        &litchi_ops::OpenOptions::default().retain_source(false),
    )
    .unwrap();
    assert_eq!(released.capabilities().retains_source(), Some(false));
    for verb in [Verb::Get, Verb::Find, Verb::Query, Verb::View] {
        assert!(
            released.capabilities().verb(verb).is_supported(),
            "PPT {verb:?}"
        );
    }
    assert_eq!(
        released.capabilities().verb(Verb::Save).code(),
        Some(Code::UnsupportedCapability)
    );
    for verb in [
        Verb::Set,
        Verb::Add,
        Verb::Remove,
        Verb::Move,
        Verb::Swap,
        Verb::Edit,
        Verb::Batch,
    ] {
        assert_eq!(
            released.capabilities().verb(verb).code(),
            Some(Code::UnsupportedCapability)
        );
    }
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .remove
    );
    for name in ["presentation", "slide", "shape", "placeholder", "picture"] {
        assert!(
            !released
                .capabilities()
                .element_named(name)
                .expect("element")
                .operations()
                .set
        );
        assert!(
            released
                .capabilities()
                .element_named(name)
                .expect("element")
                .properties()
                .all(|property| !property.set())
        );
    }
    assert!(released.capabilities().verb(Verb::Create).is_supported());
    assert!(released.root().is_ok());
}

#[cfg(feature = "pptx")]
#[test]
fn pptx_structural_capabilities_follow_owner_and_retention_policy() {
    use litchi_ops::{OpenOptions, SourceMode};
    let bytes = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/pptx/sample.pptx"
    ))
    .unwrap();

    let source = litchi_ops::open_bytes_with(
        bytes.clone(),
        &OpenOptions::new().source_mode(SourceMode::Auto),
    )
    .unwrap();
    let source_caps = source.capabilities();
    assert!(source_caps.verb(Verb::Add).is_supported());
    for verb in [Verb::Move, Verb::Swap] {
        assert!(source_caps.verb(verb).is_supported(), "{verb:?}");
    }
    assert!(source_caps.verb(Verb::Remove).is_supported());
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .property(litchi_ops::Key::wire("layout"))
            .unwrap()
            .add()
    );
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Shape)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Shape)
            .unwrap()
            .operations()
            .remove
    );
    for property in source_caps
        .element(litchi_ops::ElementKind::Shape)
        .unwrap()
        .properties()
    {
        let add = pptx_shape_add(property.name());
        assert_eq!(property.add(), add, "{}", property.name());
        let set = matches!(property.name(), "text" | "x" | "y" | "width" | "height")
            || pptx_text_format_set("shape", property.name());
        assert_eq!(property.set(), set, "{}", property.name());
    }
    // Placeholder insertion follows shape insertion.
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Placeholder)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        source_caps
            .element(litchi_ops::ElementKind::Placeholder)
            .unwrap()
            .operations()
            .remove
    );
    for property in source_caps
        .element(litchi_ops::ElementKind::Placeholder)
        .unwrap()
        .properties()
    {
        assert_eq!(
            property.add(),
            matches!(property.name(), "phType" | "text"),
            "{}",
            property.name()
        );
        assert_eq!(
            property.set(),
            matches!(property.name(), "text" | "x" | "y" | "width" | "height")
                || pptx_text_format_set("placeholder", property.name()),
            "{}",
            property.name()
        );
    }
    for element in source_caps.elements() {
        assert_eq!(
            element.operations().remove,
            matches!(
                element.name(),
                "slide"
                    | "shape"
                    | "placeholder"
                    | "picture"
                    | "table"
                    | "chart"
                    | "group"
                    | "connector"
                    | "smartart"
                    | "node"
                    | "ole"
                    | "col"
                    | "hyperlink"
                    | "video"
                    | "audio"
                    | "media"
                    | "paragraph"
                    | "run"
                    | "linebreak"
                    | "tr"
                    | "comment"
                    | "modernComment"
                    | "reply"
                    | "equation"
            ),
            "{}",
            element.name()
        );
    }

    let eager = litchi_ops::open_bytes_with(
        bytes.clone(),
        &OpenOptions::new().source_mode(SourceMode::Eager),
    )
    .unwrap();
    let eager_caps = eager.capabilities();
    assert!(eager_caps.verb(Verb::Add).is_supported());
    assert!(eager_caps.verb(Verb::Remove).is_supported());
    assert!(eager_caps.verb(Verb::Move).is_supported());
    assert!(eager_caps.verb(Verb::Swap).is_supported());
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .remove
    );
    for element in eager_caps.elements() {
        assert_eq!(
            element.operations().remove,
            matches!(
                element.name(),
                "slide"
                    | "shape"
                    | "placeholder"
                    | "picture"
                    | "table"
                    | "chart"
                    | "group"
                    | "connector"
                    | "smartart"
                    | "node"
                    | "ole"
                    | "col"
                    | "hyperlink"
                    | "video"
                    | "audio"
                    | "media"
                    | "paragraph"
                    | "run"
                    | "linebreak"
                    | "tr"
                    | "comment"
                    | "modernComment"
                    | "reply"
                    | "equation"
            ),
            "{}",
            element.name()
        );
    }
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .property(litchi_ops::Key::wire("layout"))
            .unwrap()
            .add()
    );
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Shape)
            .unwrap()
            .operations()
            .add
    );
    for property in eager_caps
        .element(litchi_ops::ElementKind::Shape)
        .unwrap()
        .properties()
    {
        let add = pptx_shape_add(property.name());
        assert_eq!(property.add(), add, "{}", property.name());
        let set = matches!(property.name(), "text" | "x" | "y" | "width" | "height")
            || pptx_text_format_set("shape", property.name());
        assert_eq!(property.set(), set, "{}", property.name());
    }
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Shape)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Placeholder)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        eager_caps
            .element(litchi_ops::ElementKind::Placeholder)
            .unwrap()
            .operations()
            .remove
    );
    for property in eager_caps
        .element(litchi_ops::ElementKind::Placeholder)
        .unwrap()
        .properties()
    {
        assert_eq!(
            property.add(),
            matches!(property.name(), "phType" | "text"),
            "{}",
            property.name()
        );
        assert_eq!(
            property.set(),
            matches!(property.name(), "text" | "x" | "y" | "width" | "height")
                || pptx_text_format_set("placeholder", property.name()),
            "{}",
            property.name()
        );
    }

    let released = litchi_ops::open_bytes_with(
        bytes,
        &OpenOptions::new()
            .retain_source(false)
            .source_mode(SourceMode::Eager),
    )
    .unwrap();
    assert_eq!(
        released.capabilities().verb(Verb::Add).code(),
        Some(Code::UnsupportedCapability)
    );
    assert_eq!(
        released.capabilities().verb(Verb::Remove).code(),
        Some(Code::UnsupportedCapability)
    );
    for verb in [Verb::Move, Verb::Swap] {
        assert_eq!(
            released.capabilities().verb(verb).code(),
            Some(Code::UnsupportedCapability),
            "{verb:?}"
        );
    }
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Slide)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Shape)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Shape)
            .unwrap()
            .operations()
            .remove
    );
    for property in released
        .capabilities()
        .element(litchi_ops::ElementKind::Shape)
        .unwrap()
        .properties()
    {
        assert!(!property.add(), "{}", property.name());
    }
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Placeholder)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        !released
            .capabilities()
            .element(litchi_ops::ElementKind::Placeholder)
            .unwrap()
            .operations()
            .remove
    );
    for property in released
        .capabilities()
        .element(litchi_ops::ElementKind::Placeholder)
        .unwrap()
        .properties()
    {
        assert!(!property.add(), "{}", property.name());
    }
}

#[cfg(feature = "xlsb")]
#[test]
fn xlsb_reports_keep_selection_semantic_and_declare_sheet_and_cell_writes() {
    let caps = Capabilities::of(FileFormat::Xlsb);
    assert!(
        caps.element(litchi_ops::ElementKind::Sheet)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        caps.element(litchi_ops::ElementKind::Sheet)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        !caps
            .element(litchi_ops::ElementKind::Workbook)
            .unwrap()
            .operations()
            .add
    );
    assert!(caps.verb(Verb::Get).is_supported());
    assert!(caps.verb(Verb::Set).is_supported());
    assert!(caps.verb(Verb::Add).is_supported());
    assert!(caps.verb(Verb::Remove).is_supported());
    assert!(caps.verb(Verb::Save).is_supported());
    assert!(caps.element(litchi_ops::ElementKind::Cell).is_some());
    let computed_value = caps
        .gaps()
        .find(|gap| {
            matches!(
                gap.subject(),
                litchi_ops::capabilities::Subject::PropertyWire {
                    element: "cell",
                    key: "computedValue"
                }
            )
        })
        .expect("computed values in cell views remain an explicit XLSB capability gap");
    assert_eq!(
        computed_value.follow_up(),
        "follow-up: project computed values in cell views"
    );
    // Import and evaluation are worksheet verbs.
    assert!(caps.verb(Verb::Import).is_supported());
    assert!(caps.verb(Verb::Evaluate).is_supported());
    for context in [
        "order-opaque-dependencies",
        "removed-scoped-names",
        "textual-references",
    ] {
        assert!(
            caps.gaps().any(|gap| {
                matches!(
                    gap.subject(),
                    litchi_ops::capabilities::Subject::OperationWire {
                        verb: "remove",
                        element: "sheet",
                        context: actual,
                    } if actual == context
                ) || matches!(
                    gap.subject(),
                    litchi_ops::capabilities::Subject::Operation {
                        verb: Verb::Remove,
                        element: litchi_ops::ElementKind::Sheet,
                        context: actual,
                    } if actual == context
                )
            }),
            "missing XLSB sheet-removal gap: {context}"
        );
    }
    let named_range = caps.element(litchi_ops::ElementKind::NamedRange).unwrap();
    assert_eq!(
        named_range
            .properties()
            .map(|property| property.name())
            .collect::<Vec<_>>(),
        vec!["name", "ref", "scope", "comment", "hidden"]
    );
    let cell = caps.element(litchi_ops::ElementKind::Cell).unwrap();
    // The native number-format id stays a raw key, as in XLSX.
    assert!(cell.property(litchi_ops::Key::wire("numFmtId")).is_none());
    // Font, fill, border and protection records project as read-only keys.
    for read_only in [
        "protection.locked",
        "font.scheme",
        "fillPattern",
        "border.diagonal",
        "richtext",
    ] {
        let property = cell
            .property(litchi_ops::Key::wire(read_only))
            .expect(read_only);
        assert!(property.get() && !property.set(), "{read_only}");
    }
    // Formatting reads and writes.
    for supported in ["font.bold", "fill", "border.left", "numberformat"] {
        let property = cell
            .property(litchi_ops::Key::wire(supported))
            .expect("advertised");
        assert!(property.get() && property.set(), "{supported}");
    }
    for element in caps.elements() {
        assert!(element.paths().all(|(path, _)| {
            !path.contains("<id>") && !path.contains("[@id=") && !path.contains("[@rId=")
        }));
        // The cell setters (also accepted by ranges) and `merge`.
        const CELL_WRITES: &[&str] = &[
            "value",
            "formula",
            "clear",
            "font.bold",
            "font.italic",
            "strike",
            "underline",
            "font.name",
            "font.size",
            "font.color",
            "fill",
            "border.all",
            "border.all.color",
            "border.left",
            "border.left.color",
            "border.right",
            "border.right.color",
            "border.top",
            "border.top.color",
            "border.bottom",
            "border.bottom.color",
            "numberformat",
            "alignment.horizontal",
            "alignment.vertical",
            "alignment.wrapText",
            "alignment.textRotation",
            "alignment.indent",
            "alignment.shrinkToFit",
            "alignment.readingOrder",
        ];
        // The worksheet features use the XLSX feature tables.
        if [
            "comment",
            "hyperlink",
            "picture",
            "shape",
            "conditionalFormatting",
            "dataValidation",
            "autofilter",
            "rowbreak",
            "colbreak",
        ]
        .contains(&element.name())
        {
            let operations = element.operations();
            assert!(
                operations.get && operations.set && operations.add && operations.remove,
                "{}",
                element.name()
            );
            continue;
        }
        // Tables, chart labels, rich-text runs and the read-only worksheet
        // objects are checked after this loop.
        if [
            "table",
            "chart",
            "axis",
            "series",
            "run",
            "mergeCell",
            "pivottable",
            "sparkline",
            "slicer",
        ]
        .contains(&element.name())
        {
            continue;
        }
        for property in element.properties() {
            let name = property.name();
            let sheet_setting = element.name() == "sheet"
                && matches!(
                    name,
                    "direction"
                        | "freeze"
                        | "zoom"
                        | "tabColor"
                        | "protect"
                        | "printArea"
                        | "header"
                        | "footer"
                        | "orientation"
                        | "autoFilter"
                );
            let metadata = element.name() == "workbook"
                && matches!(
                    name,
                    "title"
                        | "author"
                        | "subject"
                        | "keywords"
                        | "description"
                        | "category"
                        | "lastModifiedBy"
                        | "revisionNumber"
                        | "created"
                        | "modified"
                        | "extended.company"
                        | "extended.manager"
                        | "extended.template"
                );
            let payload = matches!(element.name(), "cell" | "range")
                && matches!(name, "value" | "clear" | "border.all" | "border.all.color");
            let range_write_only = element.name() == "range" && name != "merge";
            let dimension = matches!(element.name(), "row" | "column");
            let payload = payload || dimension && matches!(name, "outline" | "autofit");
            assert_eq!(
                property.get(),
                !(payload
                    || range_write_only
                    || matches!(
                        (element.name(), name),
                        ("cell", "ref") | ("sheet", "direction")
                    )),
                "{}.{name}",
                element.name()
            );
            assert_eq!(
                property.set(),
                (element.name() == "sheet" && matches!(name, "name" | "hidden" | "visibility"))
                    || metadata
                    || sheet_setting
                    || (element.name() == "workbook"
                        && (name == "workbook.date1904" || name.starts_with("calc.")))
                    || (dimension && !matches!(name, "customWidth" | "customHeight"))
                    || (element.name() == "cell" && matches!(name, "link" | "tooltip"))
                    || (element.name() == "namedrange" && name == "ref")
                    || (element.name() == "cell" && CELL_WRITES.contains(&name))
                    || (element.name() == "range"
                        && (CELL_WRITES.contains(&name) || name == "merge")),
                "{}.{}",
                element.name(),
                property.name()
            );
            let sheet_add = (element.name() == "sheet"
                && matches!(
                    property.name(),
                    "name" | "hidden" | "visibility" | "tabColor" | "autoFilter"
                ))
                || (element.name() == "namedrange"
                    && matches!(property.name(), "name" | "ref" | "scope"));
            assert_eq!(
                property.add(),
                sheet_add
                    || (element.name() == "cell"
                        && (CELL_WRITES.contains(&name)
                            || matches!(name, "link" | "tooltip" | "ref"))),
                "{}.{}",
                element.name(),
                property.name()
            );
        }
    }
    // Table settings and chart labels are editable in place.
    for (kind, keys) in [
        (
            litchi_ops::ElementKind::Table,
            &[
                "ref",
                "style",
                "headerRow",
                "totalRow",
                "bandedRows",
                "bandedCols",
                "firstCol",
                "lastCol",
            ][..],
        ),
        (litchi_ops::ElementKind::Chart, &["title", "legend"][..]),
        (litchi_ops::ElementKind::Axis, &["title", "min", "max"][..]),
    ] {
        let element = caps.element(kind).unwrap();
        assert!(element.operations().set, "{kind:?}");
        for &key in keys {
            let property = element.property(litchi_ops::Key::wire(key)).expect(key);
            assert!(property.get() && property.set(), "{kind:?}.{key}");
        }
    }
    // Rich-text runs read their formatting and replace their text.
    let run = caps.element(litchi_ops::ElementKind::Run).unwrap();
    assert!(run.operations().get && run.operations().set && !run.operations().add);
    for property in run.properties() {
        assert_eq!(
            property.set(),
            property.name() == "text",
            "run.{}",
            property.name()
        );
    }
    // Merged ranges, pivot tables, sparklines and slicers are read-only nodes.
    for kind in [
        litchi_ops::ElementKind::MergeCell,
        litchi_ops::ElementKind::PivotTable,
        litchi_ops::ElementKind::Sparkline,
        litchi_ops::ElementKind::Slicer,
    ] {
        let element = caps.element(kind).unwrap();
        let operations = element.operations();
        assert!(operations.get && operations.query, "{kind:?}");
        assert!(
            !operations.set && !operations.add && !operations.remove,
            "{kind:?}"
        );
        assert!(
            element
                .properties()
                .all(|property| property.get() && !property.set())
        );
    }
}

#[cfg(all(feature = "docx", feature = "xlsx"))]
#[test]
fn available_and_pending_reads_have_distinct_reports() {
    assert!(
        Capabilities::of(FileFormat::Docx)
            .verb(Verb::Get)
            .is_supported()
    );
    // RTF is a read adapter when its feature is enabled. Focused builds keep
    // the whole-format refusal as the authoritative answer.
    let rtf = Capabilities::of(FileFormat::Rtf);
    if cfg!(feature = "rtf") {
        assert!(rtf.verb(Verb::Get).is_supported());
        assert!(
            rtf.element(litchi_ops::ElementKind::Document)
                .unwrap()
                .operations()
                .get
        );
    } else {
        assert!(!rtf.verb(Verb::Get).is_supported());
    }
    #[cfg(feature = "pptx")]
    {
        let file = litchi_ops::open(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/ooxml/pptx/smartart-cycle-matrix.pptx"
        ))
        .unwrap();
        assert_eq!(
            file.root().unwrap().kind(),
            litchi_ops::ElementKind::Presentation
        );
    }
}

#[cfg(feature = "docx")]
#[test]
fn file_state_retention_and_staleness_do_not_decode_capabilities() {
    let bytes = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/docx/drawing.docx"
    ))
    .unwrap();
    let file = litchi_ops::open_bytes_with(
        bytes.clone(),
        &litchi_ops::OpenOptions::default().retain_source(false),
    )
    .unwrap();
    let unretained_caps = file.capabilities();
    assert_eq!(unretained_caps.retains_source(), Some(false));
    assert_eq!(
        unretained_caps.verb(Verb::Set).code(),
        Some(Code::UnsupportedCapability)
    );
    for verb in [Verb::Add, Verb::Remove, Verb::Move, Verb::Swap] {
        assert_eq!(
            unretained_caps.verb(verb).code(),
            Some(Code::UnsupportedCapability),
            "{verb:?}"
        );
    }
    assert!(unretained_caps.verb(Verb::Save).is_supported());
    assert!(unretained_caps.verb(Verb::Create).is_supported());
    assert!(
        !unretained_caps
            .element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .operations()
            .set
    );
    assert!(
        !unretained_caps
            .element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .operations()
            .add
    );
    assert!(
        !unretained_caps
            .element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        unretained_caps
            .element(litchi_ops::ElementKind::Paragraph)
            .unwrap()
            .properties()
            .all(|property| !property.set() && !property.add())
    );
    let retained = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert!(retained.capabilities().verb(Verb::Set).is_supported());
    let created = litchi_ops::create(FileFormat::Docx).expect("create DOCX");
    assert!(created.capabilities().verb(Verb::Save).is_supported());
    assert!(created.capabilities().verb(Verb::Create).is_supported());
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("revision.docx");
    std::fs::write(&path, bytes).unwrap();
    let file = litchi_ops::open(&path).unwrap();
    std::fs::write(&path, b"source changed").unwrap();
    assert!(file.capabilities().verb(Verb::Get).is_supported());
    assert_eq!(file.root().unwrap_err().code(), Code::IoError);
    let signed = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/xmldsign/hello-world-signed.docx"
    ))
    .unwrap();
    let caps = signed.capabilities();
    assert_eq!(caps.state(), litchi_ops::capabilities::State::Signed);
    assert!(caps.verb(Verb::Get).is_supported());
    assert_eq!(caps.verb(Verb::Set).code(), Some(Code::DocumentProtected));
    assert!(caps.verb(Verb::Save).is_supported());
    assert_eq!(
        caps.verb(Verb::Create).code(),
        Some(Code::DocumentProtected)
    );
}
