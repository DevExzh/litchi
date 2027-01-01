//! The XLSB workbook's semantic selection and property access.

use super::{Capabilities, FileFormat, Verb};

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
    assert_eq!(
        caps.verb(Verb::Evaluate).is_supported(),
        cfg!(feature = "eval")
    );
    for context in ["order-opaque-dependencies", "textual-references"] {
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
        vec!["name", "ref", "scope", "comment", "hidden", "volatile"]
    );
    let cell = caps.element(litchi_ops::ElementKind::Cell).unwrap();
    // The native number-format id stays a raw key, as in XLSX.
    assert!(cell.property(litchi_ops::Key::wire("numFmtId")).is_none());
    for read_only in ["font.scheme", "richtext"] {
        let property = cell
            .property(litchi_ops::Key::wire(read_only))
            .expect(read_only);
        assert!(property.get() && !property.set(), "{read_only}");
    }
    // Formatting reads and writes.
    for supported in [
        "font.bold",
        "fill",
        "border.left",
        "numberformat",
        "superscript",
        "subscript",
        "protection.locked",
        "fillPattern",
        "fillBg",
        "border.diagonal",
        "border.diagonal.color",
        "border.diagonalUp",
        "border.diagonalDown",
    ] {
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
            "type",
            "runs",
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
            "superscript",
            "subscript",
            "protection.locked",
            "fillPattern",
            "fillBg",
            "border.diagonal",
            "border.diagonal.color",
            "border.diagonalUp",
            "border.diagonalDown",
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
                        | "printTitleRows"
                        | "printTitleCols"
                        | "freeze"
                        | "zoom"
                        | "tabColor"
                        | "protect"
                        | "printArea"
                        | "header"
                        | "footer"
                        | "orientation"
                        | "gridlines"
                        | "headings"
                        | "paperSize"
                        | "fitToPage"
                        | "margin.left"
                        | "margin.right"
                        | "margin.top"
                        | "margin.bottom"
                        | "margin.header"
                        | "margin.footer"
                        | "autoFilter"
                        | "password"
                        | "merge"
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
                && matches!(
                    name,
                    "value" | "runs" | "clear" | "border.all" | "border.all.color"
                );
            let range_write_only = element.name() == "range" && name != "merge";
            let dimension = matches!(element.name(), "row" | "column");
            let payload =
                payload || dimension && matches!(name, "outline" | "autofit" | "cols" | "name");
            assert_eq!(
                property.get(),
                !(payload
                    || range_write_only
                    || matches!(
                        (element.name(), name),
                        ("cell", "ref")
                            | (
                                "sheet",
                                "direction"
                                    | "duplicateFrom"
                                    | "printTitleRows"
                                    | "printTitleCols"
                                    | "password"
                                    | "merge"
                            )
                    )),
                "{}.{name}",
                element.name()
            );
            assert_eq!(
                property.set(),
                (element.name() == "sheet" && matches!(name, "name" | "hidden" | "visibility"))
                    || metadata
                    || element.name() == "metadata"
                    || sheet_setting
                    || (element.name() == "workbook"
                        && (name.starts_with("workbook.")
                            || name.starts_with("calc.")
                            || name.starts_with("theme.color.")
                            || name.starts_with("theme.font.")))
                    || (dimension
                        && !matches!(name, "customWidth" | "customHeight" | "cols" | "name"))
                    || (element.name() == "cell" && matches!(name, "link" | "tooltip" | "display"))
                    || (element.name() == "namedrange" && matches!(name, "ref" | "comment"))
                    || (element.name() == "cell"
                        && (CELL_WRITES.contains(&name) || name == "merge"))
                    || (element.name() == "range"
                        && (CELL_WRITES.contains(&name) || name == "merge")),
                "{}.{}",
                element.name(),
                property.name()
            );
            let sheet_add = (element.name() == "sheet"
                && matches!(
                    property.name(),
                    "name" | "hidden" | "visibility" | "duplicateFrom" | "tabColor" | "autoFilter"
                ))
                || (element.name() == "namedrange"
                    && matches!(property.name(), "name" | "ref" | "scope" | "comment"));
            assert_eq!(
                property.add(),
                sheet_add
                    || (dimension
                        && matches!(name, "height" | "width" | "hidden" | "cols" | "name"))
                    || (element.name() == "cell"
                        && (CELL_WRITES.contains(&name)
                            || matches!(name, "link" | "tooltip" | "display" | "ref" | "merge"))),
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
    // Existing rich-text runs support text and font changes.
    let run = caps.element(litchi_ops::ElementKind::Run).unwrap();
    assert!(run.operations().get && run.operations().set && !run.operations().add);
    for property in run.properties() {
        assert_eq!(
            property.set(),
            !matches!(property.name(), "strike" | "underline"),
            "run.{}",
            property.name()
        );
    }
    let spark = caps.element(litchi_ops::ElementKind::Sparkline).unwrap();
    let ops = spark.operations();
    assert!(ops.add && ops.get && ops.set && ops.query && ops.remove);
    assert!(spark.properties().all(|p| p.add() && p.get() && p.set()));
    let pivot = caps.element(litchi_ops::ElementKind::PivotTable).unwrap();
    let ops = pivot.operations();
    assert!(ops.add && ops.get && ops.query && ops.set && ops.remove);
    for key in ["position", "aggregate", "defaultSubtotal", "showDrill"] {
        let p = pivot.property(litchi_ops::Key::wire(key)).unwrap();
        assert!(p.add() && !p.get(), "{key}");
    }
    #[cfg(feature = "xlsx")]
    {
        let xml = Capabilities::of(FileFormat::Xlsx);
        let sibling = xml.element(litchi_ops::ElementKind::PivotTable).unwrap();
        for p in pivot.properties() {
            let other = sibling.property(litchi_ops::Key::wire(p.name())).unwrap();
            assert_eq!(
                (p.get(), p.add(), p.set()),
                (
                    other.get(),
                    other.add() && !matches!(p.name(), "blankRows" | "repeatLabels"),
                    other.set()
                ),
                "{}",
                p.name()
            );
        }
    }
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
