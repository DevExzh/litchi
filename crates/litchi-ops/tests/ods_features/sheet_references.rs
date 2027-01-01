//! References to a sheet that is edited or removed, with and without brackets.
use super::{File, Must, NewNode, part, prop, props};
use litchi_ops::{Code, Key, Placement};

const NS: &str = concat!(
    r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
    r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
    r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
    r#"xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" "#,
    r#"xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" "#,
    r#"xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.3""#
);
const ROWS: &str = r#"<table:table-row table:number-rows-repeated="6"><table:table-cell table:number-columns-repeated="4"/></table:table-row>"#;

struct Book<'a> {
    name: &'a str,
    /// Automatic styles, then what stands before and after the sheets.
    styles: &'a str,
    before: &'a str,
    after: &'a str,
    /// More rows of the edited sheet and of the other one.
    own: &'a str,
    other: &'a str,
    members: &'a [(&'a str, &'a str)],
}

const PLAIN: Book<'static> = Book {
    name: "Data",
    styles: "",
    before: "",
    after: "",
    own: "",
    other: "",
    members: &[],
};

impl Book<'_> {
    fn open(&self) -> File {
        let Self {
            name,
            styles,
            before,
            after,
            own,
            other,
            members,
        } = self;
        let content = format!(
            r#"<office:document-content {NS}><office:automatic-styles>{styles}</office:automatic-styles><office:body><office:spreadsheet>{before}<table:table table:name="{name}"><table:table-column table:number-columns-repeated="4"/>{ROWS}{own}</table:table><table:table table:name="Other">{ROWS}{other}</table:table>{after}</office:spreadsheet></office:body></office:document-content>"#
        );
        let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
        writer
            .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
            .unwrap();
        writer.add_file("content.xml", content.as_bytes()).unwrap();
        let common = format!(
            r#"<office:document-styles {NS}><office:styles><style:style style:name="Good" style:family="table-cell"/></office:styles></office:document-styles>"#
        );
        writer.add_file("styles.xml", common.as_bytes()).unwrap();
        for (path, text) in *members {
            writer.add_file(path, text.as_bytes()).unwrap();
        }
        litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must()
    }
}

fn xml(file: &File) -> String {
    part(file, "content.xml")
}
fn at(index: usize) -> Placement<'static> {
    Placement::Position(litchi_core::Position::new(index))
}
fn cell(formula: &str) -> String {
    let formula = formula.replace('"', "&quot;").replace('>', "&gt;");
    format!(r#"<table:table-row><table:table-cell table:formula="{formula}"/></table:table-row>"#)
}
fn rename(file: &File, name: &str) -> litchi_ops::Result<File> {
    file.set("/sheet[1]", props! {Key::wire("name")=>name})
}

#[test]
fn references_without_brackets_follow_every_edit() {
    // `@` stands for the sheet with its separator.
    let source = "@A2+SUM(@$B$2:C4)+SUM(@B2:@C4)+SUM(@A2 : B3)+SUM(@A:B)+SUM(@2:3)";
    for (name, spellings) in [
        ("Data", ["Data.", "$Data.", "'Data'!", "Data!"]),
        ("It's", ["'It''s'.", "$'It''s'.", "'It''s'!", "$'It''s'!"]),
        ("Q1", ["Q1.", "$Q1.", "'Q1'.", "Q1!"]),
    ] {
        for sheet in spellings {
            let text = source.replace('@', sheet);
            for prefix in ["of:=", "oooc:=", "=", ""] {
                let formula = cell(&format!("{prefix}{text}+LEN(\"{sheet}A2\")"));
                let rule = format!(
                    r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content()&gt;{text}" table:base-cell-address="Other.A1"/></table:content-validations>"#
                );
                let names = format!(
                    r#"<table:named-expressions><table:named-expression table:name="n" table:base-cell-address="$Other.$A$1" table:expression="{text}"/></table:named-expressions>"#
                );
                let style = format!(
                    r#"<style:style style:name="c" style:family="table-cell"><style:map style:condition="is-true-formula({text})" style:apply-style-name="Good" style:base-cell-address="Other.A1"/></style:style>"#
                );
                let file = Book {
                    name,
                    styles: &style,
                    before: &rule,
                    after: &names,
                    own: &formula,
                    other: &formula,
                    ..PLAIN
                }
                .open();
                let check = |file: File, want: &str, sheet: &str, count| {
                    let out = xml(&file).replace("&apos;", "'");
                    let want = want.replace('@', sheet);
                    // Two cells, the validation and the style. The name joins them
                    // in a rename, its relative parts are distances otherwise.
                    assert_eq!(out.matches(&want).count(), count, "{sheet}: {want}\n{out}");
                };
                let kept = format!("LEN(&quot;{sheet}A2&quot;)");
                assert_eq!(xml(&file).matches(&kept).count(), 2);
                let row = |i| file.add("/sheet[1]", NewNode::wire("row").at(at(i)));
                let col = |i| file.add("/sheet[1]", NewNode::wire("col").at(at(i)));
                check(
                    row(1).must().file,
                    "@A3+SUM(@$B$3:C5)+SUM(@B3:@C5)+SUM(@A3 : B4)+SUM(@A:B)+SUM(@3:4)",
                    sheet,
                    4,
                );
                check(
                    file.remove("/sheet[1]/row[1]").must(),
                    "@A1+SUM(@$B$1:C3)+SUM(@B1:@C3)+SUM(@A1 : B2)+SUM(@A:B)+SUM(@1:2)",
                    sheet,
                    4,
                );
                check(
                    file.move_to("/sheet[1]/row[6]", at(0)).must(),
                    "@A3+SUM(@$B$3:C5)+SUM(@B3:@C5)+SUM(@A3 : B4)+SUM(@A:B)+SUM(@3:4)",
                    sheet,
                    4,
                );
                check(
                    col(0).must().file,
                    "@B2+SUM(@$C$2:D4)+SUM(@C2:@D4)+SUM(@B2 : C3)+SUM(@B:C)+SUM(@2:3)",
                    sheet,
                    4,
                );
                check(
                    file.move_to("/sheet[1]/col[D]", at(0)).must(),
                    "@B2+SUM(@$C$2:D4)+SUM(@C2:@D4)+SUM(@B2 : C3)+SUM(@B:C)+SUM(@2:3)",
                    sheet,
                    4,
                );
                let separator = &sheet[sheet.len() - 1..];
                let lead = if sheet.starts_with('$') { "$" } else { "" };
                let renamed = rename(&file, "It's 2").must();
                assert_eq!(
                    xml(&renamed).replace("&apos;", "'").matches(&kept).count(),
                    2
                );
                check(renamed, source, &format!("{lead}'It''s 2'{separator}"), 5);
                // A new name that looks like a cell or a number needs quotes.
                check(
                    rename(&file, "E5").must(),
                    source,
                    &format!("{lead}'E5'{separator}"),
                    5,
                );
                let err = file.remove("/sheet[1]").unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedCapability);
                assert!(err.message().contains("still names"), "{err}");
                assert!(file.remove("/sheet[1]/row[2]").is_err());
                assert!(file.remove("/sheet[1]/col[A]").is_err());
            }
        }
    }
}

#[test]
fn a_removed_column_shifts_references_without_brackets() {
    let file = Book {
        other: &cell("of:=Data.B2+SUM(Data.A2:C3)+SUM(Data!C:D)"),
        after: r#"<table:named-expressions><table:named-expression table:name="n" table:base-cell-address="$Other.$A$1" table:expression="Data.$C$5+Data.D6"/></table:named-expressions>"#,
        ..PLAIN
    }
    .open();
    let out = xml(&file.remove("/Data/col[A]").must());
    assert!(
        out.contains("of:=Data.A2+SUM(Data.A2:B3)+SUM(Data!B:C)"),
        "{out}"
    );
    assert!(out.contains("Data.$B$5+Data.D6"), "{out}");
}

#[test]
fn text_that_only_looks_like_a_reference_stays() {
    let formula = r#"of:=T.DIST(3;4;TRUE())+COM.MICROSOFT.LOG10 (1)+1.5+2E3+#REF!+Fund.A2+'file:///Data.ods'#$Data.A2:B3+"Data.A2""Data!A2"+Data1.A2+Total.Data+SUM(B2:B3!A3:D3)"#;
    let file = Book {
        other: &cell(formula),
        ..PLAIN
    }
    .open();
    let kept = xml(&file);
    let out = xml(&file
        .add("/Data", NewNode::wire("row").at(at(0)))
        .must()
        .file);
    assert_eq!(out.matches("Data.A2").count(), 2);
    let formula = |xml: &str| {
        let from = xml.find("table:formula=").unwrap();
        xml[from..from + xml[from..].find("/>").unwrap()].to_owned()
    };
    assert_eq!(formula(&out), formula(&kept));
    assert_eq!(formula(&xml(&rename(&file, "New").must())), formula(&kept));
    assert_eq!(
        xml(&file.remove("/Data").must()).matches("Data.A2").count(),
        2
    );
    // A sheet that shares its name with a namespace of functions or a number.
    for name in ["T", "COM", "1", "2024"] {
        let file = Book {
            name,
            other: &cell("of:=T.DIST(3;4;TRUE())+COM.MICROSOFT.X(1)+1.5+2024.25"),
            ..PLAIN
        }
        .open();
        let out = xml(&rename(&file, "New").must());
        assert_eq!(formula(&out), formula(&xml(&file)));
        file.remove("/sheet[1]").must();
    }
}

#[test]
fn an_unreadable_reference_is_refused_by_name() {
    for (name, text) in [
        ("No-w", "No-w.A2"),
        ("a.b", "a.b.A2"),
        ("Q 1", "Q 1.A2"),
        ("Data", "Data.Total"),
        ("Data", "Data .A2"),
        ("Data", "'Data' ! A2"),
        ("It's", "'It''s'.Total"),
    ] {
        let file = Book {
            name,
            other: &cell(&format!("of:=1+{text}")),
            ..PLAIN
        }
        .open();
        let before = file.to_bytes().must();
        for result in [
            rename(&file, "New"),
            file.remove("/sheet[1]"),
            file.remove("/sheet[1]/row[1]"),
            file.remove("/sheet[1]/col[A]"),
        ] {
            let err = result.unwrap_err();
            assert!(err.message().contains(text), "{err}");
        }
        assert_eq!(file.to_bytes().must(), before);
        // The same text does not stop an edit of another sheet.
        file.remove("/Other/row[1]").must();
    }
}

const CHART: &str = r#"<office:body><office:chart><chart:chart><chart:title><text:p>Data</text:p></chart:title><chart:plot-area table:cell-range-address="@.A1:@.B3"><chart:series chart:values-cell-range-address="@.B1:@.B3"/></chart:plot-area><table:table table:name="local-table"/></chart:chart></office:chart></office:body>"#;

fn chart(sheet: &str) -> String {
    format!(
        "<office:document-content {NS}>{}</office:document-content>",
        CHART.replace('@', sheet)
    )
}

#[test]
fn unrelated_content_does_not_stop_a_sheet_from_going() {
    let link = r#"<table:table-row><table:table-cell><text:p><text:a xlink:href="https://example.org/Data.A1">x</text:a></text:p></table:table-cell></table:table-row>"#;
    let frame = r#"<table:shapes><draw:frame draw:name="C"><draw:object draw:notify-on-update-of-ranges="Other.A1:Other.B3" xlink:href="./Object 1"/></draw:frame></table:shapes>"#;
    let gone = r#"<table:shapes><draw:frame draw:name="C"><draw:object draw:notify-on-update-of-ranges="Data.A1:Data.B3" xlink:href="./Object 1"/></draw:frame></table:shapes>"#;
    let pivot = r#"<table:data-pilot-tables><table:data-pilot-table table:name="P" table:target-range-address="Other.A9:Other.B12" table:buttons="Other.A9"><table:source-cell-range table:cell-range-address="Other.A1:Other.B3"/><table:data-pilot-field table:source-field-name="Data"/></table:data-pilot-table></table:data-pilot-tables>"#;
    let map = r#"<style:style style:name="c" style:family="table-cell"><style:map style:condition="cell-content()&gt;[.A2]" style:apply-style-name="Good" style:base-cell-address="Data.B2"/></style:style>"#;
    let rule = r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content()&gt;[.A2]" table:base-cell-address="$Data.$B$2"/></table:content-validations>"#;
    let own_rule = r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-in-list([$Data.$A$1:.$A$3])" table:base-cell-address="Data.B2"/></table:content-validations>"#;
    let bound = r#"<table:table-row><table:table-cell table:content-validation-name="v"/></table:table-row>"#;
    let (other, data) = (chart("Other"), chart("Data"));
    let module = r#"<script:module script:name="Module1">REM Dataset, Data_1</script:module>"#;
    for (book, kept) in [
        (
            Book {
                other: link,
                ..PLAIN
            },
            "example.org",
        ),
        (
            Book {
                after: pivot,
                ..PLAIN
            },
            pivot,
        ),
        (
            Book {
                other: frame,
                members: &[("Object 1/content.xml", &other)],
                ..PLAIN
            },
            frame,
        ),
        // The chart goes with its sheet, whatever its source.
        (
            Book {
                own: gone,
                members: &[("Object 1/content.xml", &data)],
                ..PLAIN
            },
            "Other",
        ),
        (
            Book {
                members: &[("Basic/Standard/Module1.xml", module)],
                ..PLAIN
            },
            "Other",
        ),
        (
            Book {
                members: &[(
                    "Configurations2/accelerator/current.xml",
                    "<item>Data</item>",
                )],
                ..PLAIN
            },
            "Other",
        ),
        (
            Book {
                styles: map,
                ..PLAIN
            },
            r#"style:base-cell-address="Other.B2""#,
        ),
        (
            Book {
                before: rule,
                other: bound,
                ..PLAIN
            },
            r#"table:base-cell-address="$Other.$B$2""#,
        ),
        // Only the removed sheet used this rule.
        (
            Book {
                before: own_rule,
                own: bound,
                ..PLAIN
            },
            "Other",
        ),
    ] {
        let file = book.open();
        let before = file.to_bytes().must();
        let commit = file.edit(|tx| tx.remove("/Data")).must();
        let out = xml(commit.file());
        assert!(!out.contains(r#"table:name="Data""#));
        assert!(out.contains(kept), "{kept}\n{out}");
        for (path, text) in book.members {
            assert_eq!(part(commit.file(), path), *text);
        }
        let undone = commit.patch().inverse().apply(commit.file()).must();
        assert_eq!(undone.to_bytes().must(), before);
    }
}

#[test]
fn whatever_names_the_removed_sheet_is_named_in_the_refusal() {
    let frame = r#"<table:shapes><draw:frame draw:name="C"><draw:object xlink:href="./Object 1"/></draw:frame></table:shapes>"#;
    let notify = r#"<table:shapes><draw:frame draw:name="Sales"><draw:object draw:notify-on-update-of-ranges="Data.A1:Data.B3" xlink:href="./Object 1"/></draw:frame></table:shapes>"#;
    let pivot = r#"<table:data-pilot-tables><table:data-pilot-table table:name="P" table:target-range-address="Other.A9:Other.B12"><table:source-cell-range table:cell-range-address="Data.A1:Data.B3"/></table:data-pilot-table></table:data-pilot-tables>"#;
    let rule = r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-in-list([$Data.$A$1:.$A$3])" table:base-cell-address="Other.A1"/></table:content-validations>"#;
    let bound = r#"<table:table-row><table:table-cell table:content-validation-name="v"/></table:table-row>"#;
    let events = r#"<table:shapes><draw:frame draw:name="C"><office:event-listeners><script:event-listener xlink:href="vnd.sun.star.script:VBAProject.Data.Click?language=Basic"/></office:event-listeners></draw:frame></table:shapes>"#;
    let changes = r#"<table:tracked-changes><table:insertion table:id="c1" table:type="row" table:position="2" table:table="0"/></table:tracked-changes>"#;
    let data = chart("Data");
    let module =
        r#"<script:module script:name="Module1">getByName(&quot;Data&quot;)</script:module>"#;
    for (book, reasons) in [
        (
            Book {
                other: frame,
                members: &[("Object 1/content.xml", &data)],
                ..PLAIN
            },
            ["Object 1/content.xml", "Data.A1:Data.B3"],
        ),
        (
            Book {
                other: notify,
                ..PLAIN
            },
            ["frame 'Sales'", "Data.A1:Data.B3"],
        ),
        (
            Book {
                after: pivot,
                ..PLAIN
            },
            ["data-pilot-table 'P'", "Data.A1:Data.B3"],
        ),
        (
            Book {
                before: rule,
                other: bound,
                ..PLAIN
            },
            ["content-validation 'v'", "$Data.$A$1"],
        ),
        (
            Book {
                members: &[("Basic/Standard/Module1.xml", module)],
                ..PLAIN
            },
            ["Basic/Standard/Module1.xml", "macro"],
        ),
        (
            Book {
                other: events,
                ..PLAIN
            },
            ["'Data'", "macro"],
        ),
        (
            Book {
                before: changes,
                ..PLAIN
            },
            ["'Data'", "recorded change"],
        ),
        (
            Book {
                other: &cell("of:=[Data.A2]+1"),
                ..PLAIN
            },
            ["table 'Other'", "[Data.A2]+1"],
        ),
    ] {
        let file = book.open();
        let before = file.to_bytes().must();
        let err = file.remove("/Data").unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability, "{err}");
        for reason in reasons {
            assert!(err.message().contains(reason), "{reason}: {err}");
        }
        assert_eq!(file.to_bytes().must(), before);
    }
}

#[test]
fn sheets_of_office_files_can_go() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/");
    for path in [
        "odf/corpus/calc-formulas.ods",
        "libreoffice-core/sc/qa/unit/data/functions/text/fods/encodeurl.fods",
    ] {
        let file = litchi_ops::open_bytes(std::fs::read(format!("{root}{path}")).unwrap()).must();
        let name = prop(&file, "/sheet[1]", "name").unwrap();
        let next = prop(&file, "/sheet[2]", "name").unwrap();
        let file = file.remove("/sheet[1]").must();
        assert_eq!(prop(&file, "/sheet[1]", "name"), Some(next));
        let text = String::from_utf8(if path.ends_with(".fods") {
            file.to_bytes().must()
        } else {
            xml(&file).into_bytes()
        });
        assert!(!text.unwrap().contains(&format!(r#"address="{name}."#)));
    }
}

#[test]
fn a_macro_library_does_not_name_a_sheet() {
    let list = r#"<library:libraries><library:library library:name="Standard" library:link="false"/></library:libraries>"#;
    let library = r#"<library:library library:name="Standard"><library:element library:name="Module1"/></library:library>"#;
    let module = |code: &str| {
        format!(
            r#"<script:module script:name="Module1" script:language="StarBasic">{code}</script:module>"#
        )
    };
    let events = r#"<table:shapes><draw:frame draw:name="C"><office:event-listeners><script:event-listener xlink:href="vnd.sun.star.script:Standard.Module1.Main?language=Basic"/></office:event-listeners></draw:frame></table:shapes>"#;
    for (name, code, removed) in [
        ("Main", "REM Basic\nSub Main\nEnd Sub\n", true),
        ("Standard", "Sub Main\nEnd Sub\n", true),
        ("Main", "Sub Main\nShow(&quot;Main&quot;)\nEnd Sub\n", false),
        ("Main", "Sub Main() : Show(&quot;Main&quot;)", false),
        ("Module1", "", false),
    ] {
        let code = module(code);
        let book = Book {
            other: events,
            members: &[
                ("Basic/script-lc.xml", list),
                ("Basic/Standard/script-lb.xml", library),
                ("Basic/Standard/Module1.xml", &code),
            ],
            ..PLAIN
        };
        let file = book.open().set("/Data", props! {Key::wire("name")=>name});
        // A sheet that a script mentions cannot be renamed, so add it.
        let file = file.unwrap_or_else(|_| {
            let sheet = NewNode::wire("sheet").prop(Key::wire("name"), name);
            book.open().add("/", sheet).must().file
        });
        assert_eq!(
            file.remove(&*format!("/{name}")).is_ok(),
            removed,
            "{name}: {code}"
        );
    }
}

#[test]
fn objects_outside_the_spreadsheet_do_not_own_chart_references() {
    let styles = "<draw:frame><draw:object/></draw:frame>";
    let file = Book { styles, ..PLAIN }.open();
    assert!(xml(&rename(&file, "West").must()).contains(styles));
}

#[test]
fn a_fresh_book_uses_the_same_references_as_a_calc_book_with_views() {
    let range = r#"<table:named-expressions><table:named-range table:name="Cost" table:cell-range-address="$Data.$A$2:.$B$4"/></table:named-expressions>"#;
    let rule = r#"<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content()&gt;[$Data.A2]" table:base-cell-address="Other.A1"/></table:content-validations>"#;
    for (before, other, after) in [
        ("", cell("of:=[$Data.A2]+1"), ""),
        (rule, String::new(), ""),
        ("", String::new(), range),
    ] {
        let file = Book {
            before,
            other: &other,
            after,
            ..PLAIN
        }
        .open();
        let original = file.to_bytes().must();
        let commit = file
            .edit(|tx| {
                tx.move_to("/Data", Placement::End)?;
                Ok(())
            })
            .must();
        let moved = commit.file();
        assert_eq!(prop(moved, "/sheet[2]", "name").as_deref(), Some("Data"));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(moved)
                .must()
                .to_bytes()
                .must(),
            original
        );
        let mut copy = litchi_ops::BatchItem::new("add");
        copy.parent = Some("/".into());
        copy.from = Some("/Data".into());
        let copied = moved.apply(copy).must();
        for part in [before, other.as_str(), after] {
            assert!(xml(copied.file()).contains(part));
        }
        assert_eq!(copied.file().query("sheet").must().count(), 3);
    }
}

#[test]
fn calc_shortcut_placeholders_and_range_usage_survive_sheet_edits() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/");
    for path in [
        "odf/corpus/calc-formulas.ods",
        "odfdo/tests/samples/simple_table_named_range.ods",
        "odf/ods/grid-padding-package.ods",
    ] {
        let file = litchi_ops::open(format!("{root}{path}")).must();
        let original = file.to_bytes().must();
        let old = prop(&file, "/sheet[1]", "name").unwrap();
        let commit = file
            .edit(|tx| {
                tx.set("/sheet[1]", props! {Key::wire("name")=>"West"})?;
                tx.move_to("/West", Placement::End)?;
                Ok(())
            })
            .must();
        let after = commit.file();
        let out = xml(after);
        assert!(!out.contains(&format!("{old}.")));
        assert_eq!(part(after, "Configurations2/accelerator/current.xml"), "");
        if path.contains("named_range") {
            assert!(out.contains(
                r#"table:cell-range-address="$West.$D$3:.$F$4" table:range-usable-as="print-range""#
            ));
        }
        if path.contains("padding") {
            assert!(out.contains("[$West.$A$2:.$A$13]"));
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .must()
                .to_bytes()
                .must(),
            original
        );
    }
}

#[test]
fn calc_shortcut_placeholder_survives_removal_of_a_formula_input() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/odf/corpus/calc-formulas.ods"
    ))
    .must();
    let after = file.remove("/Sheet1/row[2]").must();
    assert_eq!(part(&after, "Configurations2/accelerator/current.xml"), "");
    let text = xml(&after);
    assert!(text.contains("SQRT([.A1]*[.A1]+[.#REF!]*[.#REF!])"));
    assert!(text.contains("SUM([.A1:.A1])"));
    assert_eq!(prop(&after, "/Sheet1/A2", "cachedValue"), None);
    assert_eq!(prop(&after, "/Sheet1/A3", "cachedValue"), None);
}

#[test]
fn line_edits_update_chart_series_and_refresh_addresses_together() {
    let path = "test-data/odf/charts/shared-axis.ods";
    let file = litchi_ops::open(format!("../../{path}")).must();
    for (axis, expected) in [
        ("row", "Sheet1.B3:Sheet1.B5"),
        ("col", "Sheet1.C2:Sheet1.C4"),
    ] {
        let edit = file
            .edit(|tx| tx.add("/Sheet1", NewNode::wire(axis).at(at(0))).map(|_| ()))
            .must();
        let after = edit.file();
        assert!(xml(after).contains(expected));
        let chart = part(after, "Sales/content.xml");
        assert!(
            chart.contains(&format!(r#"chart:values-cell-range-address="{expected}""#)),
            "{chart}"
        );
        assert_eq!(
            edit.patch().inverse().apply(after).must().to_bytes().must(),
            file.to_bytes().must()
        );
        let path = if axis == "row" {
            "/Sheet1/row[1]"
        } else {
            "/Sheet1/col[A]"
        };
        let undone = after.remove(path).must();
        assert!(part(&undone, "Sales/content.xml").contains("Sheet1.B2:Sheet1.B4"));
    }
}

#[test]
fn a_chart_alone_requires_reference_updates_in_a_new_workbook() {
    let file = super::workbook()
        .set("/Sheet1/B1", props! {Key::wire("value")=>"Total"})
        .must()
        .set("/Sheet1/B2", props! {Key::wire("value")=>5})
        .must()
        .add(
            "/Sheet1",
            NewNode::wire("chart").prop(Key::wire("dataRange"), "Sheet1!A1:B3"),
        )
        .must()
        .file;
    let updated = file
        .add("/Sheet1", NewNode::wire("row").at(at(0)))
        .must()
        .file;
    assert!(part(&updated, "Object 1/content.xml").contains("Sheet1.B3:Sheet1.B4"));
}

#[path = "sheet_references/contexts.rs"]
mod contexts;
