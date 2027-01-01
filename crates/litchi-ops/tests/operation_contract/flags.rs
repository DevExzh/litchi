//! An example for every advertised write, starting from a fresh file wherever
//! the format can create the target. Set and remove use independent snapshots.
use super::*;
use litchi_core::FileFormat::*;

const PNG: &str = "src=data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
const VIDEO: &str = "src=data:video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAG1wNDJpc29t";
const AUDIO: &str = "src=data:audio/mpeg;base64,SUQzAwAAAAAAAA==";
const P: &str = "/body/p[1]";
const S: &str = "/slide[1]";
const SHAPE: &str = "/slide[1]/shape[1]";
const TAB: &str = "/Sheet1";
const TABLE: &str = "/body/tbl[1]";
const GRID: &str = "/slide[1]/table[1]";
const CHART: &[&str] = &["chartType=column", "data=A:1,2;B:3,4"];

fn changed(before: &File, after: &File, fmt: FileFormat, element: &str, verb: &str) {
    assert!(
        before.to_bytes().unwrap() != after.to_bytes().unwrap(),
        "{fmt:?} {element} {verb} changed nothing"
    );
}

struct Checks {
    format: FileFormat,
    missing: std::collections::BTreeSet<(&'static str, &'static str)>,
}

impl Checks {
    fn check(
        &mut self,
        element: &'static str,
        file: &File,
        path: &str,
        props: &[&str],
        change: &str,
    ) -> File {
        let fmt = self.format;
        let added;
        let (file, path) = if self.missing.remove(&(element, "add")) {
            let mut node = NewNode::wire(element)
                .with_props(wire_entries(props))
                .unwrap();
            if matches!(element, "row" | "column") && matches!(fmt, Xls | Xlsb | Xlsx) {
                node = node.at(Placement::Start);
            }
            added = file
                .add(path, node)
                .unwrap_or_else(|e| panic!("{fmt:?} {element} add {path} {e}"));
            changed(file, &added.file, fmt, element, "add");
            // Word returns the inserted field's run. Edit the field itself.
            (
                &added.file,
                if element == "field" {
                    "/field[1]".into()
                } else {
                    added.path.to_string()
                },
            )
        } else {
            (file, path.to_owned())
        };
        if self.missing.remove(&(element, "set")) {
            assert!(!change.is_empty(), "{fmt:?} {element} set missing example");
            let updated = file
                .set(path.as_str(), wire_entries([change]))
                .unwrap_or_else(|e| panic!("{fmt:?} {element} set {path} {e}"));
            changed(file, &updated, fmt, element, "set");
        }
        if self.missing.remove(&(element, "remove")) {
            let updated = file
                .remove(path.as_str())
                .unwrap_or_else(|e| panic!("{fmt:?} {element} remove {path} {e}"));
            changed(file, &updated, fmt, element, "remove");
        }
        file.clone()
    }

    fn words(&mut self, f: &File) {
        let fmt = self.format;
        let para = self.check("paragraph", f, "/body", &["text=One"], "align=center");
        let two = add(&para, "/body", "paragraph", &["text=Two"]);
        let table = self.check(
            "table",
            &two,
            "/body",
            &["rows=2", "cols=2", "data=a,b;c,d"],
            "align=center",
        );
        self.check("row", &table, TABLE, &[], "header=true");
        self.check("cell", &table, "/body/tbl[1]/tr[1]", &[], "valign=center");
        self.check("run", &two, P, &["text=Run", "bold=true"], "italic=true");
        for k in ["header", "footer"] {
            self.check(k, &two, "/", &["type=even", "text=Header"], "text=Changed");
        }
        for k in ["footnote", "endnote"] {
            self.check(k, &two, P, &["text=Note"], "text=Changed");
        }
        self.check(
            "tab",
            &two,
            if fmt == Rtf { "/body/p[2]" } else { P },
            &["pos=2880", "val=decimal"],
            "val=right",
        );
        self.check("break", &two, P, &["breakType=page"], "breakType=column");
        self.check(
            "field",
            &two,
            P,
            &["fieldType=page"],
            "instruction=NUMPAGES",
        );
        self.check(
            "hyperlink",
            &two,
            P,
            &["url=https://example.org", "text=Link"],
            "text=Changed",
        );
        self.check("section", &two, "/", &["columns=2"], "columns=3");
        let marked = self.check("bookmark", &two, P, &["name=Start"], "name=Changed");
        if fmt != Doc {
            self.check("picture", &two, P, &[PNG], "alt=Updated");
        }
        let annotated = self.check(
            "comment",
            &two,
            P,
            &["text=Review", "author=Ada"],
            "text=Updated",
        );
        if fmt == Doc {
            self.check("comments", &annotated, "/comments", &[], "");
        }
        if fmt == Rtf {
            let revisions = fixture("microsoft-office/word/word-review-controls.rtf");
            self.check("revision", &revisions, "/revision[1]", &[], "action=accept");
            let objects = fixture("microsoft-office/word/word-visual-objects.rtf");
            self.check("ole", &objects, "/ole[1]", &[], "");
            let forms = fixture("libreoffice-core/sw/qa/extras/rtfexport/data/FORMDROPDOWN.rtf");
            self.check("formfield", &forms, "/formfield[1]", &[], "result=0");
            self.check("column", &table, TABLE, &["width=900", "text=Added"], "");
            self.check("style", f, "/styles", &["name=Custom"], "bold=true");
            let list = self.check("abstractNum", f, "/numbering", &["id=7"], "indent=900");
            self.check(
                "level",
                &list,
                "/numbering/abstractNum[1]/level[1]",
                &[],
                "start=4",
            );
            self.check("num", &list, "/numbering", &["abstractNumId=7"], "start=2");
            let toc = add(&two, P, "field", &["instruction=TOC"]);
            self.check("toc", &toc, "/toc[1]", &[], "levels=1-2");
            return;
        }
        self.check("toc", &two, "/body", &["levels=1-3"], "levels=1-2");
        self.check(
            "style",
            f,
            "/styles",
            &["name=Custom", "type=paragraph"],
            "bold=true",
        );
        self.check("equation", &two, P, &["latex=x^2"], "latex=x^3");
        let list = self.check(
            "abstractNum",
            f,
            "/numbering",
            &["name=Outline"],
            "name=List",
        );
        self.check(
            "level",
            &list,
            "/numbering/abstractNum[1]",
            &["ilvl=2", "format=decimal"],
            "start=4",
        );
        let lists = add(&list, "/numbering", "abstractNum", &["name=Other"]);
        self.check(
            "num",
            &lists,
            "/numbering",
            &["abstractNumId=0"],
            "abstractNumId=1",
        );
        if fmt == Doc {
            self.check("column", &table, TABLE, &["width=900", "text=Added"], "");
            let edits = fixture("unified-ops/acceptance-fixtures/edits.doc");
            // DOC replacement needs a bitmap with the same encoded size.
            let red = "src=data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
            let green = "src=data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AAD/AAICAQBBFd1CAAAAAElFTkSuQmCC";
            self.check("picture", &two, P, &[red], green);
            let objects = fixture("microsoft-office/word/word-visual-objects.doc");
            self.check(
                "watermark",
                &fixture("word/watermarks/text.doc"),
                "/watermark",
                &[],
                "text=Draft",
            );
            self.check("ole", &objects, "/body/p[7]/ole[1]", &[], "");
            self.check("revision", &edits, "/revision[1]", &[], "action=accept");
            return;
        }

        let revisions = fixture("officecli/examples/word/revisions.docx");
        self.check("revision", &revisions, "/revision[1]", &[], "action=accept");
        self.check("column", &table, TABLE, &[], "width=1in");
        self.check("sdt", &two, "/body", &["text=Hello"], "alias=Test");
        self.check(
            "formfield",
            &two,
            P,
            &["name=Message", "text=Hello"],
            "text=New",
        );
        self.check(
            "ole",
            &two,
            P,
            &["src=data:text/plain;base64,TGl0Y2hp", "embedExt=txt"],
            "width=1in",
        );
        self.check("watermark", &two, "/", &["text=Draft"], "text=New");
        for k in ["textbox", "shape"] {
            self.check(k, &two, "/body", &["width=1in", "height=1in"], "width=2in");
        }
        let start = marked.remove("/bookmarkEnd[1]").unwrap();
        self.check("bookmarkEnd", &start, "/body/p[2]", &["name=Start"], "");
        let perm = self.check("permStart", &two, P, &["id=1", "edGrp=everyone"], "ed=Ann");
        self.check("permEnd", &perm, "/body/p[2]", &["id=1"], "");
        self.check("ptab", &two, P, &["align=center"], "align=right");
        self.graphics(&two, P, "/body/p[1]/chart[1]", "/smartart[1]");
    }

    fn graphics(&mut self, f: &File, parent: &str, chart: &str, smart: &str) {
        let graph = self.check("chart", f, parent, CHART, "title=Sales");
        self.check(
            "series",
            &graph,
            chart,
            &["name=C", "values=5,6"],
            "name=New",
        );
        self.check(
            "axis",
            &graph,
            &format!("{chart}/axis[1]"),
            &[],
            "title=Axis",
        );
        if matches!(self.format, Docx | Pptx) {
            let diagram = self.check(
                "smartart",
                f,
                parent,
                &["layout=process", "text=Plan\nBuild"],
                "text=Start\nEnd",
            );
            self.check("node", &diagram, smart, &["text=Ship"], "text=Review");
        }
    }

    fn sheets(&mut self, f: &File) {
        self.check("sheet", f, "/", &["name=Report"], "name=Detail");
        self.check(
            "cell",
            f,
            TAB,
            &["ref=H8", "value=Example"],
            "value=Changed",
        );
        let data = set(f, "/Sheet1/A1", &["value=One"]);
        self.check("range", &data, "/Sheet1/A1:B2", &[], "merge=true");
        self.check("row", f, TAB, &[], "height=24pt");
        self.check("column", f, TAB, &[], "width=14");
        self.check(
            "namedrange",
            f,
            "/",
            &["name=Totals", "ref=Sheet1!$A$1:$B$2"],
            "ref=Sheet1!$A$1:$C$3",
        );
        self.check(
            "comment",
            f,
            TAB,
            &["text=Note", "ref=B2", "author=Ann"],
            "text=Review",
        );
        self.check(
            "dataValidation",
            f,
            TAB,
            &["type=list", "ref=A1:A9", "formula1=a,b"],
            "formula1=a,b,c",
        );
        self.check(
            "conditionalFormatting",
            f,
            TAB,
            &["type=cellIs", "ref=A1:A9", "value=5", "fill=FF0000"],
            "value=4",
        );
        self.check("autofilter", f, TAB, &["range=A1:C9"], "range=A1:D9");
        self.check(
            "hyperlink",
            f,
            TAB,
            &["ref=A1", "url=https://example.org"],
            "url=https://example.com",
        );
        self.check("picture", f, TAB, &[PNG], "name=Logo");
        self.check(
            "shape",
            f,
            TAB,
            &["geometry=rect", "text=Box"],
            "name=Frame",
        );
        self.check("rowbreak", f, TAB, &["row=10"], "row=8");
        self.check("colbreak", f, TAB, &["col=4"], "col=6");
        if self.format != Xlsb {
            self.check("equation", f, TAB, &["latex=x^2", "anchor=B2"], "latex=x^3");
            self.check(
                "run",
                &data,
                "/Sheet1/A1",
                &["text=More", "bold=true"],
                "italic=true",
            );
        } else {
            self.check(
                "run",
                &fixture("microsoft-office/excel/excel-metadata.xlsb"),
                "/sheet[1]/A2/run[1]",
                &[],
                "bold=true",
            );
        }
        let mut sales = f.clone();
        for (cell, value) in [
            ("A1", "Region"),
            ("B1", "Sales"),
            ("A2", "West"),
            ("B2", "3"),
        ] {
            sales = set(
                &sales,
                &format!("/Sheet1/{cell}"),
                &[&format!("value={value}")],
            );
        }
        self.check("table", &sales, TAB, &["ref=A1:B2"], "name=Orders");
        if self.format == Xls {
            let book = fixture("poi/test-data/spreadsheet/50939.xls");
            self.check("chart", &book, "/sheet[2]/chart[1]", &[], "title=Sales");
            self.check(
                "series",
                &book,
                "/sheet[2]/chart[1]/series[1]",
                &[],
                "name=Revenue",
            );
            self.check(
                "axis",
                &book,
                "/sheet[2]/chart[1]/axis[1]",
                &[],
                "title=Revenue",
            );
            self.check(
                "pivottable",
                &fixture("libreoffice-core/sc/qa/unit/data/xls/pivottable_empty_item.xls"),
                "/sheet[1]/pivottable[1]",
                &[],
                "",
            );
            return;
        }
        self.graphics(f, TAB, "/Sheet1/chart[1]", "");
        self.check(
            "sparkline",
            f,
            TAB,
            &["dataRange=A1:A4", "location=B1"],
            "type=column",
        );
        let pivot = self.check(
            "pivottable",
            &sales,
            TAB,
            &[
                "source=Sheet1!A1:B2",
                "position=G3",
                "rows=Region",
                "values=Sales",
            ],
            "name=Report",
        );
        if self.format == Xlsx {
            self.check(
                "ole",
                f,
                TAB,
                &["src=data:text/plain;base64,TGl0Y2hp", "anchor=B2:E7"],
                "anchor=C3:F8",
            );
            self.check(
                "slicer",
                &pivot,
                TAB,
                &["pivotTable=/Sheet1/pivottable[1]", "field=Region"],
                "caption=Sales region",
            );
        }
    }

    fn slides(&mut self, f: &File) {
        let deck = add(f, "/", "slide", &["layout=Blank"]);
        let two_slides = self.check("slide", &deck, "/", &["layout=Blank"], "hidden=true");
        let rect = &["width=2in", "height=1in", "text=Hello"];
        let shape = self.check("shape", &deck, S, rect, "text=Changed");
        self.check(
            "connector",
            &deck,
            S,
            &["width=2in", "height=1in", "shape=elbow"],
            "width=3in",
        );
        self.check("paragraph", &shape, SHAPE, &["text=More"], "align=center");
        self.check(
            "run",
            &shape,
            "/slide[1]/shape[1]/p[1]",
            &["text=More", "bold=true"],
            "italic=true",
        );
        let notes = if self.format == Ppt {
            fixture("poi/test-data/slideshow/bug58144-headers-footers-2003.ppt")
        } else {
            deck.clone()
        };
        self.check("notes", &notes, S, &["text=Notes"], "text=Changed");
        self.check(
            "comment",
            &deck,
            S,
            &["author=Ada", "text=Note"],
            "text=Changed",
        );
        self.check(
            "hyperlink",
            &shape,
            SHAPE,
            &["link=https://example.org"],
            "link=https://example.com",
        );
        self.check("equation", &deck, S, &["latex=x^2"], "latex=x^3");
        self.check(
            "slideMaster",
            &deck,
            "/slideMaster[1]",
            &[],
            "background=FF0000",
        );
        self.check("theme", &deck, "/theme", &[], "accent1=123456");
        let grid = self.check("table", &deck, S, &["rows=2", "cols=2"], "width=4in");
        self.check(
            "group",
            &add(&shape, S, "shape", rect),
            S,
            &["shapes=1,2"],
            "name=Group",
        );
        if self.format == Ppt {
            self.check(
                "ole",
                &deck,
                S,
                &["src=data:text/plain;base64,TGl0Y2hp"],
                "name=Object",
            );
            self.check("picture", &deck, S, &[PNG], "alt=Logo");
            self.check("linebreak", &shape, "/slide[1]/shape[1]/p[1]", &[], "");
            let title = add(f, "/", "slide", &["title=Title"]);
            self.check(
                "placeholder",
                &title,
                "/slide[1]/placeholder[1]",
                &[],
                "name=Heading",
            );
            let sound = fixture("poi/test-data/slideshow/sound.ppt");
            self.check("audio", &sound, S, &["src=music.mp3"], "x=2in");
            self.check("media", &sound, S, &["src=movie.mp4"], "volume=35");
            self.check(
                "video",
                &fixture("unified-ops/acceptance-fixtures/video.ppt"),
                S,
                &["src=movie.avi"],
                "loop=true",
            );
            let elements = fixture("unified-ops/acceptance-fixtures/elements.ppt");
            self.check("tr", &elements, GRID, &[], "c1=New");
            self.check("col", &elements, GRID, &[], "width=2in");
            self.check(
                "tc",
                &elements,
                "/slide[1]/table[1]/tr[1]/tc[1]",
                &[],
                "text=New",
            );
            self.check(
                "chart",
                &elements,
                "/slide[1]/chart[1]",
                &[],
                "title=Quarterly totals",
            );
            return;
        }
        self.check("zoom", &two_slides, S, &["target=2"], "name=Details");
        self.check(
            "model3d",
            &deck,
            S,
            &[concat!(
                "src=",
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/microsoft-office/assets/colored-triangle-007.glb"
            )],
            "rotation=30,45,0",
        );
        let thread = self.check(
            "modernComment",
            &deck,
            S,
            &["author=Ada", "text=Note", "created=2026-10-19T09:30:00Z"],
            "text=Updated",
        );
        let comments = add(
            &thread,
            S,
            "modernComment",
            &[
                "author=Ben",
                "text=Reply",
                "created=2026-10-19T09:31:00Z",
                "parent=/slide[1]/moderncomment[1]",
            ],
        );
        self.check(
            "reply",
            &comments,
            "/slide[1]/moderncomment[1]/reply[1]",
            &[],
            "text=Changed",
        );
        self.check(
            "ole",
            &deck,
            S,
            &["src=data:text/plain;base64,aGVsbG8="],
            "src=data:text/plain;base64,Ynll",
        );
        let lines = add(
            &deck,
            S,
            "shape",
            &["width=2in", "height=1in", "text=One\u{b}Two"],
        );
        self.check(
            "linebreak",
            &lines,
            "/slide[1]/shape[1]/paragraph[1]/linebreak[1]",
            &[],
            "",
        );
        self.check("tr", &grid, GRID, &[], "height=36pt");
        self.check("col", &grid, GRID, &[], "width=2in");
        self.check(
            "tc",
            &grid,
            "/slide[1]/table[1]/tr[1]/tc[1]",
            &[],
            "text=New",
        );
        self.check("placeholder", &deck, S, &["type=title"], "text=New");
        self.check("slideLayout", &deck, "/slideLayout[1]", &[], "name=Layout");
        self.check("picture", &deck, S, &[PNG], "alt=Logo");
        for (k, source) in [("audio", AUDIO), ("video", VIDEO), ("media", VIDEO)] {
            self.check(
                k,
                &deck,
                S,
                &[source, &PNG.replace("src=", "poster=")],
                "name=Intro",
            );
        }
        self.check("animation", &shape, SHAPE, &["effect=fade"], "duration=2");
        self.graphics(&deck, S, "/slide[1]/chart[1]", "/slide[1]/smartart[1]");
    }
}

#[test]
fn advertised_writes_succeed() {
    for fmt in FORMATS {
        let mut checks = Checks {
            format: fmt,
            missing: Default::default(),
        };
        for element in Capabilities::of(fmt).elements() {
            let ops = element.operations();
            for (verb, enabled) in [("add", ops.add), ("set", ops.set), ("remove", ops.remove)] {
                if enabled {
                    checks.missing.insert((element.name(), verb));
                }
            }
        }
        let f = create(fmt).unwrap();
        let root = Capabilities::of(fmt).elements().next().unwrap().name();
        checks.check(root, &f, "/", &[], "title=Test");
        checks.check("metadata", &f, "/metadata", &[], "title=Paper");
        match fmt {
            Doc | Docx | Rtf => checks.words(&f),
            Ppt | Pptx => checks.slides(&f),
            _ => checks.sheets(&f),
        }
        assert!(
            checks.missing.is_empty(),
            "{fmt:?} missing write examples {:?}",
            checks.missing
        );
    }
}
