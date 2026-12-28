//! Word finds the paragraphs of a DOC through its PAPX tables, not through
//! the paragraph marks ([MS-DOC] 2.4.2). After every edit both ways have to
//! give the same paragraphs.
#![cfg(all(feature = "doc", feature = "docx"))]

use std::path::{Path, PathBuf};
use std::sync::Arc;

use litchi_cfb::SharedOleFile;
use litchi_core::FileFormat;
use litchi_ops::batch::{SourceLimits, from_bytes};
use litchi_ops::refresh::Options;
use litchi_ops::{BatchItem, BatchMode, File, create, open_bytes};

#[path = "doc_paragraph_ends/order.rs"]
mod order;

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
const CLX: usize = 33;
const PLCF_SED: usize = 6;
const PLCF_BTE_PAPX: usize = 13;

fn u32_at(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

fn u32s(bytes: &[u8], count: usize) -> Vec<u32> {
    (0..count).map(|i| u32_at(bytes, i * 4)).collect()
}

struct Piece {
    start: u32,
    end: u32,
    fc: u32,
    width: u32,
}

impl Piece {
    fn fc_of(&self, cp: u32) -> u32 {
        self.fc + (cp - self.start) * self.width
    }
}

/// The tables of one DOC that decide its paragraphs.
struct Tables {
    word: Vec<u8>,
    pieces: Vec<Piece>,
    section_ends: Vec<u32>,
    page_starts: Vec<u32>,
    pages: Vec<u32>,
    main: u32,
}

impl Tables {
    fn read(bytes: Vec<u8>) -> Self {
        let source = Arc::new(litchi_core::OwnedSource::new(bytes));
        let ole = SharedOleFile::open(source, Default::default()).unwrap();
        let word = ole.open_stream(&["WordDocument"]).unwrap().to_vec();
        let name = if word[11] & 2 == 0 {
            "0Table"
        } else {
            "1Table"
        };
        let table = ole.open_stream(&[name]).unwrap().to_vec();
        let part = |index: usize| {
            let at = u32_at(&word, 0x9A + index * 8) as usize;
            &table[at..at + u32_at(&word, 0x9E + index * 8) as usize]
        };
        let mut clx = part(CLX);
        while clx[0] == 1 {
            clx = &clx[3 + usize::from(u16::from_le_bytes([clx[1], clx[2]]))..];
        }
        let plc = &clx[5..];
        let count = (plc.len() - 4) / 12;
        let cps = u32s(plc, count + 1);
        let pieces = (0..count)
            .map(|i| {
                let raw = u32_at(plc, (count + 1) * 4 + i * 8 + 2);
                let packed = raw & 0x4000_0000 != 0;
                let fc = raw & 0x3FFF_FFFF;
                Piece {
                    start: cps[i],
                    end: cps[i + 1],
                    fc: if packed { fc / 2 } else { fc },
                    width: if packed { 1 } else { 2 },
                }
            })
            .collect();
        let sections = part(PLCF_SED);
        let section_ends = u32s(sections, sections.len().saturating_sub(4) / 16 + 1);
        let papx = part(PLCF_BTE_PAPX);
        let count = (papx.len() - 4) / 8;
        Self {
            pieces,
            section_ends,
            page_starts: u32s(papx, count + 1),
            pages: u32s(&papx[(count + 1) * 4..], count),
            main: u32_at(&word, 0x4C),
            word,
        }
    }

    /// The run holding `fc`: its range and its properties.
    fn run(&self, fc: u32) -> Option<(u32, u32, &[u8])> {
        let index = self.page_starts.partition_point(|&start| start <= fc);
        let page = *self.pages.get(index.checked_sub(1)?)? as usize & 0x3F_FFFF;
        let page = &self.word[page * 512..(page + 1) * 512];
        let count = usize::from(page[511]);
        let fcs = u32s(page, count + 1);
        let run = fcs.partition_point(|&start| start <= fc).checked_sub(1)?;
        let end = *fcs.get(run + 1)?;
        let at = usize::from(page[(count + 1) * 4 + run * 13]) * 2;
        let papx = match (at, usize::from(page[at])) {
            (0, _) => &[][..],
            (_, 0) => &page[at + 2..at + 2 + usize::from(page[at + 1]) * 2],
            (_, words) => &page[at + 1..at + words * 2],
        };
        Some((fcs[run], end, papx))
    }

    fn is_mark(&self, cp: u32) -> bool {
        let piece = &self.pieces[self.pieces.partition_point(|piece| piece.end <= cp)];
        let at = piece.fc_of(cp) as usize;
        let high = if piece.width == 2 {
            self.word[at + 1]
        } else {
            0
        };
        match (self.word[at], high) {
            (0x0D | 0x07, 0) => true,
            (0x0C, 0) => self.section_ends.contains(&(cp + 1)),
            _ => false,
        }
    }

    /// The last character of the paragraph, searched from piece `index`.
    fn last_character(&self, mut index: usize, mut cp: u32) -> Option<u32> {
        loop {
            let piece = self.pieces.get(index)?;
            if let Some((_, end, _)) = self.run(piece.fc_of(cp))
                && end <= piece.fc_of(piece.end)
            {
                return Some(piece.start + (end - piece.fc) / piece.width - 1);
            }
            cp = piece.end;
            index += 1;
        }
    }

    /// The first character of the paragraph, searched from piece `index`.
    fn first_character(&self, mut index: usize, mut cp: u32) -> Option<u32> {
        loop {
            let piece = &self.pieces[index];
            let fc = piece.fc_of(cp);
            let limit = *self.page_starts.last()?;
            let first = if limit <= fc { limit } else { self.run(fc)?.0 };
            if first > piece.fc {
                return Some(piece.start + (first - piece.fc) / piece.width);
            }
            if piece.start == 0 {
                return Some(0);
            }
            cp = piece.start;
            index -= 1;
        }
    }

    /// Where the tables give another paragraph than the text.
    fn faults(&self) -> Vec<String> {
        let mut faults = Vec::new();
        let total = self.pieces.last().unwrap().end;
        for (index, piece) in self.pieces.iter().enumerate() {
            let last = (piece.end - 1..total).find(|&cp| self.is_mark(cp));
            let found = self.last_character(index, piece.end - 1);
            if last.is_some() && found != last {
                faults.push(format!("piece {index} ends in {found:?}, not {last:?}"));
            }
            let first = (1..=piece.start).rev().find(|&cp| self.is_mark(cp - 1));
            let found = self.first_character(index, piece.start);
            if found != Some(first.unwrap_or(0)) {
                faults.push(format!("piece {index} starts in {found:?}, not {first:?}"));
            }
        }
        if total > self.main {
            let papx = |cp| {
                let piece = self.pieces.iter().find(|piece| cp < piece.end).unwrap();
                let (_, _, papx) = self.run(piece.fc_of(cp)).unwrap();
                let used = papx.iter().rposition(|&byte| byte != 0);
                papx[..used.map_or(0, |at| at + 1)].to_vec()
            };
            if papx(self.main - 1) != papx(total - 1) {
                faults.push("the final mark differs from the last body paragraph".to_owned());
            }
        }
        faults
    }
}

fn faults(file: &File) -> Vec<String> {
    Tables::read(file.to_bytes().unwrap()).faults()
}

fn items(json: &str) -> Vec<BatchItem<'static>> {
    let items = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    items.into_iter().map(BatchItem::into_owned).collect()
}

fn apply(file: &File, commands: &[String], mode: BatchMode) -> File {
    let json = format!("[{}]", commands.join(","));
    file.batch(items(&json), mode).expect(&json).into_file()
}

fn add(parent: &str, kind: &str, index: &str, props: &str) -> String {
    format!(r#"{{"command":"add","parent":"{parent}","type":"{kind}"{index},"props":{{{props}}}}}"#)
}

fn set(path: &str, props: &str) -> String {
    format!(r#"{{"command":"set","path":"{path}","props":{{{props}}}}}"#)
}

/// Everything that puts content into the paragraph `parent`.
fn insertions(parent: &str, index: &str) -> Vec<String> {
    let picture = format!(r#""src":"{PNG}""#);
    [
        ("run", r#""text":"-one""#),
        ("run", r#""text":"-two","bold":"true""#),
        ("run", r#""text":"a\tb""#),
        ("break", r#""type":"line""#),
        ("break", r#""type":"page""#),
        ("field", r#""fieldType":"page","text":"1""#),
        ("field", r#""fieldType":"mergefield","name":"Name""#),
        ("hyperlink", r#""url":"http://example.org/","text":"link""#),
        ("equation", r#""formula":"x^2""#),
        ("picture", picture.as_str()),
        ("footnote", r#""text":"note""#),
        ("endnote", r#""text":"note""#),
        ("comment", r#""text":"remark""#),
        ("break", r#""type":"column""#),
        ("field", r#""fieldType":"seq","id":"Figure","text":"4""#),
        ("run", r#""text":"-last""#),
    ]
    .map(|(kind, props)| add(parent, kind, index, props))
    .into()
}

fn paragraphs() -> File {
    let texts = ["Alpha one", "Beta two", "Gamma three"];
    let commands = texts.map(|text| add("/body", "p", "", &format!(r#""text":"{text}""#)));
    apply(
        &create(FileFormat::Doc).unwrap(),
        &commands,
        BatchMode::Atomic,
    )
}

#[test]
fn content_put_into_a_paragraph_does_not_end_it() {
    let seed = paragraphs();
    assert_eq!(faults(&seed), [""; 0]);
    let mut accepted = 0;
    for index in ["", r#","index":0"#, r#","index":1"#] {
        for parent in ["/body/p[1]", "/body/p[2]", "/body/p[last()]"] {
            let mut all = seed.clone();
            for command in insertions(parent, index) {
                let json = items(&format!("[{command}]"));
                let Ok(done) = seed.batch(json.clone(), BatchMode::Atomic) else {
                    continue;
                };
                accepted += 1;
                assert_eq!(faults(&done.into_file()), [""; 0], "{command}");
                if let Ok(done) = all.batch(json, BatchMode::Atomic) {
                    all = done.into_file();
                    assert_eq!(faults(&all), [""; 0], "{command} after others");
                }
            }
        }
    }
    assert!(accepted >= 100, "{accepted} insertions");
}

/// A document with headers, footers, notes and a heading.
fn stories() -> File {
    let commands = [
        add("/", "header", "", r#""text":"Head","align":"center""#),
        add("/", "footer", "", r#""text":"Page ","field":"page""#),
        add("/", "footer", "", r#""text":"Title","type":"first""#),
        add("/header[1]", "p", "", r#""text":"Second","align":"right""#),
        add("/body/p[2]", "footnote", "", r#""text":"Footnote""#),
        add("/body/p[last()]", "endnote", "", r#""text":"Endnote""#),
        add("/body", "p", "", r#""text":"Heading","outlineLvl":"0""#),
        add("/body", "p", "", r#""text":"End","align":"right""#),
    ];
    apply(&paragraphs(), &commands, BatchMode::Atomic)
}

#[test]
fn headers_and_notes_keep_the_paragraphs_of_every_story() {
    let seed = stories();
    // Word wrote this one, with notes, a header and comments.
    let word = include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.doc");
    let word = open_bytes(word.to_vec()).unwrap();
    assert_eq!(faults(&seed), [""; 0]);
    assert!(edit_every_story(&word) >= 80);
    let accepted = edit_every_story(&seed);
    assert!(accepted >= 180, "{accepted} insertions");
    for path in [
        "/header[1]",
        "/footer[1]",
        "/footer[2]",
        "/footnote[1]",
        "/endnote[1]",
    ] {
        let removed = apply(
            &seed,
            &[format!(r#"{{"command":"remove","path":"{path}"}}"#)],
            BatchMode::Atomic,
        );
        assert_eq!(faults(&removed), [""; 0], "without {path}");
    }
}

/// The number of accepted edits, each of which is checked alone and after
/// the others.
fn edit_every_story(seed: &File) -> usize {
    let mut accepted = 0;
    for index in ["", r#","index":0"#, r#","index":1"#] {
        for parent in [
            "/header[1]/p[1]",
            "/header[1]/p[2]",
            "/footer[1]/p[1]",
            "/footer[2]/p[1]",
            "/footnote[1]/p[1]",
            "/endnote[1]/p[1]",
            "/body/p[last()]",
        ] {
            let mut commands = insertions(parent, index);
            commands.push(set(parent, r#""text":"Other""#));
            commands.push(set(&format!("{parent}/r[2]"), r#""text":"Other""#));
            commands.push(set("/", r#""find":"o","replace":"00""#));
            let mut all = seed.clone();
            for command in commands {
                let json = items(&format!("[{command}]"));
                if let Ok(done) = seed.batch(json.clone(), BatchMode::Atomic) {
                    accepted += 1;
                    assert_eq!(faults(&done.into_file()), [""; 0], "{command}");
                }
                if let Ok(done) = all.batch(json, BatchMode::Atomic) {
                    all = done.into_file();
                    assert_eq!(faults(&all), [""; 0], "{command} after others");
                }
            }
        }
    }
    accepted
}

#[test]
fn a_rebuilt_contents_table_keeps_the_paragraphs() {
    let toc = [add(
        "/body",
        "toc",
        r#","index":1"#,
        r#""title":"Contents""#,
    )];
    let mut file = apply(&stories(), &toc, BatchMode::Atomic);
    for title in ["Gamma", "Delta"] {
        let props = format!(r#""text":"{title}","outlineLvl":"1""#);
        file = apply(&file, &[add("/body", "p", "", &props)], BatchMode::Atomic);
        let commit = file.refresh(&Options::new()).unwrap();
        assert!(!commit.patch().is_noop());
        file = commit.file().clone();
        assert_eq!(faults(&file), [""; 0], "with {title}");
    }
}

#[test]
fn replaced_text_does_not_end_its_paragraph() {
    for command in [
        set("/", r#""find":"a","replace":"xx""#),
        set("/", r#""find":" ","replace":"""#),
        set("/body/p[2]/r[1]", r#""text":"Other""#),
        set("/body/p[2]", r#""text":"Other""#),
        set("/body/p[last()]", r#""text":"Other","align":"center""#),
    ] {
        let done = apply(
            &paragraphs(),
            std::slice::from_ref(&command),
            BatchMode::Atomic,
        );
        assert_eq!(faults(&done), [""; 0], "{command}");
    }
}

fn sources() -> Vec<PathBuf> {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let mut found = Vec::new();
    for folder in [
        "microsoft-office/word",
        "ole/doc",
        "poi/test-data/document",
        "poi/test-data/hpsf",
        "unified-ops/acceptance-fixtures",
        "libreoffice-core/sw/qa/core/doc/data",
    ] {
        for entry in std::fs::read_dir(root.join(folder)).unwrap() {
            let path = entry.unwrap().path();
            if path.extension().is_some_and(|kind| kind == "doc") {
                found.push(path);
            }
        }
    }
    found.sort();
    found
}

/// A small generator, so that a failure repeats.
struct Random(u64);

impl Random {
    fn below(&mut self, limit: usize) -> usize {
        self.0 = self
            .0
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1);
        (self.0 >> 33) as usize % limit
    }

    fn command(&mut self) -> String {
        let number = self.below(12) + 1;
        let path = match self.below(14) {
            0 => "/header[1]/p[1]".to_owned(),
            1 => "/footnote[1]/p[1]".to_owned(),
            10 => "/footer[1]/p[1]".to_owned(),
            11 => "/endnote[1]/p[1]".to_owned(),
            2 | 3 => "/body/p[last()]".to_owned(),
            4 => "/body/tbl[1]/tr[1]/tc[1]/p[1]".to_owned(),
            _ => format!("/body/p[{number}]"),
        };
        let index = ["", r#","index":0"#, r#","index":1"#, r#","index":2"#][self.below(4)];
        let run = format!("{path}/r[{}]", self.below(3) + 1);
        match self.below(14) {
            10 => add("/", "header", "", r#""text":"New header""#),
            11 => add(
                "/section[1]",
                "footer",
                "",
                r#""text":"Page","field":"page""#,
            ),
            12 => {
                let kind = ["header", "footer", "footnote", "endnote", "toc"][self.below(5)];
                format!(r#"{{"command":"remove","path":"/{kind}[1]"}}"#)
            },
            0 => set(&path, r#""text":"New text""#),
            1 => set(&run, r#""text":"new run""#),
            2 => set(&path, r#""align":"center""#),
            3 => set("/", r#""find":"e","replace":"yy""#),
            4 => format!(r#"{{"command":"remove","path":"{path}"}}"#),
            5 => format!(r#"{{"command":"remove","path":"{run}"}}"#),
            6 => add("/body", "p", "", r#""text":"Last","align":"right""#),
            _ => {
                let mut all = insertions(&path, index);
                all.swap_remove(self.below(all.len()))
            },
        }
    }
}

#[test]
fn random_edits_keep_the_paragraphs_of_every_source() {
    let mut changed = 0;
    for (number, path) in sources().iter().enumerate() {
        // Encrypted, read-only and damaged files take no edits.
        let Ok(seed) = open_bytes(std::fs::read(path).unwrap()) else {
            continue;
        };
        let mut random = Random(number as u64 + 1);
        for _ in 0..3 {
            let commands: Vec<_> = (0..6).map(|_| random.command()).collect();
            let json = format!("[{}]", commands.join(","));
            let Ok(done) = seed.batch(items(&json), BatchMode::BestEffort) else {
                break;
            };
            let mut done = done.into_file();
            if let Ok(commit) = done.refresh(&Options::new()) {
                done = commit.file().clone();
            }
            if done.to_bytes().unwrap() == seed.to_bytes().unwrap() {
                continue;
            }
            changed += 1;
            assert_eq!(faults(&done), [""; 0], "{} {json}", path.display());
        }
    }
    assert!(changed > 100, "{changed} edited files");
}

/// Files written by earlier versions end the paragraph after inserted text.
/// Any later edit repairs them.
#[test]
fn an_edit_repairs_the_paragraphs_of_an_older_file() {
    let old = include_bytes!(
        "../../../test-data/unified-ops/acceptance-fixtures/open-paragraph-ends.doc"
    );
    let old = open_bytes(old.to_vec()).unwrap();
    assert_eq!(faults(&old).len(), 6);
    let text = |file: &File| file.text().unwrap().to_string();
    let command = set("/body/p[1]", r#""align":"center""#);
    let new = apply(&old, &[command], BatchMode::Atomic);
    assert_eq!(faults(&new), [""; 0]);
    assert_eq!(text(&new), text(&old));
}

#[test]
fn section_marks_end_their_own_paragraphs_in_word() {
    let commands = [
        add("/body", "section", "", r#""columns":"2,1cm""#),
        add("/body", "p", "", r#""text":"Next""#),
        add("/", "section", "", r#""type":"continuous""#),
    ];
    for source in [paragraphs(), stories()] {
        let file = apply(&source, &commands, BatchMode::Atomic);
        assert_eq!(faults(&file), [""; 0]);
    }
}
