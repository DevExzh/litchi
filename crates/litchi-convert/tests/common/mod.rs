//! Test support for oracle tests: convert a native fixture, then compare the
//! result with the twin Microsoft Office authored in the target format.
//!
//! `test-data/microsoft-office/{word,excel,powerpoint}/` holds the same
//! document saved by Office as `.doc`/`.docx`, `.xls`/`.xlsx`/`.xlsb` and
//! `.ppt`/`.pptx` (see `manifest.json` there). [`pairs`] finds those twins;
//! [`Snapshot`] extracts the text and structure both sides must share, and
//! [`Snapshot::differences`] lists where they disagree.
//!
//! Each integration test includes this module with `mod common;` and uses
//! only part of it.

#![allow(
    dead_code,
    reason = "each integration test uses only part of the support module"
)]

#[cfg(feature = "sheet")]
pub(crate) mod sheet;
#[cfg(feature = "slide")]
pub(crate) mod slide;
#[cfg(feature = "word")]
pub(crate) mod word;

use std::fmt;
use std::path::{Path, PathBuf};

use litchi_convert::FileFormat;

/// The application folder of a format family under
/// `test-data/microsoft-office`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Family {
    Word,
    Excel,
    PowerPoint,
}

impl Family {
    const fn folder(self) -> &'static str {
        match self {
            Self::Word => "word",
            Self::Excel => "excel",
            Self::PowerPoint => "powerpoint",
        }
    }
}

/// The extension of the canonical document form of `format`.
pub(crate) fn extension(format: FileFormat) -> &'static str {
    match format {
        FileFormat::Doc => "doc",
        FileFormat::Docx => "docx",
        FileFormat::Xls => "xls",
        FileFormat::Xlsx => "xlsx",
        FileFormat::Xlsb => "xlsb",
        FileFormat::Ppt => "ppt",
        FileFormat::Pptx => "pptx",
        FileFormat::Odt => "odt",
        FileFormat::Rtf => "rtf",
        FileFormat::Ods => "ods",
        FileFormat::Odp => "odp",
        other => panic!("no fixture extension for {other:?}"),
    }
}

fn family_of(format: FileFormat) -> Family {
    match format {
        FileFormat::Doc | FileFormat::Docx | FileFormat::Odt | FileFormat::Rtf => Family::Word,
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb | FileFormat::Ods => Family::Excel,
        FileFormat::Ppt | FileFormat::Pptx | FileFormat::Odp => Family::PowerPoint,
        other => panic!("no fixture family for {other:?}"),
    }
}

/// `test-data/microsoft-office`.
pub(crate) fn corpus_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/microsoft-office")
}

/// One document Office saved in both the source and the target format.
#[derive(Debug, Clone)]
pub(crate) struct Pair {
    /// The file name without extension, such as `word-text-structure`.
    pub(crate) stem: String,
    /// The fixture in the source format.
    pub(crate) source: PathBuf,
    /// The native twin in the target format.
    pub(crate) twin: PathBuf,
}

impl Pair {
    /// The source bytes.
    pub(crate) fn source_bytes(&self) -> Vec<u8> {
        read(&self.source)
    }

    /// The twin bytes.
    pub(crate) fn twin_bytes(&self) -> Vec<u8> {
        read(&self.twin)
    }
}

/// Reads a fixture, naming it on failure.
pub(crate) fn read(path: &Path) -> Vec<u8> {
    std::fs::read(path).unwrap_or_else(|error| panic!("{}: {error}", path.display()))
}

/// Every fixture saved as both `from` and `to`, sorted by stem.
///
/// Password-protected fixtures (stem containing `encrypted`) are skipped;
/// they cannot be opened without their password.
pub(crate) fn pairs(from: FileFormat, to: FileFormat) -> Vec<Pair> {
    let family = family_of(from);
    assert_eq!(
        family,
        family_of(to),
        "{from:?} and {to:?} are not one family"
    );
    let folder = corpus_root().join(family.folder());
    let mut pairs: Vec<Pair> = std::fs::read_dir(&folder)
        .unwrap_or_else(|error| panic!("{}: {error}", folder.display()))
        .filter_map(|entry| {
            let path = entry.ok()?.path();
            let is_source = path
                .extension()
                .and_then(|extension| extension.to_str())
                .is_some_and(|extension| extension.eq_ignore_ascii_case(self::extension(from)));
            if !is_source {
                return None;
            }
            let stem = path.file_stem()?.to_str()?.to_owned();
            if stem.contains("encrypted") {
                return None;
            }
            let twin = path.with_extension(extension(to));
            twin.is_file().then_some(Pair {
                stem,
                source: path,
                twin,
            })
        })
        .collect();
    pairs.sort_by(|a, b| a.stem.cmp(&b.stem));
    pairs
}

/// One structural unit of a document, in document order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Block {
    /// A non-empty paragraph of the main story, with normalized text.
    Paragraph(String),
    /// A table with its row count.
    Table { rows: usize },
    /// A worksheet with its name.
    Sheet(String),
    /// A non-empty cell of the preceding sheet, with its displayed value.
    Cell {
        row: u32,
        column: u32,
        value: String,
    },
    /// A slide with its normalized text.
    Slide(String),
    /// The normalized speaker notes of the preceding slide.
    Notes(String),
}

/// The text and structure two equivalent documents share.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Snapshot {
    pub(crate) blocks: Vec<Block>,
}

/// One disagreement between two snapshots.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Difference {
    /// The block at `index` differs.
    Changed {
        index: usize,
        left: Block,
        right: Block,
    },
    /// Only the left snapshot has the block at `index`.
    OnlyLeft { index: usize, block: Block },
    /// Only the right snapshot has the block at `index`.
    OnlyRight { index: usize, block: Block },
}

impl fmt::Display for Difference {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Changed { index, left, right } => {
                write!(formatter, "#{index}: {left:?} != {right:?}")
            },
            Self::OnlyLeft { index, block } => write!(formatter, "#{index}: only left {block:?}"),
            Self::OnlyRight { index, block } => write!(formatter, "#{index}: only right {block:?}"),
        }
    }
}

impl Snapshot {
    /// Positional differences between `self` (left) and `other` (right).
    pub(crate) fn differences(&self, other: &Self) -> Vec<Difference> {
        let mut differences = Vec::new();
        let longest = self.blocks.len().max(other.blocks.len());
        for index in 0..longest {
            match (self.blocks.get(index), other.blocks.get(index)) {
                (Some(left), Some(right)) if left != right => {
                    differences.push(Difference::Changed {
                        index,
                        left: left.clone(),
                        right: right.clone(),
                    })
                },
                (Some(block), None) => differences.push(Difference::OnlyLeft {
                    index,
                    block: block.clone(),
                }),
                (None, Some(block)) => differences.push(Difference::OnlyRight {
                    index,
                    block: block.clone(),
                }),
                _ => {},
            }
        }
        differences
    }

    /// Panics, listing every difference, unless `self` equals `other`.
    #[track_caller]
    pub(crate) fn assert_matches(&self, other: &Self, context: &str) {
        let differences = self.differences(other);
        if !differences.is_empty() {
            let listed: Vec<String> = differences.iter().map(ToString::to_string).collect();
            panic!(
                "{context}: {} difference(s)\n{}",
                listed.len(),
                listed.join("\n")
            );
        }
    }
}

/// Normalizes extracted text: Office line, paragraph and cell marks become
/// spaces, runs of whitespace collapse to one space, and the ends are trimmed.
pub(crate) fn normalize(text: &str) -> String {
    text.split(|character: char| {
        character.is_whitespace() || matches!(character, '\u{7}' | '\u{b}' | '\u{c}')
    })
    .filter(|word| !word.is_empty())
    .collect::<Vec<_>>()
    .join(" ")
}

/// Extracts the snapshot of an Office document of any supported format.
#[allow(
    unused_variables,
    reason = "a build without family features has no extractor to pass the bytes to"
)]
pub(crate) fn snapshot(bytes: &[u8], format: FileFormat) -> Snapshot {
    match format {
        #[cfg(feature = "word")]
        FileFormat::Doc | FileFormat::Docx => word::snapshot(bytes, format),
        #[cfg(feature = "sheet")]
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb => sheet::snapshot(bytes, format),
        #[cfg(feature = "slide")]
        FileFormat::Ppt | FileFormat::Pptx => slide::snapshot(bytes, format),
        other => panic!("no snapshot extractor for {other:?} in this build"),
    }
}

/// The word-multiset Dice coefficient of two texts, in `0.0..=1.0`: twice
/// the number of shared words (counted with multiplicity) over the total
/// number of words. A word is a maximal run of alphanumeric characters,
/// lowercased character by character; two texts without words are
/// identical. The corpus replay scores conversions with the same formula.
pub(crate) fn dice(a: &str, b: &str) -> f64 {
    fn words(text: &str) -> std::collections::HashMap<String, u64> {
        let mut counts = std::collections::HashMap::new();
        for word in text
            .split(|character: char| !character.is_alphanumeric())
            .filter(|word| !word.is_empty())
        {
            let word: String = word.chars().flat_map(char::to_lowercase).collect();
            *counts.entry(word).or_insert(0) += 1;
        }
        counts
    }
    let (a, b) = (words(a), words(b));
    let total: u64 = a.values().sum::<u64>() + b.values().sum::<u64>();
    if total == 0 {
        return 1.0;
    }
    let shared: u64 = a
        .iter()
        .map(|(word, count)| b.get(word).copied().unwrap_or(0).min(*count))
        .sum();
    #[allow(
        clippy::cast_precision_loss,
        reason = "word counts stay far below 2^52"
    )]
    let ratio = 2.0 * shared as f64 / total as f64;
    ratio
}
