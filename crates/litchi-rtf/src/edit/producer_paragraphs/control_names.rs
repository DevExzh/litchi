//! RTF control words that affect paragraph boundaries and insertion points.
//! Fixed-width, sorted keys avoid allocating a name per opening brace.
//! The scanner only passes ASCII letters, so zero padding is unambiguous.

const fn key<const N: usize>(word: &[u8]) -> [u8; N] {
    let mut out = [0; N];
    let (prefix, _) = out.split_at_mut(word.len());
    prefix.copy_from_slice(word);
    out
}

// Tested on every control word in a paragraph scan. A direct match
// avoids a padded copy and binary search in the inner loop.
pub(super) fn produces_content(word: &[u8]) -> bool {
    matches!(
        word,
        b"par"
            | b"line"
            | b"lbr"
            | b"tab"
            | b"u"
            | b"bin"
            | b"page"
            | b"column"
            | b"sect"
            | b"cell"
            | b"row"
            | b"nestcell"
            | b"nestrow"
            | b"emdash"
            | b"endash"
            | b"emspace"
            | b"enspace"
            | b"qmspace"
            | b"bullet"
            | b"lquote"
            | b"rquote"
            | b"ldblquote"
            | b"rdblquote"
            | b"zwj"
            | b"zwnj"
            | b"zwbo"
            | b"zwnbo"
            | b"ltrmark"
            | b"rtlmark"
            | b"chdate"
            | b"chdpl"
            | b"chdpa"
            | b"chtime"
            | b"chpgn"
            | b"sectnum"
            | b"chftn"
            | b"chatn"
            | b"chftnsep"
            | b"chftnsepc"
    )
}

static DESTINATIONS: [[u8; 18]; 51] = [
    key(b"annotation"),
    key(b"atnid"),
    key(b"bkmkend"),
    key(b"bkmkstart"),
    key(b"colorschememapping"),
    key(b"colortbl"),
    key(b"datastore"),
    key(b"defchp"),
    key(b"defpap"),
    key(b"do"),
    key(b"field"),
    key(b"filetbl"),
    key(b"fldinst"),
    key(b"fldrslt"),
    key(b"fonttbl"),
    key(b"footer"),
    key(b"footerf"),
    key(b"footerl"),
    key(b"footerr"),
    key(b"footnote"),
    key(b"header"),
    key(b"headerf"),
    key(b"headerl"),
    key(b"headerr"),
    key(b"info"),
    key(b"latentstyles"),
    key(b"listoverridetable"),
    key(b"listtable"),
    key(b"mmath"),
    key(b"mmathPara"),
    key(b"mmathPr"),
    key(b"moMath"),
    key(b"moMathPara"),
    key(b"nonshppict"),
    key(b"object"),
    key(b"pgdsctbl"),
    key(b"pict"),
    key(b"result"),
    key(b"revtbl"),
    key(b"rsidtbl"),
    key(b"shp"),
    key(b"shpgrp"),
    key(b"shppict"),
    key(b"shptxt"),
    key(b"stylesheet"),
    key(b"tc"),
    key(b"themedata"),
    key(b"txe"),
    key(b"wgrffmtfilter"),
    key(b"xe"),
    key(b"xmlnstbl"),
];

pub(super) fn destination(word: &[u8]) -> bool {
    word.len() <= 18 && DESTINATIONS.binary_search(&key(word)).is_ok()
}

#[cfg(test)]
#[test]
fn unique_sorted_control_words() {
    assert!(DESTINATIONS.is_sorted_by(|a, b| a < b));
}
