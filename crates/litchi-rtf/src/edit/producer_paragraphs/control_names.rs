//! RTF control words that affect paragraph boundaries and insertion points.
//! Fixed-width, sorted keys avoid allocating a name per opening brace.
//! The scanner only passes ASCII letters, so zero padding is unambiguous.

const fn key<const N: usize>(word: &[u8]) -> [u8; N] {
    let mut out = [0; N];
    let (prefix, _) = out.split_at_mut(word.len());
    prefix.copy_from_slice(word);
    out
}

static CONTENT: [[u8; 9]; 39] = [
    key(b"bin"),
    key(b"bullet"),
    key(b"cell"),
    key(b"chatn"),
    key(b"chdate"),
    key(b"chdpa"),
    key(b"chdpl"),
    key(b"chftn"),
    key(b"chftnsep"),
    key(b"chftnsepc"),
    key(b"chpgn"),
    key(b"chtime"),
    key(b"column"),
    key(b"emdash"),
    key(b"emspace"),
    key(b"endash"),
    key(b"enspace"),
    key(b"lbr"),
    key(b"ldblquote"),
    key(b"line"),
    key(b"lquote"),
    key(b"ltrmark"),
    key(b"nestcell"),
    key(b"nestrow"),
    key(b"page"),
    key(b"par"),
    key(b"qmspace"),
    key(b"rdblquote"),
    key(b"row"),
    key(b"rquote"),
    key(b"rtlmark"),
    key(b"sect"),
    key(b"sectnum"),
    key(b"tab"),
    key(b"u"),
    key(b"zwbo"),
    key(b"zwj"),
    key(b"zwnbo"),
    key(b"zwnj"),
];

pub(super) fn produces_content(word: &[u8]) -> bool {
    word.len() <= 9 && CONTENT.binary_search(&key(word)).is_ok()
}

static DESTINATIONS: [[u8; 18]; 47] = [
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
    key(b"mmathPr"),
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
    assert!(CONTENT.is_sorted_by(|a, b| a < b));
    assert!(DESTINATIONS.is_sorted_by(|a, b| a < b));
}
