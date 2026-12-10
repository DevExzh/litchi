//! Restore the formatting owned by a Word property history. Independent
//! revision markers and section relationships keep their original XML.

use super::{bad_xml, unsupported, word};
use crate::Result;
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::{mce::InScopeNamespaces, private::in_scope_declarations};
use quick_xml::{events::Event, name::NamespaceResolver, reader::NsReader};
use std::{
    collections::{HashMap, HashSet},
    ops::Range,
};

type Splices = Vec<(Range<usize>, Vec<u8>)>;

/// The direct Word elements in each historical property type (ECMA-376
/// Part 1, CT_PPrBase, CT_RPrOriginal, CT_SectPrBase and table property types).
/// Track-change markers have their own dispositions.
fn history_member(owner: &[u8], child: &[u8]) -> bool {
    match owner {
        b"sectPr" => matches!(
            child,
            b"footnotePr"
                | b"endnotePr"
                | b"type"
                | b"pgSz"
                | b"pgMar"
                | b"paperSrc"
                | b"pgBorders"
                | b"lnNumType"
                | b"pgNumType"
                | b"cols"
                | b"formProt"
                | b"vAlign"
                | b"noEndnote"
                | b"titlePg"
                | b"textDirection"
                | b"bidi"
                | b"rtlGutter"
                | b"docGrid"
                | b"printerSettings"
        ),
        b"trPr" => matches!(
            child,
            b"cnfStyle"
                | b"divId"
                | b"gridBefore"
                | b"gridAfter"
                | b"wBefore"
                | b"wAfter"
                | b"cantSplit"
                | b"trHeight"
                | b"tblHeader"
                | b"tblCellSpacing"
                | b"jc"
                | b"hidden"
        ),
        b"tcPr" => matches!(
            child,
            b"cnfStyle"
                | b"tcW"
                | b"gridSpan"
                | b"hMerge"
                | b"vMerge"
                | b"tcBorders"
                | b"shd"
                | b"noWrap"
                | b"tcMar"
                | b"textDirection"
                | b"tcFitText"
                | b"vAlign"
                | b"hideMark"
                | b"headers"
        ),
        b"tblPr" | b"tblPrEx" => {
            matches!(
                child,
                b"tblW"
                    | b"jc"
                    | b"tblCellSpacing"
                    | b"tblInd"
                    | b"tblBorders"
                    | b"shd"
                    | b"tblLayout"
                    | b"tblCellMar"
                    | b"tblLook"
            ) || owner == b"tblPr"
                && matches!(
                    child,
                    b"tblStyle"
                        | b"tblpPr"
                        | b"tblOverlap"
                        | b"bidiVisual"
                        | b"tblStyleRowBandSize"
                        | b"tblStyleColBandSize"
                        | b"tblCaption"
                        | b"tblDescription"
                )
        },
        b"tblGrid" => child == b"gridCol",
        b"pPr" => matches!(
            child,
            b"pStyle"
                | b"keepNext"
                | b"keepLines"
                | b"pageBreakBefore"
                | b"framePr"
                | b"widowControl"
                | b"numPr"
                | b"suppressLineNumbers"
                | b"pBdr"
                | b"shd"
                | b"tabs"
                | b"suppressAutoHyphens"
                | b"kinsoku"
                | b"wordWrap"
                | b"overflowPunct"
                | b"topLinePunct"
                | b"autoSpaceDE"
                | b"autoSpaceDN"
                | b"bidi"
                | b"adjustRightInd"
                | b"snapToGrid"
                | b"spacing"
                | b"ind"
                | b"contextualSpacing"
                | b"mirrorIndents"
                | b"suppressOverlap"
                | b"jc"
                | b"textDirection"
                | b"textAlignment"
                | b"textboxTightWrap"
                | b"outlineLvl"
                | b"divId"
                | b"cnfStyle"
        ),
        b"rPr" => matches!(
            child,
            b"rStyle"
                | b"rFonts"
                | b"b"
                | b"bCs"
                | b"i"
                | b"iCs"
                | b"caps"
                | b"smallCaps"
                | b"strike"
                | b"dstrike"
                | b"outline"
                | b"shadow"
                | b"emboss"
                | b"imprint"
                | b"noProof"
                | b"snapToGrid"
                | b"vanish"
                | b"webHidden"
                | b"color"
                | b"spacing"
                | b"w"
                | b"kern"
                | b"position"
                | b"sz"
                | b"szCs"
                | b"highlight"
                | b"u"
                | b"effect"
                | b"bdr"
                | b"shd"
                | b"fitText"
                | b"vertAlign"
                | b"rtl"
                | b"cs"
                | b"em"
                | b"lang"
                | b"eastAsianLayout"
                | b"specVanish"
                | b"oMath"
        ),
        _ => false,
    }
}

/// Bindings introduced on the removed wrappers which the original owner
/// does not already supply. A local declaration on a moved child wins.
pub(super) fn inherited_difference(
    source: &NamespaceResolver,
    destination: &NamespaceResolver,
) -> InScopeNamespaces {
    let destination = InScopeNamespaces::from_declarations(in_scope_declarations(destination));
    let mut changed = in_scope_declarations(source);
    changed.retain(|(p, ns)| destination.namespace(p).unwrap_or_default() != ns.as_ref());
    if destination.namespace(b"").is_some_and(|s| !s.is_empty())
        && !source
            .bindings()
            .any(|(p, _)| matches!(p, quick_xml::name::PrefixDeclaration::Default))
    {
        changed.push((Box::from(&b""[..]), Box::from(&b""[..])));
    }
    InScopeNamespaces::from_declarations(changed)
}

#[derive(Clone, Copy)]
enum Child {
    Other,
    Current,
    AfterFormatting,
    Change,
    History,
    Previous,
    BeforeMerge,
    VerticalMerge,
    PreviousNumbering,
    NumberingMarker,
}

/// Rescan only the selected owner. Splice its direct formatting children;
/// the owner's tag, unrelated children and sibling transactions stay intact.
fn restore(
    xml: &[u8],
    owner: Range<usize>,
    change: Range<usize>,
    scope: &NamespaceResolver,
    merge_override: Option<&[u8]>,
    output: &mut Splices,
) -> Result<()> {
    let mut reader = NsReader::from_reader(&xml[owner.clone()]);
    *reader.resolver_mut() = scope.clone();
    let mut stack = Vec::<(usize, Child)>::new();
    let mut name = &[][..];
    let mut current = Vec::new();
    let mut previous = Vec::new();
    let mut numbering_markers = Vec::new();
    let mut prior_merge = None;
    let mut merge_position = 0;
    let mut anchor = None;
    let mut inherited = InScopeNamespaces::default();
    let mut seen = false;
    loop {
        let at = owner.start + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(bad_xml)?;
        let end = owner.start + reader.buffer_position() as usize;
        let empty = matches!(event, Event::Empty(_));
        let (start, child) = match event {
            Event::Start(e) | Event::Empty(e) => {
                let (ns, local) = reader.resolver().resolve_element(e.name());
                let local = local.as_ref();
                let w = word(ns);
                let role = if stack.is_empty() {
                    let finish = at + 1 + e.name().as_ref().len();
                    name = &xml[finish - local.len()..finish];
                    Child::Other
                } else if at == change.start {
                    if !w || local.strip_suffix(b"Change") != Some(name) || stack.len() != 1 {
                        return Err(unsupported("the property history has no matching owner"));
                    }
                    Child::Change
                } else if matches!(stack.last(), Some((_, Child::Change))) {
                    if !w || local != name || seen {
                        return Err(unsupported(
                            "the property history requires one previous property set",
                        ));
                    }
                    seen = true;
                    inherited = inherited_difference(reader.resolver(), scope);
                    Child::History
                } else if w
                    && matches!(stack.last(), Some((_, Child::PreviousNumbering)))
                    && matches!(local, b"numberingChange" | b"ins")
                {
                    Child::NumberingMarker
                } else if w && history_member(name, local) {
                    if stack.len() == 1 {
                        Child::Current
                    } else if matches!(stack.last(), Some((_, Child::History))) {
                        if merge_override.is_some() && local == b"vMerge" {
                            Child::VerticalMerge
                        } else if merge_override.is_some()
                            && matches!(local, b"cnfStyle" | b"tcW" | b"gridSpan" | b"hMerge")
                        {
                            Child::BeforeMerge
                        } else if local == b"numPr" {
                            Child::PreviousNumbering
                        } else {
                            Child::Previous
                        }
                    } else {
                        Child::Other
                    }
                } else if w
                    && stack.len() == 1
                    && matches!(
                        (name, local),
                        (b"pPr", b"rPr" | b"sectPr")
                            | (b"trPr", b"ins" | b"del")
                            | (b"tcPr", b"cellIns" | b"cellDel" | b"cellMerge")
                    )
                {
                    Child::AfterFormatting
                } else {
                    Child::Other
                };
                if !empty {
                    stack.push((at, role));
                    continue;
                }
                (at, role)
            },
            Event::End(_) => stack
                .pop()
                .ok_or_else(|| unsupported("unbalanced property history"))?,
            Event::Eof => break,
            _ => continue,
        };
        match child {
            Child::Current => {
                anchor.get_or_insert(start);
                current.push(start..end);
            },
            Child::Change | Child::AfterFormatting => {
                anchor.get_or_insert(start);
            },
            Child::NumberingMarker => numbering_markers.push(start..end),
            Child::PreviousNumbering => {
                let mut fragment = Vec::new();
                let mut cursor = start;
                for range in numbering_markers.drain(..) {
                    fragment.extend_from_slice(&xml[cursor..range.start]);
                    cursor = range.end;
                }
                fragment.extend_from_slice(&xml[cursor..end]);
                previous.extend_from_slice(
                    &inherited
                        .make_self_contained(&fragment, &Default::default())
                        .map_err(litchi_docx::Error::from)?,
                );
            },
            Child::Previous | Child::BeforeMerge | Child::VerticalMerge => {
                let at = previous.len();
                previous.extend_from_slice(
                    &inherited
                        .make_self_contained(&xml[start..end], &Default::default())
                        .map_err(litchi_docx::Error::from)?,
                );
                match child {
                    Child::BeforeMerge => merge_position = previous.len(),
                    Child::VerticalMerge => prior_merge = Some(at..previous.len()),
                    _ => {},
                }
            },
            _ => {},
        }
    }
    if !seen {
        return Err(unsupported(
            "the formatting revision has no previous properties",
        ));
    }
    if let Some(state) = merge_override {
        let range = prior_merge.unwrap_or(merge_position..merge_position);
        previous.splice(range, state.iter().copied());
    }
    current.push(change);
    let anchor = anchor.ok_or_else(|| unsupported("missing property history"))?;
    if !previous.is_empty() && !current.iter().any(|r| r.start == anchor) {
        output.push((anchor..anchor, std::mem::take(&mut previous)));
    }
    for range in current {
        let content = if range.start == anchor {
            std::mem::take(&mut previous)
        } else {
            Vec::new()
        };
        output.push((range, content));
    }
    Ok(())
}

pub(super) fn property_edits(
    xml: &[u8],
    selected: &HashSet<usize>,
    accept: bool,
    merges: &HashMap<usize, Vec<u8>>,
) -> Result<Splices> {
    if selected.is_empty() {
        return Ok(Vec::new());
    }
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut stack = Vec::<(usize, Option<Range<usize>>)>::new();
    let mut changes = Vec::new();
    let mut found = 0;
    loop {
        let at = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| unsupported("invalid revision offset"))?;
        let event = reader.read_event().map_err(bad_xml)?;
        let end = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| unsupported("invalid revision extent"))?;
        let (start, history) = match event {
            Event::Start(_) => {
                stack.push((at, None));
                continue;
            },
            Event::Empty(_) => (at, None),
            Event::End(_) => stack
                .pop()
                .ok_or_else(|| unsupported("unbalanced revision owner"))?,
            Event::Eof => break,
            _ => continue,
        };
        if selected.contains(&start) {
            found += 1;
            if accept {
                changes.push((start..end, Vec::new()));
            } else {
                let (_, pending) = stack
                    .last_mut()
                    .ok_or_else(|| unsupported("the property change has no owner"))?;
                if pending.replace(start..end).is_some() {
                    return Err(unsupported("duplicate property changes have one owner"));
                }
            }
        }
        if let Some(history) = history {
            restore(
                xml,
                start..end,
                history,
                reader.resolver(),
                merges.get(&start).map(Vec::as_slice),
                &mut changes,
            )?;
        }
    }
    if found != selected.len() {
        return Err(unsupported(
            "not every formatting revision has a source range",
        ));
    }
    Ok(changes)
}

#[cfg(test)]
mod tests {
    use super::*;
    fn format_changes(
        xml: &[u8],
        selected: &HashSet<usize>,
        accept: bool,
        budget: usize,
    ) -> Result<std::sync::Arc<Vec<u8>>> {
        super::super::splice(
            xml,
            property_edits(xml, selected, accept, &HashMap::new())?,
            budget,
        )
    }
    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    #[test]
    fn rejection_restores_only_historical_formatting_in_each_owner() {
        for (owner, current, prior, leading, trailing) in [
            (
                "sectPr",
                "<w:pgSz/>",
                "<w:pgMar/>",
                r#"<w:headerReference r:id="rId13"/><w:footerReference r:id="rId14"/>"#,
                "",
            ),
            (
                "trPr",
                "<w:cantSplit/>",
                "<w:tblHeader/>",
                "",
                r#"<w:ins w:id="2"/><w:del w:id="3"/>"#,
            ),
            (
                "tcPr",
                "<w:noWrap/>",
                "<w:tcW/>",
                "",
                r#"<w:cellMerge w:id="2"/>"#,
            ),
            ("tblPr", "<w:tblW/>", "<w:tblInd/>", "", ""),
            (
                "pPr",
                "<w:keepNext/>",
                "<w:keepLines/>",
                "",
                "<w:rPr/><w:sectPr/>",
            ),
            ("rPr", "<w:b/>", "<w:i/>", "", ""),
            (
                "rPr",
                "<w:b/>",
                "<w:i/>",
                r#"<w:ins w:id="2"/><w:del w:id="3"/>"#,
                "",
            ),
        ] {
            let root = format!(
                r#"<w:document xmlns:w="{W}" xmlns:r="urn:relationships" xmlns:x="urn:future"><w:pPr>"#
            );
            let owner_open = format!(r#"<w:{owner} x:flag="keep">"#);
            let foreign = "<x:opaque/>";
            let change = format!(
                r#"<w:{owner}Change w:id="1"><w:{owner}>{prior}</w:{owner}></w:{owner}Change>"#
            );
            let suffix = format!("</w:{owner}></w:pPr></w:document>");
            let xml =
                format!("{root}{owner_open}{leading}{current}{foreign}{trailing}{change}{suffix}");
            let selected = HashSet::from([xml.find(&change).unwrap()]);
            let restored = format_changes(xml.as_bytes(), &selected, false, usize::MAX).unwrap();
            assert_eq!(
                std::str::from_utf8(&restored).unwrap(),
                format!("{root}{owner_open}{leading}{prior}{foreign}{trailing}{suffix}"),
                "{owner}"
            );
        }
    }
    #[test]
    fn rejection_keeps_only_namespace_bindings_that_would_be_lost() {
        let xml = format!(
            r#"<w:document xmlns:w="{W}" xmlns:r="urn:outer" xmlns:x="urn:extra"><w:rPr><w:rPrChange xmlns:r="urn:inner"><w:rPr><w:b r:flag="1"/></w:rPr></w:rPrChange></w:rPr></w:document>"#
        );
        let result = format_changes(
            xml.as_bytes(),
            &HashSet::from([xml.find("<w:rPrChange").unwrap()]),
            false,
            usize::MAX,
        )
        .unwrap();
        let result = std::str::from_utf8(&result).unwrap();
        assert_eq!(result.matches("xmlns:r=").count(), 2);
        assert_eq!(result.matches("xmlns:x=").count(), 1);
        assert_eq!(result.matches("xmlns:w=").count(), 1);
    }
}
