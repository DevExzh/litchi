//! Preserve the cells when individual formatted sets would retain a copy
//! of the worksheet for every change, or exhaust the command count.
use super::super::budget::Xml;
use super::{BatchItem, Key, Out, Props, SemanticLimits};
use litchi_sheet::Cell;

fn cell(path: Option<&str>) -> Option<(&str, &str)> {
    let (sheet, at) = path?.rsplit_once('/')?;
    Cell::from_a1(at).ok()?;
    Some((sheet, at))
}

pub(in crate::batch::dump) fn compact(out: &mut Out, sheets: usize, reserve: usize) -> Vec<Xml> {
    let limits = SemanticLimits::default();
    if out.items.len() + reserve <= limits.max_operations() {
        if out.items.len() < 16 {
            return Vec::new();
        }

        let mut edits = 0usize;
        let mut rows = 0usize;
        let mut bytes = 0usize;
        for item in &out.items {
            rows += super::history::rows(item.path.as_deref().unwrap_or_default());
            if let Some(p) = &item.props
                && cell(item.path.as_deref()).is_some()
            {
                edits += usize::from(
                    !matches!(p.as_slice(), [(k,_)] if matches!(k.as_str(), "value" | "formula")),
                );
                bytes = bytes.saturating_add(
                    128 + p
                        .iter()
                        .map(|(_, v)| v.as_text().map_or(0, str::len))
                        .sum::<usize>(),
                );
            }
        }
        let limit = super::history::part_limit();
        if edits.saturating_mul(bytes).saturating_mul(4) < limits.max_snapshot_bytes()
            && bytes.saturating_mul(7) < limit.bytes
            && rows.saturating_mul(8) < limit.attributes
        {
            return Vec::new();
        }
    }
    let grid = fit_grid(out, sheets);
    pack(out);
    grid
}

// Keep row settings adjacent so they share the row writer. Never split
// one cell across blocks or move it past a non-row command.
#[cold]
fn pack(out: &mut Out) {
    let mut blocks: Vec<BatchItem<'static>> = Vec::new();
    let limits = SemanticLimits::default();
    let mut remaining = 0;
    let mut targets = 0;
    for item in std::mem::take(&mut out.items) {
        let Some((sheet, at)) = cell(item.path.as_deref()) else {
            if super::history::rows(item.path.as_deref().unwrap_or_default()) == 0 {
                out.items.append(&mut blocks);
            }
            out.items.push(item);
            continue;
        };
        let Some(props) = item.props else { continue };
        if props.is_empty() {
            continue;
        }
        // Reserve the native action, fill and border, plus the qualified
        // key and both the wire and native payload for each assignment.
        let base = if matches!(props.as_slice(),[(k,_)] if matches!(k.as_str(),"formula"|"value")) {
            crate::format::xlsx::write::dump::CELL_OVERHEAD + 32
        } else {
            1024
        };
        let cost = props.iter().fold(base, |sum, (k, v)| {
            sum.saturating_add(64 + k.as_str().len() + 2 * v.as_text().map_or(0, str::len))
        });
        if cost > remaining
            || targets == limits.max_expanded_targets()
            || blocks
                .last()
                .is_none_or(|b| b.path.as_deref() != Some(sheet))
        {
            let mut block = BatchItem::new("import");
            block.kind = Some("cells".into());
            block.path = Some(sheet.to_owned().into());
            blocks.push(block);
            remaining = limits.max_staged_bytes();
            targets = 0;
        }
        let block = blocks.last_mut().expect("started a worksheet block");
        let fields = block.props.get_or_insert_with(Props::new);
        for (k, v) in props {
            fields.push(Key::wire(format!("{at}.{}", k.as_str())), v);
        }
        targets += 1;
        remaining = remaining.saturating_sub(cost);
    }
    out.items.append(&mut blocks);
}

// Account for the published representation, not the source shared-string
// indices. Blocks on the same tab grow the same XML part. Reserve values
// before layout and cell styles, which may be left out independently.
#[cold]
fn fit_grid(out: &mut Out, sheets: usize) -> Vec<Xml> {
    let limit = super::history::part_limit();
    let mut parts = vec![Xml::new(224, 2, 8); sheets + 1];
    let mut index = 1;
    let mut last = None;
    let mut full = false;
    out.items.retain(|item|{
        if item.kind.as_deref()==Some("sheet"){
            index+=1;
            last=None;
            full=false;
        }
        let Some((_,at))=cell(item.path.as_deref()) else {return true;};
        if full {return false;}
        let Some(p)=item.props.as_ref() else {return true;};
        let row=Cell::from_a1(at).ok().map(|c| c.row());
        let value=p.get(Key::wire("value"));
        let text=value.and_then(crate::PropValue::as_text);
        let formula=p.get(Key::wire("formula")).and_then(crate::PropValue::as_text);
        let inline=text.is_some() && p.get(Key::wire("type")).is_none();
        let payload=text.or(formula).map_or(24,litchi_xlsx::workbook::Patch::inline_string_xml_len);
        let mut xml=if inline {
            Xml::new(r#"<c r="" t="inlineStr"><is><t xml:space="preserve"></t></is></c>"#.len(),3,7)
        } else {
            Xml::new(32,1+usize::from(text.is_some() || matches!(value,Some(crate::PropValue::Bool(_)))),5)
        };
        xml.bytes+=at.len()+payload;
        if row!=last {
            xml=xml+Xml::new(16+at.trim_start_matches(|c:char|c.is_ascii_alphabetic()).len(),1,2);
            last=row;
        }
        let next=parts[index]+xml;
        if !next.fits(limit) {
            full=true;
            out.warnings.push(crate::Error::new(crate::Code::UnsupportedProperty,
                format!("dump skipped XLSX cells at the worksheet XML limit starting at /sheet[{index}]/{at}")));
            return false;
        }
        parts[index]=next;
        true
    });
    let mut index = 1;
    let mut skipped = false;
    out.items.retain_mut(|item|{
        if item.kind.as_deref()==Some("sheet") { index+=1; skipped=false; }
        let Some(p)=&mut item.props else {return true;};
        let rows=super::history::rows(item.path.as_deref().unwrap_or_default());
        let xml=if rows>0 {
            Xml::new(rows*(24+24*p.len()),rows*(1+2*p.len()),2*rows)
        } else if cell(item.path.as_deref()).is_some() && p.iter().any(|(k,_)|!matches!(k.as_str(),"value"|"formula"|"type")) {
            Xml::new(10,1,0)
        } else {return true;};
        let next=parts[index]+xml;
        if next.fits(limit) {
            parts[index]=next;
            return true;
        }
        if !skipped {
            out.warnings.push(crate::Error::new(crate::Code::UnsupportedProperty,
                format!("dump skipped XLSX row or cell formatting at the worksheet XML limit on /sheet[{index}]")));
            skipped=true;
        }
        if rows>0 {return false;}
        p.retain(&mut |k,_|matches!(k,"value"|"formula"|"type"));
        !p.is_empty()
    });
    parts
}
