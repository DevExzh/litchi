//! Replay worksheet settings after cells so consecutive cell writes
//! can share a transaction.

use super::{BatchItem, Out, Props, trial};
use crate::{Key, format::ods::Node, transaction::SemanticLimits};

#[derive(Default)]
pub(super) struct Layout {
    pending: Vec<(usize, Props<'static>)>,
    xml_bytes: usize,
    pictures: crate::format::ods::Pictures,
}

impl Layout {
    pub(super) fn collect(&mut self, out: &mut Out, node: &Node<'_>, index: usize) {
        self.pictures.collect(node, index);
        if node.has_validations() {
            out.skip_sheet_format(index, "ODS data validation");
        }
        if node.has_conditional_formats() {
            out.skip_sheet_format(index, "ODS conditional formatting");
        }
        let mut skipped = false;
        let mut omitted_filter = false;
        if let Some(props) = node.dump_bands(&mut skipped, &mut omitted_filter, &mut self.xml_bytes)
            && !props.is_empty()
        {
            self.pending.push((index, props));
        }
        if omitted_filter {
            out.skip_sheet_format(index, "ODS auto-filter conditions or multiple ranges");
        }
        if skipped {
            out.skip_sheet_format(index, "ODS unsupported outline or print titles");
        }
    }

    pub(super) fn finish(mut self, out: &mut Out, sheets: usize) {
        if !self.pending.is_empty() {
            self.emit_layout(out, sheets);
        }
        if !self.pictures.is_empty() {
            emit_pictures(out, self.pictures, sheets);
        }
    }

    fn emit_layout(&mut self, out: &mut Out, sheets: usize) {
        let limits = SemanticLimits::default();
        // Charge the text in full, plus a per-item allowance for compressed
        // markup. Charging the entire XML repeatedly would count styles and
        // other omitted parts in every snapshot.
        let mut bytes = 4096_usize;
        let edits = out
            .items
            .iter()
            .filter(|item| {
                item.props.as_ref().is_some_and(|p| {
                    for (_, value) in p.iter() {
                        bytes = bytes.saturating_add(32 + value.as_text().map_or(0, str::len));
                    }
                    !plain_cell(p)
                })
            })
            .count();
        bytes = bytes.saturating_add(self.xml_bytes / 16);
        let snapshots = edits
            .saturating_add(sheets * 3)
            .saturating_add(self.pending.len());
        let skip = bytes.saturating_mul(snapshots).saturating_mul(2) > limits.max_snapshot_bytes();
        for (sheet, props) in self.pending.drain(..) {
            if skip || out.items.len() >= limits.max_operations() {
                out.skip_sheet_format(sheet, "ODS sheet layout or auto-filter at the replay limit");
            } else {
                out.set(&format!("/sheet[{sheet}]"), props);
            }
        }
    }
}

fn plain_cell(props: &Props<'_>) -> bool {
    props.len() == 1
        && ["value", "text", "formula"]
            .iter()
            .any(|&k| props.get(Key::wire(k)).is_some())
}

// Bound both trial modes by the more expensive publication pattern.
// Keep the conservative grid charge. Both modes publish consecutive
// picture additions on a sheet together, including shared resources.
struct Work {
    bytes: usize,
    left: usize,
}

impl Work {
    fn grid(items: &[BatchItem<'_>]) -> Self {
        let mut work = Self {
            bytes: 4096,
            left: 192 * 1024 * 1024,
        };
        for item in items {
            if let Some(props) = &item.props {
                work.grow(props, 1024);
            }
            if !work.charge() {
                break;
            }
        }
        work
    }

    fn grow(&mut self, props: &Props<'_>, markup: usize) {
        self.bytes = self.bytes.saturating_add(markup);
        for (_, v) in props.iter() {
            self.bytes = self.bytes.saturating_add(v.as_text().map_or(0, str::len));
        }
    }

    fn charge(&mut self) -> bool {
        self.left = self.left.saturating_sub(self.bytes);
        self.left > 0
    }
}

// Mirror the executor's staging boundary. A new group charges the full
// workbook. Within it, only the additional image and markup contribute.
#[derive(Default)]
struct PictureWork {
    staged: usize,
}

impl PictureWork {
    fn charge(
        &mut self,
        same_sheet: bool,
        props: Option<&Props<'_>>,
        before: usize,
        after: usize,
    ) -> usize {
        if same_sheet && self.staged < SemanticLimits::default().max_staged_bytes() {
            self.staged = self
                .staged
                .saturating_add(crate::batch::execute::ods::picture_bytes(props));
            after - before
        } else {
            self.staged = 0;
            after
        }
    }
}

#[derive(Clone, Default)]
struct Omitted {
    count: usize,
    index: u32,
    name: String,
}

impl Omitted {
    fn add(&mut self, count: usize, index: u32, name: &str) {
        if self.count == 0 || index < self.index {
            self.index = index;
            self.name = name.chars().take(120).collect();
        }
        self.count += count;
    }
}

// A picture can refer to a member embedded by an earlier picture. Keep
// them in order and let trial replay remove only suffixes of this list.
fn emit_pictures(out: &mut Out, pictures: crate::format::ods::Pictures, sheets: usize) {
    use crate::format::ods::PictureItem;
    let limits = SemanticLimits::default();
    let required = out.items.len();
    let mut work = Work::grid(&out.items);
    let mut skipped = vec![Omitted::default(); sheets + 1];
    let mut owners = Vec::new();
    let mut group = PictureWork::default();
    pictures.emit(&mut |sheet, item| {
        match item {
            PictureItem::Add(index, props) => {
                // A picture with effects also writes a graphic style.
                let styled = props.iter().any(|(key, _)| {
                    matches!(
                        key.as_str(),
                        "rotation" | "brightness" | "contrast" | "opacity" | "shadow" | "crop"
                    )
                });
                let before = work.bytes;
                work.grow(&props, if styled { 3072 } else { 1024 });
                let shared = owners.last().is_some_and(|&(owner, _)| owner == sheet);
                let cost = group.charge(shared, Some(&props), before, work.bytes);
                work.left = work.left.saturating_sub(cost);
                if out.items.len() >= limits.max_operations() || work.left == 0 {
                    return false;
                }
                owners.push((sheet, index));
                out.add(
                    &format!("/sheet[{sheet}]"),
                    crate::ElementKind::Picture,
                    props,
                );
            },
            PictureItem::Limit { count, index, name } => skipped[sheet].add(count, index, &name),
            PictureItem::Grouped(i,name)=>out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!("dump skipped grouped ODS picture {name:?} on /sheet[{sheet}]/picture[{i}]"),
            )),
            PictureItem::Omitted(i, name) => out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!(
                    "dump skipped ODS picture {name:?} on /sheet[{sheet}]/picture[{i}]: replay cannot restore it at this position"
                ),
            )),
            PictureItem::Warning(i, reason) => out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!(
                    "dump skipped {reason} or unsupported ODS pictures on /sheet[{sheet}]/picture[{i}]"
                ),
            )),
            PictureItem::Unsupported => out.skip_sheet_format(sheet, "unsupported ODS pictures"),
        }
        true
    });
    let count = owners.len();
    // Large groups can also approach the XML or resource limits even
    // though the two compressed snapshots still fit comfortably.
    if count != 0
        && (work.bytes >= litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES / 4
            || history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 4)
    {
        let mut ranks = vec![0; required];
        ranks.extend((1u32..).take(count));
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            true,
            &|items, _| history(items),
            &mut |_, rank, item| {
                let (sheet, index) = owners[rank as usize - 1];
                let name = item
                    .props
                    .as_ref()
                    .and_then(|props| props.get(Key::wire("name")))
                    .and_then(crate::PropValue::as_text)
                    .unwrap_or_default();
                skipped[sheet].add(1, index, name);
            },
        );
    }
    for (sheet, loss) in skipped.into_iter().enumerate() {
        if loss.count > 0 {
            let plural = if loss.count == 1 { "" } else { "s" };
            let name = if loss.name.is_empty() {
                String::new()
            } else {
                format!(" ({:?})", loss.name)
            };
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!(
                    "dump skipped {} ODS picture{plural} at the replay limit starting at /sheet[{sheet}]/picture[{}]{name}",
                    loss.count, loss.index
                ),
            ));
        }
    }
}

// Count both sides of each publication. This only decides when to try
// replay and how far to retreat after a refusal, never which cells to drop.
pub(super) fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> usize {
    let mut bytes = 4096usize;
    let mut total = 0usize;
    let mut group = PictureWork::default();
    let mut previous = None;
    for item in items {
        let before = bytes;
        let picture = item.kind.as_deref() == Some("picture");
        let sheet = if picture {
            item.parent.as_deref()
        } else {
            None
        };
        bytes = bytes.saturating_add(if picture { 4096 } else { 128 });
        if let Some(props) = &item.props {
            for (_, value) in props.iter() {
                bytes = bytes.saturating_add(32 + value.as_text().map_or(0, str::len));
            }
        }
        let cost = group.charge(
            sheet.is_some() && sheet == previous,
            item.props.as_ref(),
            before,
            bytes,
        );
        total = total.saturating_add(cost.saturating_mul(2));
        previous = sheet;
    }
    total
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn best_effort_charges_each_plain_cell_before_pictures() {
        let mut items = Vec::new();
        for _ in 0..200 {
            let mut sheet = BatchItem::new("add");
            sheet.props = Some(Props::new().with(Key::wire("name"), "Tab"));
            items.push(sheet);
            for _ in 0..10 {
                let mut cell = BatchItem::new("set");
                cell.props = Some(Props::new().with(Key::wire("value"), "plain"));
                items.push(cell);
            }
        }
        assert_eq!(Work::grid(&items).left, 0);
    }

    #[test]
    fn picture_history_counts_one_snapshot_pair_per_group() {
        let mut picture = BatchItem::new("add");
        picture.kind = Some("picture".into());
        picture.parent = Some("/sheet[1]".into());
        picture.props = Some(Props::new().with(Key::wire("src"), "cid:Pictures/image1.png"));
        let mut items = vec![picture; 3000];
        let shared = history(&mut items.iter());
        assert!(shared < SemanticLimits::default().max_snapshot_bytes() / 4);
        items[2999].parent = Some("/sheet[2]".into());
        assert!(history(&mut items.iter()) > shared);
        let mut group = PictureWork {
            staged: SemanticLimits::default().max_staged_bytes(),
        };
        assert_eq!(group.charge(true, None, 200, 300), 300);
        assert_eq!(group.charge(true, None, 300, 400), 100);
    }
}

/// Consecutive equal formats travel as one range after the content edits.
#[derive(Default)]
pub(super) struct Numbers(Vec<(u32, (u32, u32, u32, u32), &'static str)>);

impl Numbers {
    pub(super) fn push(&mut self, sheet: u32, (x, y): (u32, u32), code: &'static str) {
        if let Some((s, (r, c, end, last), held)) = self.0.last_mut()
            && *s == sheet
            && *held == code
        {
            if *r == y && *last + 1 == x {
                *last = x;
                return;
            }
            if *c == x && *last == x && *end + 1 == y {
                *end = y;
                return;
            }
        }
        self.0.push((sheet, (y, x, y, x), code));
    }
}

#[inline(never)]
pub(super) fn extras(out: &mut Out, book: &crate::format::ods::Ods) {
    use crate::{Code, ElementKind, Error, format::workbook::Label};
    use litchi_ods::names::Definition;
    let start = out.items.len();
    let mut uncertain = false;
    let mut skipped = false;
    let definitions = match book.definitions() {
        Ok(names) => names,
        Err(_) => {
            skipped = true;
            &[]
        },
    };
    for def in definitions {
        if def.name().eq_ignore_ascii_case("Print_Titles")
            && let Some(sheet) = def.scope().sheet_name()
            && book.has_print_titles(sheet)
        {
            // The layout edit creates this local name together with the header bands.
            continue;
        }
        let (reference, base) = match def {
            Definition::Range(r) => {
                if !r.usable_as.is_empty() {
                    skipped = true;
                    continue;
                }
                (r.cell_range_address.clone(), &r.base_cell_address)
            },
            Definition::Expression(e) => {
                let text = &e.expression;
                let token = if text.starts_with('=') || text.contains(":=") {
                    text.clone()
                } else {
                    format!("of:={text}")
                };
                if !litchi_ods::codec::formula::pieces::complete(&token) {
                    skipped = true;
                    continue;
                }
                if !token.starts_with("of:=") {
                    uncertain = true;
                }
                (token, &e.base_cell_address)
            },
        };
        let mut props = Props::new()
            .with(Key::wire("name"), def.name().to_owned())
            .with(Key::wire("ref"), reference);
        if let Some(sheet) = def.scope().sheet_name() {
            props.push(
                Key::wire("scope"),
                if sheet.eq_ignore_ascii_case("workbook") {
                    format!("'{sheet}'")
                } else {
                    sheet.to_owned()
                },
            );
        }
        if let Some(base) = base {
            let valid = litchi_ods::advanced::sheet_features::parse_address(base).is_some_and(
                |(owner, (r, c, y, x))| {
                    (r, c) == (y, x)
                        && owner.is_some_and(|name| {
                            book.worksheets().is_ok_and(|sheets| {
                                sheets.iter().any(|s| s.name.eq_ignore_ascii_case(&name))
                            })
                        })
                },
            );
            if !valid {
                skipped = true;
                continue;
            }
            props.push(Key::wire("baseCell"), base.clone());
        }
        out.add("/", ElementKind::NamedRange, props);
    }
    let names = out.items.len();
    for (sheet, (r, c, y, x), code) in std::mem::take(&mut out.ods_numbers.0) {
        let mut path = format!("/sheet[{}]/{}", sheet + 1, Label::cell(c, r).as_str());
        if (y, x) != (r, c) {
            path.push(':');
            path.push_str(Label::cell(x, y).as_str());
        }
        out.set(&path, Props::new().with(Key::wire("numberformat"), code));
    }
    let mut dropped = false;
    if out.items.len() > start {
        let limits = SemanticLimits::default();
        let mut ranks = vec![0; start];
        ranks.extend((1u32..).take(out.items.len() - start));
        let near = uncertain
            || (history(&mut out.items.iter()) > limits.max_snapshot_bytes() / 2
                && !compact_history(&out.items, limits.max_snapshot_bytes()));
        trial::settle(
            out.format,
            &mut out.items,
            &mut ranks,
            near,
            &|items, _| history(items),
            &mut |_, rank, _| {
                if start + rank as usize <= names {
                    skipped = true;
                } else {
                    dropped = true;
                }
            },
        );
    }
    if skipped {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            "dump skipped ODS named ranges or expressions that could not be replayed",
        ));
    }
    if dropped {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            "dump skipped ODS number formats at the replay limit",
        ));
    }
}

// In a compact value grid, the same XML tags, style and namespace
// declarations occur in every cell. Charge the variable text in full
// and allow for compressed tags per cell in both modes.
fn compact_history(items: &[BatchItem<'_>], limit: usize) -> bool {
    let mut bytes = 8192usize;
    let mut spent = 0usize;
    for item in items {
        let cell = item
            .path
            .as_deref()
            .and_then(|p| p.rsplit_once('/'))
            .is_some_and(|(sheet, addr)| {
                sheet.starts_with("/sheet[") && addr.starts_with(|c: char| c.is_ascii_uppercase())
            });
        if item.kind.as_deref() == Some("picture") {
            return false;
        }
        bytes = bytes.saturating_add(if cell { 48 } else { 1024 });
        if let Some(props) = &item.props {
            for (key, v) in props.iter() {
                if cell
                    && !matches!(
                        key.as_str(),
                        "value"
                            | "font.bold"
                            | "font.italic"
                            | "alignment.wrapText"
                            | "numberformat"
                    )
                {
                    return false;
                }
                let n = v.as_text().map_or(0, str::len);
                if n > 64 {
                    return false;
                }
                bytes = bytes.saturating_add(8 + n);
            }
        }
        spent = spent.saturating_add(bytes.saturating_mul(2));
        if spent > limit {
            return false;
        }
    }
    true
}

#[cfg(test)]
#[test]
fn one_name_beside_a_formatted_column_needs_no_trial() -> crate::Result<()> {
    use crate::{NewNode, create, props};
    let file = create(litchi_core::FileFormat::Ods)?
        .set(
            "/Sheet1/A1:A1600",
            props! {Key::wire("value")=>42,Key::wire("font.bold")=>true},
        )?
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Area")
                .prop(Key::wire("ref"), "Sheet1!$A$1:$A$1600"),
        )?
        .file;
    trial::REPLAYS.set(0);
    let dump = file.dump()?;
    assert!(dump.items().len() >= 1600);
    assert!(
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("namedrange"))
    );
    assert_eq!(trial::REPLAYS.get(), 0);
    Ok(())
}
