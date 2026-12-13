//! Exercise patch branches with the same edits in shared and inline storage.
use litchi_opc::{BlobPart, PackURI, TargetMode, constants};
use litchi_xlsx::{Cell, Package, Value, workbook::Commit};

fn seed(shared: bool) -> Package {
    let mut book = Package::new().unwrap();
    // Keep the starting C1 inline, even when the workbook also has a table.
    let mut inline = book.edit().unwrap();
    inline
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("C1", "Alpha")
        .unwrap();
    book = inline.commit().unwrap().into_package();
    if shared {
        let mut pkg = book.into_plain_opc();
        pkg.try_add_part(Box::new(BlobPart::new(
            PackURI::new("/xl/sharedStrings.xml").unwrap(),
            constants::content_type::SML_SHARED_STRINGS.to_owned(),
            br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="2"><si><t>Sales</t></si><si><t>Existing</t></si></sst>"#.to_vec()
        ))).unwrap();
        pkg.get_part_mut(&PackURI::new("/xl/workbook.xml").unwrap())
            .unwrap()
            .rels_mut()
            .try_add_relationship(
                constants::relationship_type::SHARED_STRINGS.into(),
                "sharedStrings.xml".into(),
                "rIdStrings".into(),
                TargetMode::Internal,
            )
            .unwrap();
        book = Package::from_opc(pkg).unwrap();
    }
    let mut edit = book.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("A1", "Sales")
        .unwrap()
        .set("B1", 11)
        .unwrap();
    edit.add("Other")
        .unwrap()
        .set("A1", "Existing")
        .unwrap()
        .set("B1", 17)
        .unwrap();
    edit.commit().unwrap().into_package()
}

type SheetSnapshot = (String, Vec<(String, Cell)>);

fn snapshot(book: &Package) -> Vec<SheetSnapshot> {
    book.workbook_ref()
        .sheets()
        .map(|sheet| {
            let cells = sheet
                .stored_extent()
                .unwrap()
                .map(|extent| {
                    sheet
                        .cells(extent)
                        .unwrap()
                        .map(|(at, c)| (at.a1(), c.clone()))
                        .collect()
                })
                .unwrap_or_default();
            (sheet.name().to_owned(), cells)
        })
        .collect()
}

fn reopened(book: &Package) -> Package {
    Package::from_bytes(&book.to_bytes().unwrap()).unwrap()
}

fn check(actual: &Package, expected: &Package) {
    let expected = snapshot(expected);
    assert_eq!(snapshot(actual), expected);
    assert_eq!(snapshot(&reopened(actual)), expected);
}

#[derive(Clone)]
enum Action {
    Set(&'static str, &'static str, Value),
    ToggleSheet,
}
impl Action {
    fn commit(&self, book: &Package) -> Commit {
        let mut edit = book.edit().unwrap();
        match self {
            Self::Set(sheet, at, value) => {
                edit.sheet(*sheet)
                    .unwrap()
                    .unwrap()
                    .set(*at, value.clone())
                    .unwrap();
            },
            Self::ToggleSheet if book.workbook_ref().sheet("Third").unwrap().is_some() => {
                edit.remove("Third").unwrap().unwrap();
            },
            Self::ToggleSheet => {
                edit.add("Third").unwrap().set("A1", "Sales").unwrap();
            },
        }
        edit.commit().unwrap()
    }
}

// The inline workbook follows the pre-interning writer's semantics. Compare
// every stored cell on every sheet, including siblings outside the patch.
#[test]
fn tiny_workbook_branches_match_inline_semantics() {
    for mut state in [7_u32, 313, 1589, 3377, 11233, 51673, 81321, 213511] {
        let mut shared = seed(true);
        let mut inline = seed(false);
        for step in 0..16 {
            state = state.wrapping_mul(1664525).wrapping_add(1013904223);
            let target = if state & 16 == 0 { "Sheet1" } else { "Other" };
            let sibling = if target == "Sheet1" {
                "Other"
            } else {
                "Sheet1"
            };
            let at = if state & 32 == 0 { "A1" } else { "B1" };
            let action = match (state >> 8) % 4 {
                0 => Action::Set(target, at, Value::from(step + 100)),
                1 => Action::Set(target, at, Value::text(format!("new-{step}"))),
                2 => Action::Set(target, at, Value::text("Existing")),
                _ => Action::ToggleSheet,
            };
            let changed = action.commit(&shared);
            let expected = action.commit(&inline);
            check(changed.package(), expected.package());
            let other = match (state >> 16) % 3 {
                0 => Action::Set(sibling, "A1", Value::from(step + 200)),
                1 => Action::Set(sibling, "B1", Value::text("Sales")),
                _ if matches!(action, Action::Set(..)) => Action::ToggleSheet,
                _ => Action::Set(sibling, "B1", Value::text(format!("other-{step}"))),
            };
            let branch = other.commit(&shared).into_package();
            let control = other.commit(&inline).into_package();
            let old = branch.to_bytes().unwrap();
            let replay = reopened(&branch).apply(changed.patch()).unwrap();
            let oracle = reopened(&control).apply(expected.patch()).unwrap();
            check(replay.package(), oracle.package());
            assert_eq!(branch.to_bytes().unwrap(), old);
            let undo = reopened(replay.package())
                .apply(&replay.patch().inverse())
                .unwrap();
            check(undo.package(), &control);
            let later = other.commit(changed.package()).into_package();
            let inverse = reopened(&later).apply(&changed.patch().inverse()).unwrap();
            check(inverse.package(), &control);
            (shared, inline) = match (state >> 24) % 3 {
                0 => (undo.into_package(), control),
                1 => (changed.into_package(), expected.into_package()),
                _ => (replay.into_package(), oracle.into_package()),
            };
        }
    }
}

#[test]
fn sibling_appends_and_later_consumers_preserve_every_cell() {
    let mut state = 73_u32;
    let mut shared = seed(true);
    for step in 0..16 {
        state = state.wrapping_mul(1664525).wrapping_add(1013904223);
        let (target, sibling) = if state & 16 == 0 {
            ("Sheet1", "Other")
        } else {
            ("Other", "Sheet1")
        };
        let at = if state & 32 == 0 { "A1" } else { "B1" };
        let text = Value::text(format!("label-{step}"));
        let changed = Action::Set(target, at, text.clone()).commit(&shared);
        let occupied =
            Action::Set(sibling, at, Value::text(format!("sibling-{step}"))).commit(&shared);
        let reuse = Action::Set(sibling, at, text.clone());
        let reused = reuse.commit(changed.package());
        let inverse = changed.patch().inverse();
        let combined = Action::Set(target, at, text).commit(occupied.package());
        let remaining = reuse.commit(&shared);
        for (book, patch, expected) in [
            (occupied.package(), changed.patch(), combined.package()),
            (reused.package(), &inverse, remaining.package()),
        ] {
            let before = book.to_bytes().unwrap();
            let recipient = reopened(book);
            let applied = recipient.apply(patch).unwrap();
            check(applied.package(), expected);
            let undo = reopened(applied.package())
                .apply(&applied.patch().inverse())
                .unwrap();
            check(undo.package(), book);
            assert_eq!(recipient.to_bytes().unwrap(), before);
        }
        shared = if state & 64 == 0 {
            occupied.into_package()
        } else {
            reused.into_package()
        };
    }
}

#[test]
fn independent_appends_commute_after_normalization_and_reopen() {
    let initial = seed(true);
    let normalized = Action::Set("Sheet1", "E3", Value::from(111)).commit(&initial);
    let source = reopened(normalized.package());
    let first = Action::Set("Sheet1", "C1", Value::text("Fresh"));
    let second = Action::Set("Other", "B2", Value::text("Later"));
    let fresh = first.commit(&source);
    let later = second.commit(&source);
    let combined = second.commit(fresh.package());
    let inverse = fresh.patch().inverse();
    for (book, patch, expected) in [
        (later.package(), fresh.patch(), combined.package()),
        (combined.package(), &inverse, later.package()),
    ] {
        for recipient in [book.clone(), reopened(book)] {
            let before = recipient.to_bytes().unwrap();
            let applied = recipient.apply(patch).unwrap();
            check(applied.package(), expected);
            let undo = reopened(applied.package())
                .apply(&applied.patch().inverse())
                .unwrap();
            assert_eq!(undo.package().to_bytes().unwrap(), before);
            assert_eq!(recipient.to_bytes().unwrap(), before);
            let durable = applied.patch().durable().unwrap();
            check(&durable.apply(&recipient).unwrap(), expected);
        }
    }
}
