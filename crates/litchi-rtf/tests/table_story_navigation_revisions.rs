mod repair_support;

use litchi_rtf::raw::Tree;
use litchi_rtf::{
    CellStoryEvent, IndexEntry, NavigationEntry, Revision, RevisionAuthor, RevisionType,
    TableCellCoordinate, TableCellPath, write::Writer,
};
use std::borrow::Cow;

fn round_trip(source: &str) -> Tree<'static> {
    let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(&document).unwrap();
    Tree::parse_bytes(&output, litchi_rtf::read::OpenOptions::default()).unwrap()
}

#[test]
fn outer_cell_retains_navigation_and_both_revision_kinds() {
    let source = concat!(
        r#"{\rtf1\ansi{\*\revtbl{Ada;}}Body"#,
        r#"\trowd\cellx1440{\intbl A{\tc\v\tcl2 Cell}"#,
        r#"{\revised\revauth0\revdttm11 new}"#,
        r#"{\deleted\revauthdel0\revdttmdel12 old}Z\cell}\row}"#,
    );
    let document = round_trip(source);
    // Without a paragraph mark before the row, Word includes the
    // preceding literal in the first cell, ahead of the tracked runs.
    assert_eq!(document.text(), "");
    assert_eq!(document.navigation_entries().len(), 1);
    assert_eq!(document.revisions().len(), 2);
    let cell = &document.tables()[0].rows()[0].cells()[0];
    assert_eq!(cell.text(), "BodyAnewZ");
    assert!(
        cell.story_events()
            .iter()
            .any(|event| matches!(event, CellStoryEvent::NavigationEntry(_)))
    );
    assert!(
        cell.story_events()
            .iter()
            .any(|event| matches!(event, CellStoryEvent::RevisionStart(_)))
    );
    assert!(
        cell.story_events()
            .iter()
            .any(|event| matches!(event, CellStoryEvent::RevisionDeletion(_)))
    );
    assert!(matches!(
        document.navigation_entries()[0],
        NavigationEntry::TableOfContents(_)
    ));
    assert!(
        document
            .revisions()
            .iter()
            .any(|revision| revision.revision_type == RevisionType::Insertion
                && revision.content == "new")
    );
    assert!(
        document
            .revisions()
            .iter()
            .any(|revision| revision.revision_type == RevisionType::Deletion
                && revision.content == "old")
    );
}

#[test]
fn nested_cell_and_body_metadata_remain_independent() {
    let source = concat!(
        r#"{\rtf1\ansi{\*\revtbl{Ada;}}{\tc Body}"#,
        r#"{\revised\revauth0\revdttm1 body}"#,
        r#"\trowd\cellx1440{\intbl O"#,
        r#"{\intbl\itap2 N{\xe\v nested}{\revised\revauth0\revdttm2 ins}\nestcell}"#,
        r#"{\*\nesttableprops\itap2\trowd\cellx720\nestrow}"#,
        r#"X\cell}\row}"#,
    );
    let document = round_trip(source);
    assert_eq!(document.navigation_entries().len(), 2);
    assert_eq!(document.revisions().len(), 2);
    let outer = &document.tables()[0].rows()[0].cells()[0];
    let nested = &outer.nested_tables()[0].table.rows()[0].cells()[0];
    assert_eq!(outer.text(), "OX");
    assert_eq!(nested.text(), "Nins");
    assert!(nested.navigation_entry_references().next().is_some());
    assert_eq!(nested.revision_events().count(), 2);
}

#[test]
fn rejects_missing_metadata_conflicts_and_active_destinations() {
    for source in [
        r"{\rtf1{\*\revtbl{A;}}\trowd\cellx1000{\intbl{\revised\deleted\revauth0 x}\cell}\row}",
        r"{\rtf1\trowd\cellx1000{\intbl{\xe x{\field danger}}\cell}\row}",
        r"{\rtf1\trowd\cellx1000{\intbl{\tc\tcl10 bad}\cell}\row}",
    ] {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "accepted {source}"
        );
    }
}

#[test]
fn writer_rejects_unowned_multiple_wrong_kind_and_out_of_range_mutations() {
    let mut unowned = Tree::parse(
        r"{\rtf1\trowd\cellx1000{\intbl A\cell}\row}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    unowned
        .push_cell_navigation_entry_metadata(NavigationEntry::Index(
            IndexEntry::new(0, Cow::Borrowed("x")).unwrap(),
        ))
        .unwrap();
    assert!(Writer::new(Vec::new()).write_document(&unowned).is_err());

    let mut duplicate = Tree::parse(
        r"{\rtf1\trowd\cellx1000\cellx2000{\intbl A{\xe\v x}\cell}{\intbl B\cell}\row}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    duplicate.tables_mut()[0].rows_mut()[0].cells_mut()[1]
        .push_navigation_entry_reference(0, 0)
        .unwrap();
    assert!(Writer::new(Vec::new()).write_document(&duplicate).is_err());

    let mut wrong = Tree::parse(
        r"{\rtf1{\*\revtbl{A;}}\trowd\cellx1000{\intbl{\revised\revauth0 x}\cell}\row}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    let cell = &mut wrong.tables_mut()[0].rows_mut()[0].cells_mut()[0];
    cell.clear_revision_references();
    cell.push_deletion_revision_reference(0, 0).unwrap();
    assert!(Writer::new(Vec::new()).write_document(&wrong).is_err());

    let mut out_of_range = Tree::parse(
        r"{\rtf1\trowd\cellx1000{\intbl A\cell}\row}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    out_of_range.tables_mut()[0].rows_mut()[0].cells_mut()[0]
        .push_navigation_entry_reference(99, 0)
        .unwrap();
    assert!(
        Writer::new(Vec::new())
            .write_document(&out_of_range)
            .is_err()
    );
}

#[test]
fn atomic_outer_and_nested_mutation_round_trips() {
    let mut document = Tree::parse(
        concat!(
            r#"{\rtf1\trowd\cellx1000{\intbl O"#,
            r#"{\intbl\itap2 N\nestcell}"#,
            r#"{\*\nesttableprops\itap2\trowd\cellx500\nestrow}"#,
            r#"X\cell}\row}"#,
        ),
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    document
        .push_revision_author(RevisionAuthor::new(Cow::Borrowed("Ada")).unwrap())
        .unwrap();
    let outer = TableCellPath::outer(0, 0, 0);
    document
        .push_navigation_entry_for_cell(
            &outer,
            NavigationEntry::Index(IndexEntry::new(1, Cow::Borrowed("outer")).unwrap()),
        )
        .unwrap();
    let nested = outer.clone().with_nested(TableCellCoordinate {
        table_index: 0,
        row_index: 0,
        cell_index: 0,
    });
    document
        .push_revision_for_cell(
            &nested,
            Revision {
                revision_type: RevisionType::Insertion,
                author: Cow::Borrowed("Ada"),
                date: Some(Cow::Borrowed("7")),
                id: 0,
                content: Cow::Borrowed("N"),
                position: 0,
                range_end: 1,
            },
        )
        .unwrap();
    let reparsed = round_trip(
        &String::from_utf8({
            let mut output = Vec::new();
            Writer::new(&mut output).write_document(&document).unwrap();
            output
        })
        .unwrap(),
    );
    assert_eq!(reparsed.navigation_entries().len(), 1);
    assert_eq!(reparsed.revisions().len(), 1);
    let nested_cell = &reparsed.tables()[0].rows()[0].cells()[0].nested_tables()[0]
        .table
        .rows()[0]
        .cells()[0];
    assert_eq!(nested_cell.revision_events().count(), 2);
}

#[test]
fn table_revisions_without_an_author_are_kept() {
    use litchi_rtf::leniency::ReviewDefect;

    repair_support::assert_repaired(
        r"{\rtf1\trowd\cellx1000{\intbl{\revised x}\cell}\row}",
        litchi_rtf::leniency::Defect::from(ReviewDefect::UnattributedRevision),
    );
}
