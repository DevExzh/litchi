//! Legacy and modern comment CRUD through the package comment families.

use litchi_opc::part::BlobPart;
use litchi_opc::{PackURI, Part};
use litchi_pptx::Package;
use litchi_pptx::comments::{
    Author as LegacyAuthor, Comment as LegacyComment, Comments as LegacyComments,
    Conformance as LegacyConformance, List as LegacyList,
};
use litchi_pptx::modern_comments::{Author, Comment, Progress, Reply};

const SLIDE: &str = "/ppt/slides/slide1.xml";
const SLIDE_POSITION: usize = 0;
const AUTHOR_A: &str = "{CD37207E-7903-4ED4-8AE8-017538D2DF7E}";
const AUTHOR_B: &str = "{0B2043D4-0908-4C42-8A79-51EA2CC309F7}";
const COMMENT_A: &str = "{62A8A96D-E5A8-4BFC-B993-A6EAE3907CAD}";
const COMMENT_B: &str = "{ABCDEF12-3456-4ABC-8DEF-1234567890AB}";
const REPLY_A: &str = "{E524A04C-CF22-45D7-A60D-09322EA5A80D}";

/// A one-slide deck; its slide is `SLIDE`.
fn package() -> Package {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder.presentation().unwrap().add_slide().unwrap();
    builder.build().unwrap()
}

fn legacy_author(id: u32, name: &str) -> LegacyAuthor {
    LegacyAuthor {
        id,
        name: name.into(),
        initials: name.chars().next().unwrap().to_string(),
        last_index: 1,
        color_index: id,
    }
}

fn legacy_comment(author_id: u32, index: u32, text: &str) -> LegacyComment {
    LegacyComment {
        author_id,
        date_time: Some("2026-07-19T12:00:00Z".into()),
        index,
        x: 100,
        y: 200,
        text: text.into(),
    }
}

fn modern_author(id: &str, name: &str) -> Author {
    Author {
        id: id.into(),
        name: name.into(),
        initials: Some(name.chars().next().unwrap().to_string()),
        user_id: format!("{}@example.test", name.to_ascii_lowercase()),
        provider_id: "local-test".into(),
        namespace_declarations: Vec::new(),
        extension_xml: None,
    }
}

fn modern_comment(id: &str, author_id: &str, title: &str) -> Comment {
    Comment {
        id: id.into(),
        author_id: author_id.into(),
        status: None,
        created: "2026-07-19T12:00:00Z".into(),
        start_date: None,
        due_date: None,
        assigned_to: None,
        complete: None,
        title: Some(title.into()),
        namespace_declarations: Vec::new(),
        anchors: Vec::new(),
        position: None,
        reply_list_namespace_declarations: Vec::new(),
        replies: Vec::new(),
        reply_list_present: false,
        text_body_xml: None,
        extension_xml: None,
    }
}

fn modern_reply(id: &str, author_id: &str) -> Reply {
    Reply {
        id: id.into(),
        author_id: author_id.into(),
        status: None,
        created: "2026-07-19T12:01:00Z".into(),
        namespace_declarations: Vec::new(),
        text_body_xml: None,
        extension_xml: None,
    }
}

#[test]
fn legacy_author_and_slide_comment_crud_preserves_shared_target() {
    let package = package();
    let mut edit = package.edit_comments().unwrap();
    let graph = LegacyComments {
        author_relationship_id: "rIdLegacyAuthors".into(),
        author_part_name: "/ppt/commentAuthors.xml".into(),
        authors: vec![legacy_author(1, "Ada")],
        slides: vec![LegacyList {
            slide_part_name: SLIDE.into(),
            relationship_id: "rIdLegacyComments".into(),
            part_name: "/ppt/comments/comment1.xml".into(),
            comments: vec![legacy_comment(1, 1, "first")],
        }],
    };
    edit.set(&graph, LegacyConformance::Transitional).unwrap();

    edit.add_author(legacy_author(2, "Grace"), LegacyConformance::Transitional)
        .unwrap();
    edit.add(
        SLIDE_POSITION,
        legacy_comment(2, 1, "second"),
        LegacyConformance::Transitional,
    )
    .unwrap();
    let mut changed = legacy_comment(2, 1, "updated");
    changed.x = -50;
    edit.update(
        SLIDE_POSITION,
        2,
        1,
        changed.clone(),
        LegacyConformance::Strict,
    )
    .unwrap();
    edit.update(
        SLIDE_POSITION,
        2,
        1,
        changed,
        LegacyConformance::Transitional,
    )
    .unwrap();
    edit.reorder(
        SLIDE_POSITION,
        &[(2, 1), (1, 1)],
        LegacyConformance::Transitional,
    )
    .unwrap();
    edit.reorder_authors(&[2, 1], LegacyConformance::Transitional)
        .unwrap();
    let mut grace = edit.author(2).unwrap().unwrap();
    grace.name = "Grace Hopper".into();
    edit.update_author(2, grace.clone(), LegacyConformance::Transitional)
        .unwrap();
    edit.update_author(2, grace, LegacyConformance::Transitional)
        .unwrap();
    assert_eq!(
        edit.comment(SLIDE_POSITION, 2, 1).unwrap().unwrap().text,
        "updated"
    );
    assert!(
        edit.remove_author(2, LegacyConformance::Transitional)
            .is_err()
    );

    let package = edit.commit().unwrap().into_package();
    let comment_part = PackURI::new("/ppt/comments/comment1.xml").unwrap();
    let mut raw = package.edit_opc().unwrap();
    raw.update(|opc| {
        let mut shared_owner = BlobPart::new(
            PackURI::new("/ppt/shared-owner.xml").unwrap(),
            "application/xml".into(),
            Vec::new(),
        );
        shared_owner.relate_to("comments/comment1.xml", "urn:test:shared");
        opc.add_part(Box::new(shared_owner));
        Ok(())
    })
    .unwrap();
    let package = raw.commit().unwrap().into_package();
    let mut edit = package.edit_comments().unwrap();
    assert!(
        edit.remove(SLIDE_POSITION, 2, 1, LegacyConformance::Transitional)
            .unwrap()
    );
    assert!(
        edit.remove_author(2, LegacyConformance::Transitional)
            .unwrap()
    );
    assert!(
        edit.remove(SLIDE_POSITION, 1, 1, LegacyConformance::Transitional)
            .unwrap()
    );
    let package = edit.commit().unwrap().into_package();
    assert!(package.opc().unwrap().get_part(&comment_part).is_ok());
}

#[test]
fn modern_author_comment_and_reply_crud_is_graph_checked() {
    let package = package();
    let slide = SLIDE_POSITION;
    let mut edit = package.edit_modern_comments().unwrap();
    edit.add_author(modern_author(AUTHOR_A, "Ada")).unwrap();
    edit.add_author(modern_author(AUTHOR_B, "Grace")).unwrap();
    assert!(
        edit.add(
            slide,
            modern_comment(COMMENT_A, "{11111111-1111-4111-8111-111111111111}", "bad")
        )
        .is_err()
    );
    assert!(edit.comment(slide, COMMENT_A).unwrap().is_none());

    edit.add(slide, modern_comment(COMMENT_A, AUTHOR_A, "first"))
        .unwrap();
    edit.add(slide, modern_comment(COMMENT_B, AUTHOR_B, "second"))
        .unwrap();
    assert!(
        edit.add(slide, modern_comment(COMMENT_A, AUTHOR_A, "duplicate"))
            .is_err()
    );
    edit.add_reply(slide, COMMENT_A, modern_reply(REPLY_A, AUTHOR_B))
        .unwrap();
    assert!(
        edit.add_reply(slide, COMMENT_B, modern_reply(REPLY_A, AUTHOR_A))
            .is_err()
    );
    edit.update(slide, COMMENT_A, |comment| {
        comment.title = Some("updated".into());
        comment.assigned_to = Some(vec![AUTHOR_B.into()]);
        comment.complete = Some(Progress::new(75).unwrap());
    })
    .unwrap();
    assert_eq!(
        edit.comment(slide, COMMENT_A).unwrap().unwrap().complete,
        Some(Progress::new(75).unwrap())
    );
    edit.update_reply(slide, COMMENT_A, REPLY_A, |reply| {
        reply.created = "2026-07-19T12:02:00Z".into();
    })
    .unwrap();
    let replacement_reply = modern_reply(REPLY_A, AUTHOR_B);
    edit.replace_reply(slide, COMMENT_A, REPLY_A, replacement_reply)
        .unwrap();
    let mut replacement = edit.comment(slide, COMMENT_B).unwrap().unwrap();
    replacement.title = Some("replacement".into());
    edit.replace(slide, COMMENT_B, replacement).unwrap();
    edit.reorder(slide, &[COMMENT_B.into(), COMMENT_A.into()])
        .unwrap();
    edit.reorder_authors(&[AUTHOR_B.into(), AUTHOR_A.into()])
        .unwrap();
    edit.update_author(AUTHOR_A, |author| {
        author.name = "Ada Lovelace".into();
    })
    .unwrap();
    let mut ada = modern_author(AUTHOR_A, "Ada Lovelace");
    ada.initials = Some("AL".into());
    edit.replace_author(AUTHOR_A, ada).unwrap();
    assert_eq!(
        edit.reply(slide, COMMENT_A, REPLY_A)
            .unwrap()
            .unwrap()
            .author_id,
        AUTHOR_B
    );
    assert!(edit.remove_author(AUTHOR_B).is_err());
    assert!(edit.remove_reply(slide, COMMENT_A, REPLY_A).unwrap());
    edit.update(slide, COMMENT_A, |comment| {
        comment.assigned_to = None;
    })
    .unwrap();
    assert!(edit.remove(slide, COMMENT_B).unwrap());
    assert!(edit.remove_author(AUTHOR_B).unwrap());
    let committed = edit.commit().unwrap();
    assert!(committed.diagnostics().changed());
}

#[test]
fn detached_legacy_comments_stay_opaque_when_the_package_refers_to_them() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/slideshow/45545_Comment.pptx");
    for target in ["ppt/comments/comment1.xml", "PPT/comments/COMMENT1.xml"] {
        let mut opc = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
        opc.relate_to(target, "urn:keep");
        let name = PackURI::new("/ppt/comments/comment1.xml").unwrap();
        let saved = opc.get_part(&name).unwrap().blob().to_vec();
        let package =
            Package::from_bytes(&litchi_opc::PackageWriter::to_bytes(&opc).unwrap()).unwrap();
        let mut edit = package.edit_comments().unwrap();
        let graph = edit.comments().unwrap().unwrap();
        for (index, list) in graph.slides.iter().enumerate() {
            let c = &list.comments[0];
            assert!(
                edit.remove(index, c.author_id, c.index, LegacyConformance::Transitional)
                    .unwrap()
            );
        }
        let removed = edit.commit().unwrap().into_package();
        let reopened = Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
        let mut edit = reopened.edit_comments().unwrap();
        assert!(edit.comments().unwrap().unwrap().slides.is_empty());
        let author = &graph.authors[0];
        edit.add(
            0usize,
            legacy_comment(author.id, author.last_index + 1, "again"),
            LegacyConformance::Transitional,
        )
        .unwrap();
        let added = edit.commit().unwrap().into_package();
        assert_eq!(added.opc().unwrap().get_part(&name).unwrap().blob(), saved);
    }
}

#[test]
fn detached_modern_comments_and_authors_do_not_block_new_ones() {
    let package = package();
    let mut edit = package.edit_modern_comments().unwrap();
    let authors = edit.add_author(modern_author(AUTHOR_A, "Ada")).unwrap();
    let comments = edit
        .add(0usize, modern_comment(COMMENT_A, AUTHOR_A, "first"))
        .unwrap();
    let original = edit.commit().unwrap().into_package();
    let names = [authors.part_name, comments.part_name].map(|s| PackURI::new(s).unwrap());
    for alias in [false, true] {
        let mut raw = original.edit_opc().unwrap();
        raw.update(|opc| {
            for name in &names {
                let mut target = name.relative_ref("/");
                if alias {
                    target.make_ascii_uppercase();
                }
                opc.relate_to(&target, "urn:keep");
            }
            Ok(())
        })
        .unwrap();
        let source = raw.commit().unwrap().into_package();
        let mut edit = source.edit_modern_comments().unwrap();
        assert!(edit.remove(0usize, COMMENT_A).unwrap());
        assert!(edit.remove_author(AUTHOR_A).unwrap());
        let removed = edit.commit().unwrap().into_package();
        let reopened = Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
        let mut edit = reopened.edit_modern_comments().unwrap();
        assert!(edit.comments().unwrap().is_empty());
        assert!(edit.authors().unwrap().is_none());
        edit.add_author(modern_author(AUTHOR_B, "Grace")).unwrap();
        edit.add(0usize, modern_comment(COMMENT_B, AUTHOR_B, "again"))
            .unwrap();
        assert_eq!(edit.graph().unwrap().comments.len(), 1);
        let added = edit.commit().unwrap().into_package();
        for name in &names {
            assert_eq!(
                added.opc().unwrap().get_part(name).unwrap().blob(),
                original.opc().unwrap().get_part(name).unwrap().blob()
            );
        }
    }
}

fn alias_owner(opc: &mut litchi_opc::OpcPackage, owner: &str, id: &str) {
    let rels = opc
        .get_part_mut(&PackURI::new(owner).unwrap())
        .unwrap()
        .rels_mut();
    let target = rels.get(id).unwrap().target_ref();
    let (dir, file) = target.rsplit_once('/').unwrap();
    let alias = format!(
        "{dir}/{}.xml",
        file.strip_suffix(".xml").unwrap().to_ascii_uppercase()
    );
    assert_ne!(alias, target);
    rels.retarget(id, alias).unwrap();
}

fn check_removed(saved: &[u8], owner: &str, id: &str, name: &str) {
    let archive =
        litchi_opc::phys_pkg::OwnedPhysPkgReader::from_bytes(saved.to_vec(), Default::default())
            .unwrap();
    assert!(
        !archive
            .member_names()
            .unwrap()
            .iter()
            .any(|member| member.eq_ignore_ascii_case(&name[1..]))
    );
    let types = String::from_utf8(archive.read_member("[Content_Types].xml").unwrap()).unwrap();
    assert!(
        !types
            .to_ascii_lowercase()
            .contains(&name.to_ascii_lowercase())
    );
    let opc = litchi_opc::OpcPackage::from_bytes(saved, Default::default()).unwrap();
    assert!(
        opc.get_part(&PackURI::new(owner).unwrap())
            .unwrap()
            .rels()
            .get(id)
            .is_none()
    );
}

#[test]
fn legacy_comment_removal_uses_the_stored_name_and_undo_restores_the_alias() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/slideshow/45545_Comment.pptx");
    let mut opc = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let graph = litchi_pptx::comments::load_presentation_comments(&opc)
        .unwrap()
        .unwrap();
    let slide = graph
        .slides
        .iter()
        .find(|s| s.slide_part_name == SLIDE)
        .unwrap();
    assert_eq!(slide.part_name, "/ppt/comments/comment1.xml");
    alias_owner(&mut opc, SLIDE, &slide.relationship_id);
    let source = Package::from_bytes(&litchi_opc::PackageWriter::to_bytes(&opc).unwrap()).unwrap();
    let before = source.to_bytes().unwrap();
    let comment = &slide.comments[0];
    let mut edit = source.edit_comments().unwrap();
    assert!(
        edit.remove(
            SLIDE_POSITION,
            comment.author_id,
            comment.index,
            LegacyConformance::Transitional
        )
        .unwrap()
    );
    let commit = edit.commit().unwrap();
    let saved = commit.package().to_bytes().unwrap();
    check_removed(&saved, SLIDE, &slide.relationship_id, &slide.part_name);
    let restored = commit
        .package()
        .apply_comments(&commit.patch().inverse())
        .unwrap();
    assert!(restored.package().to_bytes().unwrap() == before);

    let reopened = Package::from_bytes(&saved).unwrap();
    let mut edit = reopened.edit_comments().unwrap();
    edit.add(
        SLIDE_POSITION,
        legacy_comment(comment.author_id, 99, "again"),
        LegacyConformance::Transitional,
    )
    .unwrap();
    assert_eq!(
        edit.comment(SLIDE_POSITION, comment.author_id, 99)
            .unwrap()
            .unwrap()
            .text,
        "again"
    );
    assert!(edit.commit().unwrap().diagnostics().changed());
}

#[test]
fn modern_comments_and_authors_remove_the_stored_names_and_undo_exactly() {
    let deck = package();
    let mut edit = deck.edit_modern_comments().unwrap();
    let authors = edit.add_author(modern_author(AUTHOR_A, "Ada")).unwrap();
    let comments = edit
        .add(SLIDE_POSITION, modern_comment(COMMENT_A, AUTHOR_A, "first"))
        .unwrap();
    let mut opc = edit.commit().unwrap().package().opc().unwrap().clone();
    let main = opc.main_document_part().unwrap().partname().to_string();
    alias_owner(&mut opc, &main, &authors.relationship_id);
    alias_owner(&mut opc, SLIDE, &comments.relationship_id);
    let source = Package::from_bytes(&litchi_opc::PackageWriter::to_bytes(&opc).unwrap()).unwrap();
    let before = source.to_bytes().unwrap();
    let mut edit = source.edit_modern_comments().unwrap();
    assert!(edit.remove(SLIDE_POSITION, COMMENT_A).unwrap());
    assert!(edit.remove_author(AUTHOR_A).unwrap());
    let commit = edit.commit().unwrap();
    let saved = commit.package().to_bytes().unwrap();
    check_removed(
        &saved,
        SLIDE,
        &comments.relationship_id,
        &comments.part_name,
    );
    check_removed(&saved, &main, &authors.relationship_id, &authors.part_name);
    let restored = commit
        .package()
        .apply_modern_comments(&commit.patch().inverse())
        .unwrap();
    assert!(restored.package().to_bytes().unwrap() == before);
    let reopened = Package::from_bytes(&saved).unwrap();
    let mut edit = reopened.edit_modern_comments().unwrap();
    edit.add_author(modern_author(AUTHOR_B, "Grace")).unwrap();
    edit.add(SLIDE_POSITION, modern_comment(COMMENT_B, AUTHOR_B, "again"))
        .unwrap();
    assert!(edit.commit().unwrap().diagnostics().changed());
}
