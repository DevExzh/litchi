use litchi_core::Error as CoreError;
use litchi_odb::{
    ActiveContentDisposition, ActiveContentKind, Builder, ChangeKind, Column, Component,
    ComponentDependencyKind, ComponentKind, ComponentTransferRefusal, ComponentTransferSupport,
    CompositionLimits, Connection, DependencyDisposition, EditPolicy, History, HistoryLimits,
    Index, IndexColumn, JoinedEdits, Key, KeyColumn, KeyKind, MergeChoice, MergePlan, Package,
    Patch, ProtectionDecision, ProtectionOperation, ProtectionRefusal, ProtectionSupport, Query,
    QueryDependencyReason, QueryDependencySupport, QueryJoinKind, QueryParameterKind,
    QueryRelationRole, QueryStatementKind, QueryUpdateTarget, RelationResolution, SealedPatch,
    SignatureCapability, SignaturePolicy, SubEdit, Table, TableKind,
};

const SOURCE: &str = r#"<?xml version="1.0" encoding="UTF-8"?><o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:database:1.0" xmlns:x="http://www.w3.org/1999/xlink"><o:body><o:database><d:data-source/><d:queries/></o:database></o:body></o:document-content>"#;

#[expect(clippy::unwrap_used, reason = "fixed compact fixture construction")]
fn source() -> Package {
    Builder::new().content_xml(SOURCE).build().unwrap()
}

fn limits() -> CompositionLimits {
    CompositionLimits::new(16, 16, 64, 16)
}

#[test]
fn signature_capabilities_are_public_with_or_without_verification() {
    let removal_only = SignatureCapability::InvalidationRemovalOnly;
    let unavailable = ProtectionRefusal::VerificationUnavailable;
    assert!(removal_only.can_remove_invalidated());
    assert!(!removal_only.can_verify());
    assert_eq!(
        unavailable.kind(),
        litchi_core::edit::RefusalKind::UnsupportedOperation
    );

    let capabilities = source().database().protection_capabilities();
    let (signature, decision) = if cfg!(feature = "sign") {
        (
            SignatureCapability::VerificationAndInvalidationRemovalOnly,
            ProtectionDecision::Supported,
        )
    } else {
        (removal_only, ProtectionDecision::Refused(unavailable))
    };
    assert_eq!(capabilities.signature(), signature);
    assert_eq!(
        capabilities.decision(ProtectionOperation::VerifySignatures),
        decision
    );
}

#[test]
#[expect(clippy::unwrap_used, reason = "fixed lazy-edit fixture construction")]
fn edit_borrows_content_until_first_mutation() {
    let database = source();
    let source_content = database.database().content_xml();
    let mut edit = database.edit();

    // Edit construction keeps the source XML borrowed.  This is the
    // allocation proof for the O(1) entry path; the first mutation is where
    // copy-on-write must materialize the staged buffer.
    assert_eq!(edit.staged_content_xml().as_ptr(), source_content.as_ptr());
    assert_eq!(edit.staged_content_xml().len(), source_content.len());

    edit.add_query(Query::new("lazy", "SELECT 1")).unwrap();
    assert_ne!(edit.staged_content_xml().as_ptr(), source_content.as_ptr());
    assert_ne!(edit.staged_content_xml(), source_content);
}

#[expect(
    clippy::unwrap_used,
    reason = "fixed semantic patch fixture construction"
)]
fn query_patch(source: &Package, name: &str, command: &str) -> Patch {
    let mut edit = source.edit();
    edit.add_query(Query::new(name, command)).unwrap();
    edit.commit().unwrap().patch().clone()
}

#[expect(
    clippy::shadow_reuse,
    clippy::unwrap_used,
    reason = "fixed two-sided conflict fixture construction"
)]
fn conflicting(left: &Patch, right: &Patch) -> bool {
    let left = left.prepare("left", limits()).unwrap();
    let right = right.prepare("right", limits()).unwrap();
    let mut left_joined = JoinedEdits::new(left.lineage().clone(), limits());
    left_joined.join(left).unwrap();
    let mut right_joined = JoinedEdits::new(right.lineage().clone(), limits());
    right_joined.join(right).unwrap();
    !MergePlan::new(left_joined, right_joined)
        .unwrap()
        .conflicts()
        .is_empty()
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn durable_semantic_patch_is_canonical_reversible_sealable_and_stale_checked() {
    let source = source();
    let patch = query_patch(&source, "durable", "SELECT 1");
    let durable = patch.durable().unwrap();
    let first = durable.to_deterministic_json().unwrap();
    assert_eq!(first, durable.to_deterministic_json().unwrap());
    assert!(
        std::str::from_utf8(&first)
            .unwrap()
            .contains("odb.query.create")
    );

    let decoded = litchi_odb::DurablePatch::from_deterministic_json(&first).unwrap();
    let applied = decoded.apply(&source).unwrap();
    assert!(
        applied
            .database()
            .catalog()
            .unwrap()
            .query("durable")
            .unwrap()
            .is_some()
    );
    assert_eq!(
        decoded.inverse().apply(&applied).unwrap().as_bytes(),
        source.as_bytes()
    );
    assert!(matches!(
        decoded.apply(&applied),
        Err(CoreError::PatchConflict)
    ));

    let sealed_json = decoded.seal().to_deterministic_json().unwrap();
    let sealed = SealedPatch::from_deterministic_json(&sealed_json).unwrap();
    assert_eq!(
        sealed.apply(&source).unwrap().as_bytes(),
        applied.as_bytes()
    );
    assert!(matches!(
        sealed.apply(&applied),
        Err(CoreError::PatchConflict)
    ));
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn independent_edits_join_deterministically_and_overlap_is_structured() {
    let source = source();
    let alpha = query_patch(&source, "alpha", "SELECT 1");
    let beta = query_patch(&source, "beta", "SELECT 2");
    let alpha_prepared = alpha.prepare("alpha", limits()).unwrap();
    let beta_prepared = beta.prepare("beta", limits()).unwrap();
    let mut joined = JoinedEdits::new(alpha_prepared.lineage().clone(), limits());
    joined.join(beta_prepared).unwrap();
    joined.join(alpha_prepared).unwrap();
    let composed = Patch::compose(joined).unwrap();
    let database = source.apply(&composed).unwrap().into_package();
    assert_eq!(
        database.database().catalog().unwrap().queries()[0].name(),
        "alpha"
    );
    assert_eq!(
        database.database().catalog().unwrap().queries()[1].name(),
        "beta"
    );

    let left = query_patch(&source, "same", "SELECT 3")
        .prepare("left", limits())
        .unwrap();
    let right = query_patch(&source, "same", "SELECT 4")
        .prepare("right", limits())
        .unwrap();
    let mut conflicts = JoinedEdits::new(left.lineage().clone(), limits());
    conflicts.join(left).unwrap();
    let error = conflicts.join(right).unwrap_err();
    assert!(matches!(
        error.failure(),
        litchi_core::SubEditJoinFailure::Overlap(values) if !values.is_empty()
    ));
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn composition_rejects_a_joined_payload_from_another_source() {
    let source = source();
    let alpha = query_patch(&source, "alpha", "SELECT 1");
    let other = {
        let mut edit = source.edit();
        edit.add_query(Query::new("foreign-base", "SELECT 9"))
            .unwrap();
        edit.commit().unwrap().into_package()
    };
    let foreign = query_patch(&other, "foreign", "SELECT 2");
    let lineage = alpha.prepare("alpha", limits()).unwrap().lineage().clone();
    let mut joined = JoinedEdits::new(lineage.clone(), limits());
    let forged = SubEdit::new(
        lineage,
        limits(),
        "forged",
        Vec::<String>::new(),
        vec!["foreign".to_owned()],
        foreign,
    )
    .unwrap();
    joined.join(forged).unwrap();
    assert!(matches!(
        Patch::compose(joined),
        Err(CoreError::PatchConflict)
    ));
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn three_way_plan_is_non_mutating_and_requires_explicit_resolution() {
    let source = source();
    let left_edit = query_patch(&source, "same", "SELECT 10")
        .prepare("left", limits())
        .unwrap();
    let right_edit = query_patch(&source, "same", "SELECT 20")
        .prepare("right", limits())
        .unwrap();
    let mut left = JoinedEdits::new(left_edit.lineage().clone(), limits());
    left.join(left_edit).unwrap();
    let mut right = JoinedEdits::new(right_edit.lineage().clone(), limits());
    right.join(right_edit).unwrap();

    let plan = MergePlan::new(left, right).unwrap();
    assert!(!plan.conflicts().is_empty());
    let mut unresolved = *plan.finish().unwrap_err();
    unresolved.resolve(MergeChoice::Right);
    let selected = unresolved.finish().unwrap();
    let merged = source.apply(&Patch::compose(selected).unwrap()).unwrap();
    assert_eq!(
        merged
            .into_package()
            .database()
            .catalog()
            .unwrap()
            .query("same")
            .unwrap()
            .unwrap()
            .command(),
        "SELECT 20"
    );
    assert!(source.database().catalog().unwrap().queries().is_empty());
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn three_way_conflicts_cover_schema_connection_component_and_extension_owners() {
    let source = source();
    let table_patch = |column: &str| {
        let mut edit = source.edit();
        edit.add_table(
            Table::new("same-table", TableKind::Definition).with_column(Column::new(column)),
        )
        .unwrap();
        edit.commit().unwrap().patch().clone()
    };
    assert!(conflicting(&table_patch("left"), &table_patch("right")));

    let connection_patch = |target: &str| {
        let mut edit = source.edit();
        edit.set_connection(Some(Connection::Resource(target.to_string())))
            .unwrap();
        edit.commit().unwrap().patch().clone()
    };
    assert!(conflicting(
        &connection_patch("sdbc:inert:left"),
        &connection_patch("sdbc:inert:right")
    ));

    let component_patch = |title: &str| {
        let mut edit = source.edit();
        edit.add_component(Component::new(ComponentKind::Form, "same-form").with_title(title))
            .unwrap();
        edit.commit().unwrap().patch().clone()
    };
    assert!(conflicting(
        &component_patch("Left"),
        &component_patch("Right")
    ));

    let extension_patch = |value: &str| {
        let mut edit = source.edit();
        edit.add_producer_extension(&format!(
            r#"<x:same xmlns:x="urn:example:conflict" x:value="{value}"/>"#
        ))
        .unwrap();
        edit.commit().unwrap().patch().clone()
    };
    assert!(conflicting(
        &extension_patch("left"),
        &extension_patch("right")
    ));
    assert!(source.database().catalog().unwrap().tables().is_empty());
}

#[test]
#[expect(
    clippy::shadow_unrelated,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn cascade_disposition_removes_modeled_relation_and_index_dependencies() {
    let source = source();
    let mut create = source.edit();
    create
        .add_table(Table::new("parent", TableKind::Definition).with_column(Column::new("id")))
        .unwrap();
    create
        .add_table(
            Table::new("child", TableKind::Definition)
                .with_column(Column::new("parent_id"))
                .with_key(
                    Key::new("child_parent", KeyKind::Foreign)
                        .with_referenced_table("parent")
                        .with_column(KeyColumn::new("parent_id").with_related_column("id")),
                )
                .with_index(
                    Index::new("child_parent_idx").with_column(IndexColumn::new("parent_id")),
                ),
        )
        .unwrap();
    let database = create.commit().unwrap().into_package();

    assert!(database.edit().remove_table("parent").is_err());
    let mut cascade = database.edit();
    cascade
        .remove_table_with("parent", DependencyDisposition::Cascade)
        .unwrap();
    let removed = cascade.commit().unwrap().into_package();
    let removed_catalog = removed.database().catalog().unwrap();
    let child = removed_catalog.table("child").unwrap().unwrap();
    assert!(child.keys().is_empty());

    let mut remove_column = removed.edit();
    assert!(remove_column.remove_column("child", "parent_id").is_err());
    remove_column
        .remove_column_with("child", "parent_id", DependencyDisposition::Cascade)
        .unwrap();
    let removed = remove_column.commit().unwrap().into_package();
    let catalog = removed.database().catalog().unwrap();
    let child = catalog.table("child").unwrap().unwrap();
    assert!(child.columns().is_empty());
    assert!(child.indices().is_empty());
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn every_authored_fragment_family_rejects_invalid_raw_scalar_or_markup() {
    let source = source();
    assert!(
        source
            .edit()
            .add_table(Table::new("bad\0table", TableKind::Definition))
            .is_err()
    );
    assert!(
        source
            .edit()
            .add_query(Query::new("q", "SELECT \u{1}"))
            .is_err()
    );
    assert!(
        source
            .edit()
            .set_connection(Some(Connection::Server {
                host: "bad\0host".to_string(),
                database: "db".to_string(),
            }))
            .is_err()
    );
    assert!(
        source
            .edit()
            .add_component(Component::new(ComponentKind::Form, "bad\0form"))
            .is_err()
    );
    assert!(source.edit().add_producer_extension("<lo:broken>").is_err());

    let mut create = source.edit();
    create
        .add_table(Table::new("schema", TableKind::Definition).with_column(Column::new("id")))
        .unwrap();
    let database = create.commit().unwrap().into_package();
    assert!(
        database
            .edit()
            .add_column("schema", Column::new("bad\0column"))
            .is_err()
    );
    assert!(
        database
            .edit()
            .add_key(
                "schema",
                Key::new("bad-key", KeyKind::Primary).with_column(KeyColumn::new("bad\0column")),
            )
            .is_err()
    );
    assert!(
        database
            .edit()
            .add_index(
                "schema",
                Index::new("bad-index").with_column(IndexColumn::new("bad\0column")),
            )
            .is_err()
    );
    assert_eq!(database.database().catalog().unwrap().tables().len(), 1);
}

#[test]
#[expect(
    clippy::shadow_unrelated,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn signed_real_odb_is_inventoried_and_changed_publication_is_refused() {
    let database = Package::from_bytes(include_bytes!(
        "../../../test-data/libreoffice-core/xmlsecurity/qa/unit/signing/data/odb_signed_macros.odb"
    ))
    .unwrap();
    assert!(database.database().protection_status().unwrap().is_signed());
    assert!(!database.database().digital_signatures().unwrap().is_empty());
    let unchanged = database.edit().commit().unwrap();
    assert!(!unchanged.diagnostics().changed());
    assert_eq!(unchanged.package().as_bytes(), database.as_bytes());

    let mut changed = database.edit();
    changed.add_query(Query::new("inert", "SELECT 1")).unwrap();
    assert!(changed.commit().is_err());

    let policy = EditPolicy::default().with_signature(SignaturePolicy::RemoveInvalidated);
    let mut changed = database.edit_with_policy(policy);
    changed
        .add_query(Query::new("inert-after-signature", "SELECT 2"))
        .unwrap();
    let committed = changed.commit().unwrap();
    let transition = committed.diagnostics().protection_transition().unwrap();
    assert!(transition.before().is_signed());
    assert!(!transition.after().is_signed());
    assert!(transition.signature_was_removed());
    assert!(
        Package::from_bytes(committed.package().as_bytes())
            .unwrap()
            .database()
            .catalog()
            .unwrap()
            .query("inert-after-signature")
            .unwrap()
            .is_some()
    );
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
#[cfg(feature = "encryption")]
fn encrypted_package_open_and_edit_lifecycle_is_explicit_and_fail_closed() {
    use litchi_odf_common::core::{PackageWriter, Profile};

    let mut writer = PackageWriter::new(litchi_odf_common::core::StreamingArchiveLimits::default());
    writer
        .set_mimetype(litchi_odf_common::constants::ODF_DATABASE)
        .unwrap();
    writer
        .set_encryption("correct horse", Profile::compatible())
        .unwrap();
    writer
        .add_file_with_media_type("content.xml", SOURCE.as_bytes(), "text/xml")
        .unwrap();
    let encrypted = writer.finish().unwrap();
    assert!(Package::from_bytes(&encrypted).is_err());
    assert!(Package::from_bytes_with_password(&encrypted, "wrong battery").is_err());
    let database = Package::from_bytes_with_password(&encrypted, "correct horse").unwrap();
    assert!(
        database
            .database()
            .protection_status()
            .unwrap()
            .is_encrypted()
    );

    let unchanged = database.edit().commit().unwrap();
    let transition = unchanged.diagnostics().protection_transition().unwrap();
    assert!(transition.before().is_encrypted());
    assert!(transition.after().is_encrypted());
    assert_eq!(unchanged.package().as_bytes(), database.as_bytes());

    let mut changed = database.edit();
    changed
        .add_query(Query::new("encrypted-inert", "SELECT 1"))
        .unwrap();
    assert!(changed.commit().is_err());
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn compact_inert_producer_extension_full_crud_is_durable() {
    const NAMESPACE: &str = "urn:example:producer-extension";
    let source = source();
    let mut create = source.edit();
    create
        .add_producer_extension(
            r#"<x:settings xmlns:x="urn:example:producer-extension" x:value="one"/>"#,
        )
        .unwrap();
    assert!(
        create
            .add_producer_extension(
                r#"<x:settings xmlns:x="urn:example:producer-extension" x:value="duplicate"/>"#,
            )
            .is_err()
    );
    let created = create.commit().unwrap().into_package();

    let mut replace = created.edit();
    replace
        .replace_producer_extension(
            NAMESPACE,
            "settings",
            r#"<p:settings xmlns:p="urn:example:producer-extension" p:value="two"/>"#,
        )
        .unwrap();
    assert!(
        replace
            .replace_producer_extension(
                NAMESPACE,
                "settings",
                r#"<p:different xmlns:p="urn:example:producer-extension"/>"#,
            )
            .is_err()
    );
    let replacement = replace.commit().unwrap();
    let durable = replacement.patch().durable().unwrap();
    let replaced = durable.apply(&created).unwrap();
    assert!(
        replaced.database().producer_extensions().unwrap()[0]
            .xml()
            .contains("value=\"two\"")
    );
    assert_eq!(
        durable.inverse().apply(&replaced).unwrap().as_bytes(),
        created.as_bytes()
    );

    let mut remove = replaced.edit();
    remove
        .remove_producer_extension(NAMESPACE, "settings")
        .unwrap();
    let removed = remove.commit().unwrap().into_package();
    assert!(removed.database().producer_extensions().unwrap().is_empty());
}

#[test]
#[expect(
    clippy::shadow_unrelated,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn bounded_transfer_copies_only_inert_semantic_declarations() {
    let donor = source();
    let mut author = donor.edit();
    author
        .add_table(Table::new("transferred", TableKind::Definition).with_column(Column::new("id")))
        .unwrap();
    author
        .add_table(
            Table::new("presented", TableKind::Representation)
                .with_filter_statement("id > 0")
                .with_order_statement("id ASC"),
        )
        .unwrap();
    author
        .add_query(
            Query::new(
                "transferred-query",
                "SELECT t.id FROM transferred t LEFT OUTER JOIN public.related r ON r.id=t.id WHERE t.id=:id AND r.flag=? AND ':ignored'='?'",
            )
                .with_column(Column::new("id"))
                .with_filter_statement("id > 0")
                .with_order_statement("id ASC")
                .with_update_target(
                    QueryUpdateTarget::new("transferred")
                        .with_schema_name("public")
                        .with_catalog_name("main"),
                ),
        )
        .unwrap();
    author
        .add_component(Component::new(ComponentKind::Report, "transferred-report"))
        .unwrap();
    let donor = author.commit().unwrap().into_package();

    let destination = source();
    let mut transfer = destination.edit();
    transfer
        .transfer_table_from(donor.database(), "transferred")
        .unwrap();
    transfer
        .transfer_table_from(donor.database(), "presented")
        .unwrap();
    transfer
        .transfer_query_from(donor.database(), "transferred-query")
        .unwrap();
    transfer
        .transfer_component_from(
            donor.database(),
            ComponentKind::Report,
            "transferred-report",
        )
        .unwrap();
    let received = transfer.commit().unwrap().into_package();
    let catalog = received.database().catalog().unwrap();
    assert!(catalog.table("transferred").unwrap().is_some());
    let presented = catalog.table("presented").unwrap().unwrap();
    assert_eq!(presented.filter_statement(), Some("id > 0"));
    assert_eq!(presented.order_statement(), Some("id ASC"));
    assert!(catalog.query("transferred-query").unwrap().is_some());
    let query = catalog.query("transferred-query").unwrap().unwrap();
    assert_eq!(query.columns().len(), 1);
    assert_eq!(query.filter_statement(), Some("id > 0"));
    assert_eq!(query.order_statement(), Some("id ASC"));
    let update_target = query.update_target().unwrap();
    assert_eq!(update_target.name(), "transferred");
    assert_eq!(update_target.schema_name(), Some("public"));
    assert_eq!(update_target.catalog_name(), Some("main"));
    let command = query.command_inventory().unwrap();
    assert_eq!(command.parameters().len(), 2);
    assert_eq!(command.parameters()[0].kind(), QueryParameterKind::Named);
    assert_eq!(command.parameters()[0].name(), Some("id"));
    assert_eq!(
        command.parameters()[1].kind(),
        QueryParameterKind::Positional
    );
    assert_eq!(command.joins().len(), 1);
    assert_eq!(command.joins()[0].kind(), QueryJoinKind::Left);
    assert_eq!(command.joins()[0].relation(), "public.related");
    assert!(catalog.components().iter().any(|component| {
        component.kind() == ComponentKind::Report && component.name() == Some("transferred-report")
    }));
}

#[test]
#[expect(clippy::unwrap_used, reason = "fixed inert SQL inventory fixture")]
fn query_command_inventory_is_bounded_lexical_metadata_only() {
    let query = Query::new(
        "inventory",
        "SELECT * FROM base \
         INNER JOIN one ON true \
         LEFT JOIN two ON true \
         RIGHT OUTER JOIN three ON true \
         FULL JOIN four ON true \
         CROSS JOIN [five table] \
         NATURAL JOIN \"public\".six \
         WHERE base.id=:named AND one.id=? AND base.kind::text=':ignored ? JOIN nope' \
         -- :commented ? LEFT JOIN hidden\n\
         /* :blocked ? RIGHT JOIN hidden */",
    );
    let inventory = query.command_inventory().unwrap();
    assert_eq!(inventory.parameters().len(), 2);
    assert_eq!(inventory.parameters()[0].name(), Some("named"));
    assert_eq!(inventory.parameters()[0].ordinal(), 1);
    assert_eq!(inventory.parameters()[1].ordinal(), 2);
    assert_eq!(
        inventory
            .joins()
            .iter()
            .map(|join| (join.kind(), join.relation()))
            .collect::<Vec<_>>(),
        vec![
            (QueryJoinKind::Inner, "one"),
            (QueryJoinKind::Left, "two"),
            (QueryJoinKind::Right, "three"),
            (QueryJoinKind::Full, "four"),
            (QueryJoinKind::Cross, "five table"),
            (QueryJoinKind::Natural, "public.six"),
        ]
    );
    assert!(
        Query::new("invalid", "SELECT ':open")
            .command_inventory()
            .is_err()
    );
    assert!(
        Query::new("quoted-keyword", "SELECT \"JOIN\" FROM base")
            .command_inventory()
            .unwrap()
            .joins()
            .is_empty()
    );
    let semantics = query.command_semantics().unwrap();
    assert_eq!(semantics.statement_kind(), QueryStatementKind::Select);
    assert_eq!(
        semantics.dependency_support(),
        QueryDependencySupport::Complete
    );
    assert_eq!(
        semantics
            .relations()
            .iter()
            .map(|relation| (relation.role(), relation.name()))
            .collect::<Vec<_>>(),
        vec![
            (QueryRelationRole::Source, "base"),
            (QueryRelationRole::Join, "one"),
            (QueryRelationRole::Join, "two"),
            (QueryRelationRole::Join, "three"),
            (QueryRelationRole::Join, "four"),
            (QueryRelationRole::Join, "five table"),
            (QueryRelationRole::Join, "public.six"),
        ]
    );
    assert_eq!(
        Query::new("cte", "WITH c AS (SELECT * FROM base) SELECT * FROM c")
            .command_semantics()
            .unwrap()
            .dependency_support(),
        QueryDependencySupport::Unsupported(QueryDependencyReason::CommonTableExpression)
    );
}

#[test]
#[expect(clippy::unwrap_used, reason = "fixed dependency-closed SQL fixture")]
fn typed_query_transfer_closes_tables_and_refuses_incomplete_sql_shapes() {
    let donor_source = source();
    let mut author = donor_source.edit();
    author
        .add_table(
            Table::new("parent", TableKind::Definition)
                .with_column(Column::new("id"))
                .with_key(
                    Key::new("parent-primary", KeyKind::Primary).with_column(KeyColumn::new("id")),
                ),
        )
        .unwrap();
    author
        .add_table(
            Table::new("child", TableKind::Definition)
                .with_column(Column::new("parent_id"))
                .with_key(
                    Key::new("child-parent", KeyKind::Foreign)
                        .with_referenced_table("parent")
                        .with_column(KeyColumn::new("parent_id").with_related_column("id")),
                ),
        )
        .unwrap();
    author
        .add_query(Query::new(
            "closed-query",
            "SELECT DISTINCT child.parent_id FROM child JOIN parent ON parent.id=child.parent_id GROUP BY child.parent_id HAVING COUNT(*)>0 ORDER BY child.parent_id LIMIT 10",
        ))
        .unwrap();
    author
        .add_query(Query::new(
            "unsupported-query",
            "WITH selected AS (SELECT * FROM child) SELECT * FROM selected",
        ))
        .unwrap();
    let authored_donor = author.commit().unwrap().into_package();

    let destination = source();
    let mut refused = destination.edit();
    let before = refused.staged_content_xml().to_owned();
    assert!(
        refused
            .transfer_query_from_with(
                authored_donor.database(),
                "closed-query",
                DependencyDisposition::Refuse,
            )
            .is_err()
    );
    assert_eq!(refused.staged_content_xml(), before);
    assert!(refused.changes().is_empty());
    assert!(
        refused
            .transfer_query_from_with(
                authored_donor.database(),
                "unsupported-query",
                DependencyDisposition::Cascade,
            )
            .is_err()
    );

    let mut transfer = destination.edit();
    transfer
        .transfer_query_from_with(
            authored_donor.database(),
            "closed-query",
            DependencyDisposition::Cascade,
        )
        .unwrap();
    let commit = transfer.commit().unwrap();
    let catalog = commit.package().database().catalog().unwrap();
    assert!(catalog.table("parent").unwrap().is_some());
    assert!(catalog.table("child").unwrap().is_some());
    let query = catalog.query("closed-query").unwrap().unwrap();
    let semantics = query.command_semantics().unwrap();
    assert!(semantics.is_distinct());
    assert!(semantics.is_grouped());
    assert!(semantics.has_having());
    assert!(semantics.is_ordered());
    assert!(semantics.is_row_limited());
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .into_package()
            .as_bytes(),
        destination.as_bytes()
    );
    assert_eq!(
        commit
            .patch()
            .durable()
            .unwrap()
            .apply(&destination)
            .unwrap()
            .as_bytes(),
        commit.package().as_bytes()
    );
}

#[test]
fn authored_schema_refuses_ambiguous_constraint_and_index_shapes_atomically() {
    let database = source();
    let mut edit = database.edit();
    let duplicate_columns = Table::new("duplicate-columns", TableKind::Definition)
        .with_column(Column::new("id"))
        .with_column(Column::new("id"));
    assert!(edit.add_table(duplicate_columns).is_err());
    let multiple_primary = Table::new("multiple-primary", TableKind::Definition)
        .with_column(Column::new("id"))
        .with_key(Key::new("primary-one", KeyKind::Primary).with_column(KeyColumn::new("id")))
        .with_key(Key::new("primary-two", KeyKind::Primary).with_column(KeyColumn::new("id")));
    assert!(edit.add_table(multiple_primary).is_err());
    let duplicate_index_mapping = Table::new("duplicate-index", TableKind::Definition)
        .with_column(Column::new("id"))
        .with_index(
            Index::new("duplicate-index-columns")
                .with_column(IndexColumn::new("id"))
                .with_column(IndexColumn::new("id")),
        );
    assert!(edit.add_table(duplicate_index_mapping).is_err());
    assert!(edit.changes().is_empty());
    assert_eq!(edit.staged_content_xml(), database.database().content_xml());
}

#[test]
#[expect(
    clippy::shadow_reuse,
    clippy::shadow_unrelated,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn linked_component_transfer_remaps_exact_payload_and_remains_reversible() {
    use litchi_odf_common::{
        core::OwnedPackage,
        package::edit::{Addition, rebuild_package},
    };

    let donor = source();
    let mut author = donor.edit();
    author
        .add_component(
            Component::new(ComponentKind::Report, "payload-report").with_href("reports/source"),
        )
        .unwrap();
    author
        .add_component(
            Component::new(ComponentKind::Report, "payload-report-two")
                .with_href("reports/source-two"),
        )
        .unwrap();
    let donor = author.commit().unwrap().into_package();
    let owned = OwnedPackage::from_bytes(donor.as_bytes().to_vec()).unwrap();
    let payload = b"<?xml version=\"1.0\"?><report:document xmlns:report=\"urn:example:report\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\"><draw:image xlink:href=\"../../Shared/dependency.xml\"/></report:document>";
    let shared_dependency = b"<?xml version=\"1.0\"?><root xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\"><form:button/><draw:image xlink:href=\"../Pictures/shared.png\"/></root>";
    let shared_picture = b"inert-shared-picture";
    let donor = Package::from_bytes(
        &rebuild_package(
            &owned,
            donor.database().content_xml(),
            vec![
                Addition {
                    path: "reports/source/content.xml".to_string(),
                    bytes: payload.to_vec(),
                    media_type: "text/xml".to_string(),
                },
                Addition {
                    path: "reports/source-two/content.xml".to_string(),
                    bytes: payload.to_vec(),
                    media_type: "text/xml".to_string(),
                },
                Addition {
                    path: "Shared/dependency.xml".to_string(),
                    bytes: shared_dependency.to_vec(),
                    media_type: "text/xml".to_string(),
                },
                Addition {
                    path: "Pictures/shared.png".to_string(),
                    bytes: shared_picture.to_vec(),
                    media_type: "image/png".to_string(),
                },
            ],
            vec![
                (
                    "reports/source/".to_string(),
                    "application/vnd.sun.xml.report".to_string(),
                ),
                (
                    "reports/source-two/".to_string(),
                    "application/vnd.sun.xml.report".to_string(),
                ),
                ("Shared/".to_string(), String::new()),
                ("Pictures/".to_string(), String::new()),
            ],
            Vec::<String>::new(),
            Vec::<String>::new(),
        )
        .unwrap(),
    )
    .unwrap();

    let destination = source();
    assert!(
        donor
            .database()
            .component_active_content(ComponentKind::Report, "payload-report")
            .unwrap()
            .is_empty()
    );
    let dependencies = donor
        .database()
        .component_dependencies(ComponentKind::Report, "payload-report")
        .unwrap();
    assert!(dependencies.active_content_count() > 0);
    assert_eq!(
        dependencies.transfer_support(),
        ComponentTransferSupport::Supported
    );
    assert!(dependencies.entries().iter().any(|entry| {
        entry.kind() == ComponentDependencyKind::PayloadFile
            && entry.path() == "reports/source/content.xml"
    }));
    assert!(dependencies.entries().iter().any(|entry| {
        entry.kind() == ComponentDependencyKind::LinkedFile
            && entry.path() == "Shared/dependency.xml"
    }));
    assert!(dependencies.entries().iter().any(|entry| {
        entry.kind() == ComponentDependencyKind::LinkedFile && entry.path() == "Pictures/shared.png"
    }));
    let mut refused = destination.edit();
    assert!(
        refused
            .transfer_component_from_to(
                donor.database(),
                ComponentKind::Report,
                "payload-report",
                "reports/refused",
            )
            .is_err()
    );
    let mut unsafe_relocation = destination.edit();
    assert!(
        unsafe_relocation
            .transfer_component_from_to_with(
                donor.database(),
                ComponentKind::Report,
                "payload-report",
                "nested/reports/imported",
                ActiveContentDisposition::CopyInert,
            )
            .is_err()
    );
    let mut transfer = destination.edit();
    transfer
        .transfer_component_from_to_with(
            donor.database(),
            ComponentKind::Report,
            "payload-report",
            "reports/imported",
            ActiveContentDisposition::CopyInert,
        )
        .unwrap();
    let commit = transfer.commit().unwrap();
    let received = commit.package();
    let catalog = received.database().catalog().unwrap();
    let component = catalog
        .components()
        .iter()
        .find(|component| component.name() == Some("payload-report"))
        .unwrap();
    assert_eq!(component.href(), Some("reports/imported"));
    let package = OwnedPackage::from_bytes(received.as_bytes().to_vec()).unwrap();
    assert_eq!(
        package.get_file("reports/imported/content.xml").unwrap(),
        payload
    );
    assert_eq!(
        package.get_file("Shared/dependency.xml").unwrap(),
        shared_dependency
    );
    assert_eq!(
        package.get_file("Pictures/shared.png").unwrap(),
        shared_picture
    );
    assert!(!package.has_file("reports/source/content.xml").unwrap());
    assert_eq!(
        received
            .apply(&commit.patch().inverse())
            .unwrap()
            .into_package()
            .as_bytes(),
        destination.as_bytes()
    );
    assert_eq!(
        commit
            .patch()
            .durable()
            .unwrap()
            .apply(&destination)
            .unwrap()
            .as_bytes(),
        received.as_bytes()
    );
    let durable_reopened = Package::from_bytes(
        &commit
            .patch()
            .durable()
            .unwrap()
            .apply(&destination)
            .unwrap()
            .to_bytes()
            .unwrap(),
    )
    .unwrap();
    let durable_package = OwnedPackage::from_bytes(durable_reopened.to_bytes().unwrap()).unwrap();
    assert_eq!(
        durable_package
            .get_file("reports/imported/content.xml")
            .unwrap(),
        payload
    );
    assert_eq!(
        durable_package.get_file("Pictures/shared.png").unwrap(),
        shared_picture
    );

    let mut second = destination.edit();
    second
        .transfer_component_from_to_with(
            donor.database(),
            ComponentKind::Report,
            "payload-report-two",
            "reports/imported-two",
            ActiveContentDisposition::CopyInert,
        )
        .unwrap();
    let second = second.commit().unwrap();
    let first = commit.patch().prepare("payload-one", limits()).unwrap();
    let second = second.patch().prepare("payload-two", limits()).unwrap();
    let mut joined = JoinedEdits::new(first.lineage().clone(), limits());
    joined.join(second).unwrap();
    joined.join(first).unwrap();
    let composed = destination.apply(&Patch::compose(joined).unwrap()).unwrap();
    let package = OwnedPackage::from_bytes(composed.into_package().as_bytes().to_vec()).unwrap();
    assert_eq!(
        package.get_file("reports/imported/content.xml").unwrap(),
        payload
    );
    assert_eq!(
        package
            .get_file("reports/imported-two/content.xml")
            .unwrap(),
        payload
    );
    assert_eq!(
        package.get_file("Pictures/shared.png").unwrap(),
        shared_picture
    );
}

#[test]
#[expect(
    clippy::unwrap_used,
    reason = "genuine LibreOffice Base report fixture"
)]
fn genuine_base_report_inventory_final_scopes_formatted_payload_transfer() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/reportdesign/qa/unit/data/roundTrip.odb");
    let donor = Package::open(path).unwrap();
    let dependencies = donor
        .database()
        .component_dependencies(ComponentKind::Report, "BasicFields")
        .unwrap();
    assert!(dependencies.entries().iter().any(|entry| {
        entry.kind() == ComponentDependencyKind::PayloadFile
            && entry.path() == "reports/Obj21/content.xml"
            && entry.byte_len().is_some_and(|length| length > 10_000)
    }));
    assert!(dependencies.entries().iter().any(|entry| {
        entry.kind() == ComponentDependencyKind::PayloadFile
            && entry.path() == "reports/Obj21/styles.xml"
    }));
    assert_eq!(
        dependencies.transfer_support(),
        ComponentTransferSupport::Refused(
            ComponentTransferRefusal::FormattedXmlRequiresSourceProvenance
        )
    );

    let destination = source();
    let mut edit = destination.edit();
    assert!(
        edit.transfer_component_from_to_with(
            donor.database(),
            ComponentKind::Report,
            "BasicFields",
            "reports/imported-genuine",
            ActiveContentDisposition::CopyInert,
        )
        .is_err()
    );
    assert!(edit.changes().is_empty());
    assert_eq!(
        edit.staged_content_xml(),
        destination.database().content_xml()
    );
}

#[test]
#[expect(
    clippy::shadow_reuse,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn active_content_inventory_is_inert_bounded_and_source_located() {
    const ACTIVE_SOURCE: &str = r#"<?xml version="1.0" encoding="UTF-8"?><o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:database:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:script:1.0"><o:body><o:database><d:data-source/><o:scripts><s:script/><s:event-listener/></o:scripts></o:database></o:body></o:document-content>"#;
    use litchi_odf_common::{
        core::OwnedPackage,
        package::edit::{Addition, rebuild_package},
    };

    let database = Builder::new().content_xml(ACTIVE_SOURCE).build().unwrap();
    let owned = OwnedPackage::from_bytes(database.as_bytes().to_vec()).unwrap();
    let database = Package::from_bytes(
        &rebuild_package(
            &owned,
            database.database().content_xml(),
            vec![Addition {
                path: "Basic/Standard/Module1.xml".to_string(),
                bytes: b"<module/>".to_vec(),
                media_type: "text/xml".to_string(),
            }],
            vec![("Basic/".to_string(), String::new())],
            Vec::<String>::new(),
            Vec::<String>::new(),
        )
        .unwrap(),
    )
    .unwrap();
    let inventory = database.database().active_content().unwrap();
    assert!(inventory.entries().iter().any(|entry| {
        entry.kind() == ActiveContentKind::BasicMacro
            && entry.package_path() == "Basic/Standard/Module1.xml"
    }));
    assert!(inventory.entries().iter().any(|entry| {
        entry.kind() == ActiveContentKind::Script && entry.declaration_name() == Some("script")
    }));
    assert!(inventory.entries().iter().any(|entry| {
        entry.kind() == ActiveContentKind::EventListener
            && entry.declaration_name() == Some("event-listener")
    }));

    let capabilities = database.database().protection_capabilities();
    assert_eq!(capabilities.can_verify_signatures(), cfg!(feature = "sign"));
    assert!(capabilities.can_remove_invalidated_signatures());
    assert!(!capabilities.can_re_sign());
    assert!(!capabilities.can_re_encrypt());
    assert_eq!(
        database
            .database()
            .protection_support(ProtectionOperation::VerifySignatures),
        if cfg!(feature = "sign") {
            ProtectionSupport::Supported
        } else {
            ProtectionSupport::Unsupported
        }
    );
    assert_eq!(
        database
            .database()
            .protection_support(ProtectionOperation::ReSign),
        ProtectionSupport::Unsupported
    );
    assert_eq!(
        database
            .database()
            .protection_decision(ProtectionOperation::ReSign),
        ProtectionDecision::Refused(ProtectionRefusal::ReSigningUnavailable)
    );
    assert_eq!(
        database
            .database()
            .protection_decision(ProtectionOperation::ReEncrypt),
        ProtectionDecision::Refused(ProtectionRefusal::ReEncryptionUnavailable)
    );
    assert!(
        database
            .database()
            .require_protection_operation(ProtectionOperation::ReSign)
            .is_err()
    );
    assert!(
        database
            .database()
            .require_protection_operation(ProtectionOperation::ReEncrypt)
            .is_err()
    );
}

#[test]
#[expect(
    clippy::shadow_unrelated,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn durable_history_and_join_span_the_inert_database_root() {
    let source = source();
    let mut edit = source.edit();
    edit.set_connection(Some(Connection::Resource(
        "sdbc:embedded:firebird".to_string(),
    )))
    .unwrap();
    edit.add_table(
        Table::new("people", TableKind::Definition)
            .with_column(Column::new("id"))
            .with_key(
                Key::new("people-primary", KeyKind::Primary).with_column(KeyColumn::new("id")),
            )
            .with_index(Index::new("people-id").with_column(IndexColumn::new("id"))),
    )
    .unwrap();
    edit.add_query(Query::new("people-query", "SELECT id FROM people"))
        .unwrap();
    edit.add_component(
        Component::new(ComponentKind::Form, "people-form")
            .with_href("Forms/people")
            .with_title("People"),
    )
    .unwrap();
    edit.add_component(
        Component::new(ComponentKind::Report, "people-report").with_href("Reports/people"),
    )
    .unwrap();
    edit.add_producer_extension(
        r#"<lo:settings xmlns:lo="urn:example:litchi:odb"><lo:mode lo:value="inert"/></lo:settings>"#,
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let kinds = commit
        .patch()
        .changes()
        .iter()
        .map(litchi_odb::Change::kind)
        .collect::<Vec<_>>();
    for expected in [
        ChangeKind::Connection,
        ChangeKind::Table,
        ChangeKind::Query,
        ChangeKind::Component,
        ChangeKind::ProducerExtension,
    ] {
        assert!(kinds.contains(&expected));
    }
    let durable = commit.patch().durable().unwrap();
    let applied = durable.apply(&source).unwrap();
    assert_eq!(applied.as_bytes(), commit.package().as_bytes());
    assert_eq!(
        durable.inverse().apply(&applied).unwrap().as_bytes(),
        source.as_bytes()
    );

    let mut history = History::new(source.clone(), HistoryLimits::new(2, 64 * 1024 * 1024));
    history
        .record(applied.clone(), applied.as_bytes().len() as u64)
        .unwrap();
    assert!(history.undo());
    assert_eq!(history.current().as_bytes(), source.as_bytes());
    assert!(history.redo());
    assert_eq!(history.current().as_bytes(), applied.as_bytes());

    let independent = [
        {
            let mut edit = source.edit();
            edit.add_table(Table::new("joined-table", TableKind::Definition))
                .unwrap();
            edit.commit().unwrap().patch().clone()
        },
        query_patch(&source, "joined-query", "SELECT 7"),
        {
            let mut edit = source.edit();
            edit.set_connection(Some(Connection::File("file:///tmp/inert".to_string())))
                .unwrap();
            edit.commit().unwrap().patch().clone()
        },
        {
            let mut edit = source.edit();
            edit.add_component(Component::new(ComponentKind::Form, "joined-form"))
                .unwrap();
            edit.commit().unwrap().patch().clone()
        },
        {
            let mut edit = source.edit();
            edit.add_producer_extension(r#"<x:joined xmlns:x="urn:example:joined"/>"#)
                .unwrap();
            edit.commit().unwrap().patch().clone()
        },
    ];
    let mut joined = JoinedEdits::new(
        independent[0]
            .prepare("00-table", limits())
            .unwrap()
            .lineage()
            .clone(),
        limits(),
    );
    for (index, patch) in independent.iter().enumerate().rev() {
        joined
            .join(patch.prepare(format!("{index:02}"), limits()).unwrap())
            .unwrap();
    }
    let joined_database = source
        .apply(&Patch::compose(joined).unwrap())
        .unwrap()
        .into_package();
    let catalog = joined_database.database().catalog().unwrap();
    assert!(catalog.table("joined-table").unwrap().is_some());
    assert!(catalog.query("joined-query").unwrap().is_some());
    assert!(catalog.connection().is_some());
    assert!(
        catalog
            .components()
            .iter()
            .any(|component| component.name() == Some("joined-form"))
    );
    assert_eq!(
        joined_database
            .database()
            .producer_extensions()
            .unwrap()
            .len(),
        1
    );
}

#[test]
#[expect(
    clippy::shadow_reuse,
    clippy::shadow_unrelated,
    clippy::unwrap_used,
    reason = "unexpected fixture failure"
)]
fn dependency_closed_transfer_spans_schema_resources_and_components() {
    let donor = source();
    let mut edit = donor.edit();
    edit.add_table(
        Table::new("parent", TableKind::Definition)
            .with_column(Column::new("id").with_default_value("0"))
            .with_key(
                Key::new("parent-primary", KeyKind::Primary).with_column(KeyColumn::new("id")),
            ),
    )
    .unwrap();
    edit.add_table(
        Table::new("child", TableKind::Definition)
            .with_column(Column::new("parent_id"))
            .with_key(
                Key::new("child-parent", KeyKind::Foreign)
                    .with_referenced_table("parent")
                    .with_update_rule(Some(litchi_odb::ReferentialAction::Cascade))
                    .with_delete_rule(Some(litchi_odb::ReferentialAction::Restrict))
                    .with_column(KeyColumn::new("parent_id").with_related_column("id")),
            )
            .with_index(
                Index::new("child-parent-index")
                    .with_unique(Some(true))
                    .with_clustered(Some(false))
                    .with_column(IndexColumn::new("parent_id").with_ascending(Some(false))),
            ),
    )
    .unwrap();
    edit.set_connection(Some(Connection::Resource(
        "sdbc:firebird:inert".to_string(),
    )))
    .unwrap();
    edit.add_query(Query::new("child-query", "SELECT parent_id FROM child"))
        .unwrap();
    edit.add_component(Component::new(ComponentKind::Form, "child-form"))
        .unwrap();
    edit.add_component(Component::new(ComponentKind::Report, "child-report"))
        .unwrap();
    edit.add_producer_extension(r#"<x:resource xmlns:x="urn:example:transfer" x:id="one"/>"#)
        .unwrap();
    let donor = edit.commit().unwrap().into_package();

    let destination = source();
    let mut seed = destination.edit();
    seed.add_table(Table::new("child", TableKind::Definition))
        .unwrap();
    let destination = seed.commit().unwrap().into_package();
    let mut transfer = destination.edit();
    let before_refusal = transfer.staged_content_xml().to_owned();
    assert!(
        transfer
            .transfer_key_from(
                donor.database(),
                "child",
                "child-parent",
                DependencyDisposition::Refuse
            )
            .is_err()
    );
    assert_eq!(transfer.staged_content_xml(), before_refusal);
    assert!(transfer.changes().is_empty());
    transfer
        .transfer_column_from(donor.database(), "child", "parent_id")
        .unwrap();
    transfer
        .transfer_key_from(
            donor.database(),
            "child",
            "child-parent",
            DependencyDisposition::Cascade,
        )
        .unwrap();
    transfer
        .transfer_index_from(
            donor.database(),
            "child",
            "child-parent-index",
            DependencyDisposition::Refuse,
        )
        .unwrap();
    transfer.transfer_connection_from(donor.database()).unwrap();
    transfer
        .transfer_query_from(donor.database(), "child-query")
        .unwrap();
    transfer
        .transfer_component_from(donor.database(), ComponentKind::Form, "child-form")
        .unwrap();
    transfer
        .transfer_component_from(donor.database(), ComponentKind::Report, "child-report")
        .unwrap();
    transfer
        .transfer_producer_extension_from(donor.database(), "urn:example:transfer", "resource")
        .unwrap();
    let received = transfer.commit().unwrap().into_package();
    let catalog = received.database().catalog().unwrap();
    assert!(catalog.table("parent").unwrap().is_some());
    let child = catalog.table("child").unwrap().unwrap();
    assert_eq!(child.columns().len(), 1);
    assert_eq!(child.keys().len(), 1);
    assert_eq!(child.indices().len(), 1);
    assert_eq!(child.foreign_keys().count(), 1);
    assert_eq!(
        child.key("child-parent").unwrap().delete_rule(),
        Some(litchi_odb::ReferentialAction::Restrict)
    );
    assert_eq!(
        child.key("child-parent").unwrap().update_rule(),
        Some(litchi_odb::ReferentialAction::Cascade)
    );
    assert_eq!(
        child.index("child-parent-index").unwrap().unique(),
        Some(true)
    );
    assert_eq!(
        child.index("child-parent-index").unwrap().clustered(),
        Some(false)
    );
    assert_eq!(
        child.index("child-parent-index").unwrap().columns()[0].ascending(),
        Some(false)
    );
    assert_eq!(catalog.outgoing_relations("child").count(), 1);
    assert_eq!(catalog.incoming_relations("parent").count(), 1);
    assert_eq!(
        catalog.relation_resolution(&catalog.relations()[0]),
        RelationResolution::Resolved
    );
    assert_eq!(
        catalog
            .table("parent")
            .unwrap()
            .unwrap()
            .column("id")
            .unwrap()
            .default_value(),
        Some("0")
    );
    assert_eq!(
        catalog
            .table("parent")
            .unwrap()
            .unwrap()
            .primary_key()
            .and_then(Key::name),
        Some("parent-primary")
    );
    assert!(matches!(
        catalog.connection(),
        Some(Connection::Resource(_))
    ));
    assert_eq!(catalog.components().len(), 2);
    assert_eq!(received.database().producer_extensions().unwrap().len(), 1);

    let empty = source();
    let mut closed = empty.edit();
    closed
        .transfer_table_from_with(donor.database(), "child", DependencyDisposition::Cascade)
        .unwrap();
    let closed = closed.commit().unwrap().into_package();
    assert!(
        closed
            .database()
            .catalog()
            .unwrap()
            .table("parent")
            .unwrap()
            .is_some()
    );
    assert!(
        closed
            .database()
            .catalog()
            .unwrap()
            .table("child")
            .unwrap()
            .is_some()
    );
}

#[test]
#[expect(clippy::unwrap_used, reason = "unexpected fixture failure")]
fn multiple_genuine_libreoffice_base_packages_survive_changed_full_reopen() {
    use litchi_odf_common::core::OwnedPackage;

    let fixtures = [
        "../../test-data/libreoffice-core/extras/source/database/biblio.odb",
        "../../test-data/libreoffice-core/dbaccess/qa/unit/data/tdf132924.odb",
        "../../test-data/libreoffice-core/reportdesign/qa/unit/data/roundTrip.odb",
    ];
    for (index, relative) in fixtures.into_iter().enumerate() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(relative);
        let database = Package::open(path).unwrap();
        let original_package = OwnedPackage::from_bytes(database.as_bytes().to_vec()).unwrap();
        let query_name = format!("__litchi_inert_reopen_{index}");
        let mut edit = database.edit();
        edit.add_query(
            Query::new(&query_name, format!("SELECT {}", index + 1))
                .with_column(Column::new("value")),
        )
        .unwrap();
        let committed = edit.commit().unwrap();
        let reopened = Package::from_bytes(committed.package().as_bytes()).unwrap();
        let reopened_package = OwnedPackage::from_bytes(reopened.as_bytes().to_vec()).unwrap();
        let catalog = reopened.database().catalog().unwrap();
        let query = catalog.query(&query_name).unwrap().unwrap();
        assert_eq!(query.columns().len(), 1);
        assert!(reopened.as_bytes().len() <= 256 * 1024 * 1024);
        for member in original_package.files().unwrap() {
            if matches!(
                member.as_str(),
                "mimetype" | "content.xml" | "META-INF/manifest.xml"
            ) || member.ends_with('/')
            {
                continue;
            }
            assert_eq!(
                reopened_package.get_file(&member).unwrap(),
                original_package.get_file(&member).unwrap(),
                "genuine Base resource changed: {member}"
            );
        }
        let durable = committed.patch().durable().unwrap();
        let replayed = durable.apply(&database).unwrap();
        assert_eq!(replayed.as_bytes(), reopened.as_bytes());
        assert_eq!(
            durable.inverse().apply(&replayed).unwrap().as_bytes(),
            database.as_bytes()
        );
        let mut history = History::new(database.clone(), HistoryLimits::new(2, 32 * 1024 * 1024));
        history
            .record(replayed.clone(), replayed.as_bytes().len() as u64)
            .unwrap();
        assert!(history.undo());
        assert_eq!(history.current().as_bytes(), database.as_bytes());
        assert!(history.redo());
        assert_eq!(history.current().as_bytes(), replayed.as_bytes());

        if index == 0 {
            let second_patch = query_patch(&database, "__litchi_joined_genuine", "SELECT 99");
            let first = committed
                .patch()
                .prepare("genuine-first", limits())
                .unwrap();
            let second_prepared = second_patch.prepare("genuine-second", limits()).unwrap();
            let mut joined = JoinedEdits::new(first.lineage().clone(), limits());
            joined.join(second_prepared).unwrap();
            joined.join(first).unwrap();
            let composed_snapshot = database.apply(&Patch::compose(joined).unwrap()).unwrap();
            let composed_database =
                Package::from_bytes(composed_snapshot.into_package().as_bytes()).unwrap();
            let composed_catalog = composed_database.database().catalog().unwrap();
            assert!(composed_catalog.query(&query_name).unwrap().is_some());
            assert!(
                composed_catalog
                    .query("__litchi_joined_genuine")
                    .unwrap()
                    .is_some()
            );
            let composed_package =
                OwnedPackage::from_bytes(composed_database.to_bytes().unwrap()).unwrap();
            for member in original_package.files().unwrap() {
                if matches!(
                    member.as_str(),
                    "mimetype" | "content.xml" | "META-INF/manifest.xml"
                ) || member.ends_with('/')
                {
                    continue;
                }
                assert_eq!(
                    composed_package.get_file(&member).unwrap(),
                    original_package.get_file(&member).unwrap()
                );
            }
        }
    }
}
