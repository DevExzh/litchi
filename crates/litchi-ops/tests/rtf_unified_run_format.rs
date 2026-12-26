#![cfg(feature = "rtf")]

use litchi_core::Position;
use litchi_ops::error::Source;
use litchi_ops::query::Query;
use litchi_ops::transaction::{Error, LimitKind, SemanticLimits};
use litchi_ops::{BatchItem, BatchMode, Code, File, Props, open_bytes, props};
use litchi_rtf::edit::{RunFormatPatch, RunFormatUpdate};

const INPUT: &[u8] = br"{\rtf1\ansi{\fonttbl{\f0\fnil Example Sans;}}{\colortbl;\red255\green0\blue0;}{\info{\title Keep title}}{\header Keep header}\f0\cf1\qr\sb120 Plain{\i Italic}\b Bold\par\pard\qc Tail}";
fn file() -> File {
    open_bytes(INPUT).unwrap()
}
fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}
fn query(selector: &str) -> Query<'_> {
    Query::parse(selector)
        .unwrap()
        .with_scope(litchi_ops::path::Scope::Path(Box::new(
            litchi_ops::path::Path::parse("/body").unwrap(),
        )))
}
fn all_props() -> Props<'static> {
    props! {litchi_ops::Key::wire("bold")=>true,litchi_ops::Key::wire("italic")=>true,litchi_ops::Key::wire("underline")=>"double",litchi_ops::Key::wire("size")=>"14pt",litchi_ops::Key::wire("strike")=>true,litchi_ops::Key::wire("dstrike")=>true,litchi_ops::Key::wire("vanish")=>true,litchi_ops::Key::wire("caps")=>true,litchi_ops::Key::wire("smallcaps")=>true,litchi_ops::Key::wire("outline")=>true}.into_iter().collect()
}
fn native_delta() -> RunFormatPatch {
    RunFormatPatch::new()
        .with_bold(true)
        .with_italic(true)
        .with_underline(litchi_rtf::text::Underline::Double)
        .with_size(std::num::NonZeroU16::new(28).unwrap())
        .with_strike(true)
        .with_double_strike(true)
        .with_hidden(true)
        .with_all_caps(true)
        .with_small_caps(true)
        .with_outline(true)
}
fn item(
    path: &'static str,
    props: impl IntoIterator<Item = (litchi_ops::Key<'static>, litchi_ops::PropValue<'static>)>,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props.into_iter().collect());
    item
}

#[test]
fn compound_run_format_matches_native_and_preserves_unselected_content() {
    let source = file();
    let changed = source.set("/body/p[1]/r[2]", all_props()).unwrap();
    let native = litchi_rtf::Package::from_bytes(INPUT).unwrap();
    let mut edit = native.edit();
    edit.patch_body_run_formats(&[RunFormatUpdate::new(
        Position::new(0),
        Position::new(1),
        native_delta(),
    )])
    .unwrap();
    assert_eq!(
        changed.to_bytes().unwrap(),
        edit.commit().unwrap().package().to_bytes().unwrap()
    );
    let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
    for key in [
        "bold",
        "italic",
        "strike",
        "dstrike",
        "vanish",
        "caps",
        "smallcaps",
        "outline",
    ] {
        assert_eq!(property(&reopened, "/body/p[1]/r[2]", key), "true", "{key}");
    }
    assert_eq!(property(&reopened, "/body/p[1]/r[2]", "size"), "14pt");
    assert_eq!(
        property(&reopened, "/body/p[1]/r[2]", "underline"),
        "double"
    );
    for path in ["/body/p[1]/r[1]", "/body/p[1]/r[3]", "/body/p[2]/r[1]"] {
        for key in [
            "font",
            "color",
            "bold",
            "italic",
            "size",
            "underline",
            "strike",
            "dstrike",
            "vanish",
            "caps",
            "smallcaps",
            "outline",
        ] {
            assert_eq!(
                property(&reopened, path, key),
                property(&source, path, key),
                "{path} {key}"
            );
        }
    }
    assert_eq!(
        property(&reopened, "/body/p[1]/r[2]", "font"),
        "Example Sans"
    );
    assert_eq!(property(&reopened, "/body/p[1]/r[2]", "color"), "#FF0000");
    assert_eq!(property(&reopened, "/body/p[1]", "align"), "right");
    assert_eq!(property(&reopened, "/body/p[1]", "spaceBefore"), "6pt");
    let bytes = changed.to_bytes().unwrap();
    assert!(
        bytes
            .windows(b"Keep header".len())
            .any(|w| w == b"Keep header")
    );
    assert!(
        bytes
            .windows(b"Keep title".len())
            .any(|w| w == b"Keep title")
    );
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn query_fanout_uses_one_native_batch_and_history_has_exact_endpoints() {
    let source = file();
    let selector = query("r[italic=true], r[text=Tail]");
    let commit = source.edit(|edit| edit.set(selector, all_props())).unwrap();
    assert_eq!(commit.diagnostics().operations(), 1);
    let native = litchi_rtf::Package::from_bytes(INPUT).unwrap();
    let mut edit = native.edit();
    edit.patch_body_run_formats(&[
        RunFormatUpdate::new(Position::new(0), Position::new(1), native_delta()),
        RunFormatUpdate::new(Position::new(1), Position::new(0), native_delta()),
    ])
    .unwrap();
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        edit.commit().unwrap().package().to_bytes().unwrap()
    );
    assert_eq!(commit.file().query("r[outline=true]").unwrap().count(), 2);
    assert_eq!(
        commit.patch().apply(&source).unwrap().to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        INPUT
    );
    assert_eq!(
        commit.patch().apply(&file()).unwrap().to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
    let reopened = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&reopened)
            .unwrap()
            .to_bytes()
            .unwrap(),
        INPUT
    );
    assert!(matches!(
        commit.patch().apply(commit.file()).unwrap_err().leaf(),
        Source::Transaction(Error::PatchConflict)
    ));
}

#[test]
fn clearing_flags_preserves_runs_and_repeated_assignments_are_exact_noops() {
    let source = file().set("/body/p[1]/r[2]", all_props()).unwrap();
    let before = source.to_bytes().unwrap();
    let noop = source
        .edit(|edit| edit.set("/body/p[1]/r[2]", all_props()))
        .unwrap();
    assert!(!noop.diagnostics().changed());
    assert_eq!(noop.file().to_bytes().unwrap(), before);
    let cleared=source.set("/body/p[1]/r[2]",props! {litchi_ops::Key::wire("bold")=>false,litchi_ops::Key::wire("italic")=>false,litchi_ops::Key::wire("underline")=>"none",litchi_ops::Key::wire("strike")=>false,litchi_ops::Key::wire("dstrike")=>false,litchi_ops::Key::wire("vanish")=>false,litchi_ops::Key::wire("caps")=>false,litchi_ops::Key::wire("smallcaps")=>false,litchi_ops::Key::wire("outline")=>false}).unwrap();
    for key in [
        "bold",
        "italic",
        "strike",
        "dstrike",
        "vanish",
        "caps",
        "smallcaps",
        "outline",
    ] {
        assert_eq!(property(&cleared, "/body/p[1]/r[2]", key), "false", "{key}");
    }
    assert_eq!(property(&cleared, "/body/p[1]/r[2]", "size"), "14pt");
    assert_eq!(property(&cleared, "/body/p[1]/r[2]", "underline"), "none");
    assert_eq!(
        cleared
            .get("/body/p[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("PlainItalicBold")
    );
}

#[test]
fn every_underline_style_can_be_assigned_and_queried_without_collapsing() {
    for token in [
        "none",
        "single",
        "double",
        "dotted",
        "dashed",
        "dashDot",
        "dashDotDot",
        "words",
        "thick",
        "wave",
        "hairline",
        "thickDotted",
        "thickDashed",
        "thickDashDot",
        "thickDashDotDot",
        "thickLongDash",
        "longDash",
        "heavyWave",
        "doubleWave",
    ] {
        let source = open_bytes(br"{\rtf1\ansi Text}").unwrap();
        let changed = source
            .set(
                "/body/p[1]/r[1]",
                Props::new().with(litchi_ops::Key::wire("underline"), token),
            )
            .unwrap();
        let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
        assert_eq!(property(&reopened, "/body/p[1]/r[1]", "underline"), token);
        assert_eq!(
            reopened
                .query(format!("r[underline={token}]").as_str())
                .unwrap()
                .count(),
            1
        );
    }
}

#[test]
fn invalid_values_and_unsupported_run_properties_leave_source_unchanged() {
    let source = file();
    for props in [
        props! {litchi_ops::Key::wire("size")=>"0pt"},
        props! {litchi_ops::Key::wire("size")=>"12.25pt"},
        props! {litchi_ops::Key::wire("size")=>"-1pt"},
        props! {litchi_ops::Key::wire("size")=>"999999999pt"},
        props! {litchi_ops::Key::wire("bold")=>"perhaps"},
        props! {litchi_ops::Key::wire("underline")=>"invented"},
    ] {
        let key = props[0].0.as_str();
        let error = source.set("/body/p[1]/r[2]", props.clone()).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
        assert_eq!(error.format(), Some(litchi_core::FileFormat::Rtf));
    }
    let half_point = source
        .set(
            "/body/p[1]/r[2]",
            props! {litchi_ops::Key::wire("size")=>"12.5pt"},
        )
        .unwrap();
    assert_eq!(property(&half_point, "/body/p[1]/r[2]", "size"), "12.5pt");
    for props in [
        props! {litchi_ops::Key::wire("bold")=>true,litchi_ops::Key::wire("font")=>"bad;name"}
            .into_iter()
            .collect::<Props<'_>>(),
        props! {litchi_ops::Key::wire("font")=>"bad\nname"}
            .into_iter()
            .collect::<Props<'_>>(),
    ] {
        assert_eq!(
            source.set("/body/p[1]/r[2]", props).unwrap_err().code(),
            Code::UnsupportedCapability
        );
    }
    for (key, value) in [("font.eaTheme", "majorEastAsia"), ("align", "center")] {
        let error = source
            .set(
                "/body/p[1]/r[2]",
                props! {litchi_ops::Key::wire(key)=>value},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
    }
    assert!(
        source
            .set(query("p, r"), props! {litchi_ops::Key::wire("bold")=>true})
            .is_err()
    );
    assert_eq!(
        source
            .set(
                query("r[text=missing]"),
                props! {litchi_ops::Key::wire("bold")=>true}
            )
            .unwrap_err()
            .code(),
        Code::ZeroMatches
    );
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn fanout_limits_count_compound_run_updates_and_bound_publication() {
    let source = file();
    for (limits, kind) in [
        (
            SemanticLimits::builder()
                .max_expanded_targets(1)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::ExpandedTargets,
        ),
        (
            SemanticLimits::builder()
                .max_operations(1)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::Operations,
        ),
        (
            SemanticLimits::builder()
                .max_staged_bytes(1)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::StagedBytes,
        ),
        (
            SemanticLimits::builder()
                .max_snapshot_bytes(1)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::SnapshotBytes,
        ),
    ] {
        let err = source
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |edit| edit.set(query("r"), all_props()),
            )
            .unwrap_err();
        assert!(
            matches!(err.leaf(),Source::Transaction(Error::Limit{kind:actual,..}) if *actual==kind),
            "{err:?}"
        );
    }
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .unwrap()
        .build()
        .unwrap();
    let commit = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.set("/body/p[1]/r[2]", all_props()),
        )
        .unwrap();
    assert_eq!(property(commit.file(), "/body/p[1]/r[2]", "size"), "14pt");
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn atomic_and_best_effort_batches_and_sequential_queries_keep_their_contract() {
    let source = file();
    let command = || {
        item(
            "/body/p[1]/r[2]",
            props! {litchi_ops::Key::wire("bold")=>true},
        )
    };
    let invalid = || {
        item(
            "/body/p[1]/r[2]",
            props! {litchi_ops::Key::wire("size")=>"invalid"},
        )
    };
    assert_eq!(
        source
            .batch([command(), invalid()], BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(1)
    );
    let best = source
        .batch([command(), invalid()], BatchMode::BestEffort)
        .unwrap();
    assert_eq!(property(best.file(), "/body/p[1]/r[2]", "bold"), "true");
    let commit = source
        .edit(|edit| {
            edit.set(
                "/body/p[1]/r[2]",
                props! {litchi_ops::Key::wire("outline")=>true},
            )?;
            edit.set(
                query("r[outline=true]"),
                props! {litchi_ops::Key::wire("strike")=>true},
            )
        })
        .unwrap();
    assert_eq!(commit.file().query("r[strike=true]").unwrap().count(), 1);
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn protection_and_origin_are_preserved_for_run_format_publication() {
    let input = br"{\rtf1\ansi\readprot\enforceprot1 Text}";
    let protected = open_bytes(input.as_slice()).unwrap();
    assert_eq!(
        protected
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("bold")=>false}
            )
            .unwrap()
            .to_bytes()
            .unwrap(),
        input
    );
    assert_eq!(
        protected
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("bold")=>true}
            )
            .unwrap_err()
            .code(),
        Code::DocumentProtected
    );
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("runs.rtf");
    std::fs::write(&path, INPUT).unwrap();
    litchi_ops::open(&path)
        .unwrap()
        .set("/body/p[1]/r[2]", all_props())
        .unwrap()
        .save()
        .unwrap();
    assert_eq!(
        property(&litchi_ops::open(&path).unwrap(), "/body/p[1]/r[2]", "size"),
        "14pt"
    );
    assert_eq!(std::fs::read_dir(dir.path()).unwrap().count(), 1);
}

#[test]
fn unsupported_source_closures_are_typed_atomic_refusals() {
    {
        let input = br"{\rtf1\ansi First\line second}".as_slice();
        let source = open_bytes(input).unwrap();
        let err = source
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("bold")=>true},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert!(matches!(err.leaf(), Source::RtfEdit(_)));
        assert_eq!(source.to_bytes().unwrap(), input);
    }
}

#[test]
fn escaped_unicode_run_text_survives_compound_formatting() {
    let input = br"{\rtf1\ansi\uc1 Caf\u233?{\i \u38634? \\ \{\}} tail}";
    let source = open_bytes(input.as_slice()).unwrap();
    let before = source
        .get("/body/p[1]")
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned();
    let changed = source.set(query("r[italic=true]"), all_props()).unwrap();
    let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(
        reopened
            .get("/body/p[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some(before.as_str())
    );
    assert!(
        reopened
            .query("r[italic=true][bold=true][underline=double]")
            .unwrap()
            .count()
            > 0
    );
    assert_eq!(source.to_bytes().unwrap(), input);
}

#[test]
fn empty_assignments_and_retained_native_source_policy_remain_consistent() {
    let source =
        litchi_ops::open_bytes_with(INPUT, &litchi_ops::OpenOptions::new().retain_source(false))
            .unwrap();
    let noop = source
        .edit(|edit| edit.set("/body/p[1]/r[2]", Props::new()))
        .unwrap();
    assert!(!noop.diagnostics().changed());
    assert_eq!(noop.file().to_bytes().unwrap(), INPUT);
    let changed = source.set("/body/p[1]/r[2]", all_props()).unwrap();
    assert_eq!(property(&changed, "/body/p[1]/r[2]", "bold"), "true");
    let limits = litchi_rtf::SourceLimits::builder()
        .max_input_bytes(INPUT.len())
        .unwrap()
        .build()
        .unwrap();
    let bounded = litchi_ops::open_bytes_with(
        INPUT,
        &litchi_ops::OpenOptions::new()
            .rtf_options(litchi_rtf::OpenOptions::new().source_limits(limits)),
    )
    .unwrap();
    let err = bounded.set("/body/p[1]/r[2]", all_props()).unwrap_err();
    assert_eq!(err.code(), Code::LimitExceeded);
    assert!(matches!(err.leaf(), Source::RtfEdit(_)));
    assert_eq!(bounded.to_bytes().unwrap(), INPUT);
}

#[test]
fn changing_local_flags_preserves_other_native_character_facets() {
    let input=br"{\rtf1\ansi{\fonttbl{\f0\fnil Example Sans;}}{\colortbl;\red255\green0\blue0;}\f0\cf1\cb1\highlight1\ulc1\up6\expndtw24\charscalex150\kerning28 Text}";
    let source = open_bytes(input.as_slice()).unwrap();
    let before = litchi_rtf::Package::from_bytes(input).unwrap();
    let changed = source
        .set(
            "/body/p[1]/r[1]",
            props! {litchi_ops::Key::wire("bold")=>true,litchi_ops::Key::wire("italic")=>true},
        )
        .unwrap();
    let after = litchi_rtf::Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
    let old = before.body().runs().next().unwrap().format();
    let new = after.body().runs().next().unwrap().format();
    assert_eq!(new.baseline(), old.baseline());
    assert_eq!(new.expansion(), old.expansion());
    assert_eq!(
        new.horizontal_scale_percent(),
        old.horizontal_scale_percent()
    );
    assert_eq!(new.kerning_half_points(), old.kerning_half_points());
    assert_eq!(new.foreground(), old.foreground());
    assert_eq!(new.background(), old.background());
    assert_eq!(new.highlight(), old.highlight());
    assert_eq!(new.underline_paint(), old.underline_paint());
    assert!(new.bold() && new.italic());
    assert_eq!(source.to_bytes().unwrap(), input);
}

#[test]
fn unicode_fallback_widths_surrogates_and_control_symbols_keep_native_text() {
    for input in [
        br"{\rtf1\ansi\uc1 \u-10179?\u-8704? tail}".as_slice(),
        br"{\rtf1\ansi\uc2 \u233??tail}".as_slice(),
        br"{\rtf1\ansi\uc0 \u38634 tail}".as_slice(),
        br"{\rtf1\ansi a\emdash b\~c}".as_slice(),
        br"{\rtf1\ansi Caf\'e9 tail}".as_slice(),
    ] {
        let native = litchi_rtf::Package::from_bytes(input).unwrap();
        let source = open_bytes(input).unwrap();
        let changed = source
            .set(
                query("r"),
                props! {litchi_ops::Key::wire("bold")=>true,litchi_ops::Key::wire("italic")=>true},
            )
            .unwrap_or_else(|error| {
                panic!(
                    "input={} error={error} leaf={:?}",
                    String::from_utf8_lossy(input),
                    error.leaf()
                )
            });
        let reopened = litchi_rtf::Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.text(), native.text());
        assert!(
            reopened
                .body()
                .runs()
                .all(|run| run.format().bold() && run.format().italic())
        );
        assert_eq!(source.to_bytes().unwrap(), input);
    }
}

const RESOURCES: &[u8] = br"{\rtf1\ansi{\fonttbl{\f0\fnil Arial;}{\f9\froman Georgia;}}{\colortbl;\red255\green0\blue0;\red255\green255\blue0;}{\*\vendor Keep me}\f0\cf1 First\i Second\i0 Third}";

#[test]
fn resource_selections_scope_the_run_and_keep_the_original_tables() {
    use litchi_ops::Key;
    let source = open_bytes(RESOURCES).unwrap();
    let path = "/body/p[1]/r[2]";
    let values = props! {Key::wire("font") => "Georgia", Key::wire("color") => "auto", Key::wire("highlight") => "#FFFF00"};
    let commit = source.edit(|e| e.set(path, values.clone())).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let original = std::str::from_utf8(RESOURCES).unwrap();
    assert_eq!(
        bytes,
        original
            .replace("Second", r"{\f9 \cf0 \highlight2 Second}")
            .as_bytes()
    );
    let reopened = open_bytes(bytes.as_slice()).unwrap();
    assert_eq!(property(&reopened, path, "font"), "Georgia");
    assert_eq!(property(&reopened, path, "color"), "auto");
    assert_eq!(property(&reopened, path, "highlight"), "#FFFF00");
    assert_eq!(property(&reopened, "/body/p[1]/r[3]", "color"), "#FF0000");
    assert_eq!(
        reopened.set(path, values).unwrap().to_bytes().unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        RESOURCES
    );
    let changed = source
        .set(
            query("r[italic=false]"),
            props! {Key::wire("highlight")=>"#FF0000"},
        )
        .unwrap();
    assert_eq!(changed.query("r[highlight=#FF0000]").unwrap().count(), 2);
}

#[test]
fn inserted_and_replaced_text_can_select_existing_resources() {
    use litchi_ops::{Key, NewNode};
    let source = open_bytes(RESOURCES).unwrap();
    for (parent, kind, run) in [
        ("/body", "p", "/body/p[2]/r[1]"),
        ("/body/p[1]", "r", "/body/p[1]/r[4]"),
    ] {
        let added = source
            .add(
                parent,
                NewNode::wire(kind)
                    .prop(Key::wire("text"), "Added 水")
                    .prop(Key::wire("font"), "Georgia")
                    .prop(Key::wire("color"), "#FFFF00")
                    .prop(Key::wire("highlight"), "#FF0000"),
            )
            .unwrap();
        let reopened = open_bytes(added.file.to_bytes().unwrap()).unwrap();
        assert_eq!(property(&reopened, run, "font"), "Georgia");
        assert_eq!(property(&reopened, run, "color"), "#FFFF00");
        assert_eq!(property(&reopened, run, "highlight"), "#FF0000");
    }
    let path = "/body/p[1]/r[2]";
    let replaced = source.set(path, props! {Key::wire("text")=>"new", Key::wire("font")=>"Georgia", Key::wire("color")=>"#FFFF00"}).unwrap();
    assert_eq!(property(&replaced, path, "color"), "#FFFF00");
    assert_eq!(property(&replaced, path, "font"), "Georgia");
}

#[test]
fn equal_resource_values_keep_even_ambiguous_table_slots() {
    use litchi_ops::Key;
    let bytes=br"{\rtf1{\fonttbl{\f1 Arial;}{\f3 Arial;}{\f7 Other;}}{\colortbl;\red255;\red255;}\f3\cf2\highlight2 X\f7 Y}";
    let file = open_bytes(bytes).unwrap();
    let props = props! {Key::wire("font")=>"Arial",Key::wire("color")=>"#FF0000",Key::wire("highlight")=>"#FF0000"};
    let path = "/body/p[1]/r[1]";
    assert_eq!(
        file.set(path, props.clone()).unwrap().to_bytes().unwrap(),
        bytes
    );
    assert_eq!(
        file.set(query("r[text=X]"), props.clone())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert_eq!(
        file.edit(|e| e.set(path, props))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert!(
        file.set("/body/p[1]/r[2]", props! {Key::wire("font")=>"Arial"})
            .is_err()
    );
    let auto = br"{\rtf1 Plain}";
    assert_eq!(
        open_bytes(auto)
            .unwrap()
            .set(path, props! {Key::wire("color")=>"auto"})
            .unwrap()
            .to_bytes()
            .unwrap(),
        auto
    );
}

#[test]
fn equal_values_preserve_each_slot_across_a_selection_and_in_styles() {
    use litchi_ops::Key;
    let bytes=br"{\rtf1{\fonttbl{\f1 Arial;}{\f3 Arial;}}{\colortbl;\red255;\red255;}{\stylesheet{\s0\f3\cf2 Normal;}}\f3\cf2 X\f1\cf1 Y}";
    let file = open_bytes(bytes).unwrap();
    let props = props! {Key::wire("font")=>"Arial",Key::wire("color")=>"#FF0000"};
    assert_eq!(
        file.set(query("r"), props.clone())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert_eq!(
        file.set("/styles/Normal", props)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn table_additions_preserve_indices_unknown_groups_and_legacy_bytes() {
    use litchi_ops::Key;
    let path = "/body/p[1]/r[1]";
    let values = props! {Key::wire("font")=>"雪 {文} 🚀", Key::wire("color")=>"#123456", Key::wire("highlight")=>"#123456"};
    let original = b"{\\rtf1\\ansi\\ansicpg1252\\uc0\\deff0{\\*\\vendor keep \\{\\} \xe9}\\pard Caf\xe9{\\i fin}\\par}";
    let source = open_bytes(original).unwrap();
    let commit = source.edit(|edit| edit.set(path, values.clone())).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let raw = String::from_utf8_lossy(&bytes);
    assert!(raw.starts_with(r"{\rtf1\ansi\ansicpg1252\uc0\deff0{\fonttbl"));
    assert_eq!(raw.matches(r"\red18\green52\blue86;").count(), 1);
    let vendor = b"{\\*\\vendor keep \\{\\} \xe9}";
    assert!(bytes.windows(vendor.len()).any(|w| w == vendor));
    let file = open_bytes(&bytes[..]).unwrap();
    assert_eq!(property(&file, path, "font"), "雪 {文} 🚀");
    assert_eq!(property(&file, path, "highlight"), "#123456");
    assert_eq!(property(&file, "/body/p[1]/r[2]", "color"), "auto");
    assert_eq!(file.set(path, values).unwrap().to_bytes().unwrap(), bytes);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
}

#[test]
fn append_to_sparse_tables_and_reuse_across_operations() {
    use litchi_ops::{Key, NewNode};
    let source = br"{\rtf1{\fonttbl{\f9 Arial;}}{\colortbl\red12;}\f9\cf0 One{\i Two}\par}";
    let values = props! {Key::wire("font")=>"Aptos",Key::wire("color")=>"auto",Key::wire("highlight")=>"#000000"};
    let file = open_bytes(source)
        .unwrap()
        .set(query("r"), values.clone())
        .unwrap();
    let added = file
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "Added")
                .with_props(values)
                .unwrap(),
        )
        .unwrap();
    let raw = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
    assert!(raw.contains(r"{\f9 Arial;}{\f10\fnil\uc1 Aptos;}"));
    assert!(raw.contains(r"{\colortbl\red12;\uc1;\red0\green0\blue0;}"));
    assert_eq!(raw.matches("Aptos;").count(), 1);
    assert_eq!(added.file.query(query("r[font=Aptos]")).unwrap().count(), 3);
}

#[test]
fn character_colors_and_effects_are_scoped_and_reversible() {
    use litchi_ops::Key;
    let original = br"{\rtf1\ansi\pard Before{\i Target}After\par}";
    let file = open_bytes(original).unwrap();
    let path = "/body/p[1]/r[2]";
    let props = props! {
        Key::wire("underline")=>"single",Key::wire("underline.color")=>"#123456",
        Key::wire("fill")=>"#123456",Key::wire("shadow")=>true,Key::wire("rtl")=>true,
        Key::wire("noproof")=>true,Key::wire("emboss")=>true
    };
    let commit = file.edit(|e| e.set(path, props.clone())).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let reopened = open_bytes(&bytes[..]).unwrap();
    for key in ["shadow", "rtl", "noproof", "emboss"] {
        assert_eq!(property(&reopened, path, key), "true");
    }
    for key in ["underline.color", "fill"] {
        assert_eq!(property(&reopened, path, key), "#123456");
    }
    assert_eq!(property(&reopened, "/body/p[1]/r[3]", "shadow"), "false");
    assert_eq!(
        reopened.set(path, props).unwrap().to_bytes().unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
    let changed = reopened
        .set(
            path,
            props! {Key::wire("emboss")=>false,Key::wire("imprint")=>true},
        )
        .unwrap();
    assert_eq!(property(&changed, path, "imprint"), "true");
    for key in [
        "textOutline",
        "textFill",
        "w14shadow",
        "w14glow",
        "w14reflection",
        "font.csTheme",
    ] {
        let token = if key == "font.csTheme" {
            "majorBidi"
        } else {
            "unsupported"
        };
        let err = changed
            .set(path, props! {Key::wire(key)=>token})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn paragraph_pagination_indent_and_spacing_survive_reopen() {
    use litchi_ops::Key;
    let original = br"{\rtf1\ansi\pard One\par\pard Two\par}";
    let file = open_bytes(original).unwrap();
    let path = "/body/p[1]";
    let props = props! {Key::wire("widowControl")=>true,Key::wire("outlineLvl")=>2_i64,
    Key::wire("spaceBeforeAuto")=>true,Key::wire("spaceAfterAuto")=>true,
    Key::wire("contextualSpacing")=>true,Key::wire("hangingIndent")=>"12pt"};
    let commit = file.edit(|e| e.set(path, props.clone())).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let result = open_bytes(&bytes[..]).unwrap();
    for key in [
        "widowControl",
        "spaceBeforeAuto",
        "spaceAfterAuto",
        "contextualSpacing",
    ] {
        assert_eq!(property(&result, path, key), "true");
        assert_eq!(property(&result, "/body/p[2]", key), "false");
    }
    assert_eq!(property(&result, path, "outlineLvl"), "2");
    assert_eq!(property(&result, path, "hangingIndent"), "12pt");
    assert_eq!(result.set(path, props).unwrap().to_bytes().unwrap(), bytes);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
    let clear=result.set(path,props!{Key::wire("widowControl")=>false, Key::wire("spaceBeforeAuto")=>false,Key::wire("contextualSpacing")=>false}).unwrap();
    assert_eq!(property(&clear, path, "widowControl"), "false");
    assert!(
        clear
            .set(path, props! {Key::wire("outlineLvl")=>10_i64})
            .is_err()
    );
}

#[test]
fn batch_builds_independent_runs_and_reuses_the_new_palette() {
    let mut raw = String::from(r"{\rtf1{\fonttbl{\f3 Georgia;}}{\colortbl;\red18\green52\blue86;}");
    for _ in 0..40 {
        raw.push_str(r"\pard\fi-240\widctlpar{\f3\cf1\highlight1 A}{\f3\ul\ulc1\chcbpat1 B}\par");
    }
    raw.push('}');
    let source = open_bytes(raw.as_bytes()).unwrap();
    let dump = source.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
    let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(result.file().dump().unwrap().items(), dump.items());
    let raw = String::from_utf8(result.file().to_bytes().unwrap()).unwrap();
    assert_eq!(raw.matches("Georgia;").count(), 1);
    assert_eq!(raw.matches(r"\red18\green52\blue86;").count(), 1);
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn ordinary_add_batches_keep_run_inheritance() {
    use litchi_ops::{batch, create};
    let items = batch::from_bytes(br##"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"First","highlight":"#123456","size":"12pt","bold":false,"italic":false,"underline":"none","vertAlign":"baseline","charSpacing":"0pt"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"Next","size":"12pt","bold":false,"italic":false,"underline":"none","vertAlign":"baseline","charSpacing":"0pt"}}
    ]"##, &batch::SourceLimits::default()).unwrap();
    let blank = create(litchi_core::FileFormat::Rtf).unwrap();
    let ordinary = blank.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(
        property(ordinary.file(), "/body/p[1]/r[2]", "highlight"),
        "#123456"
    );
}

#[test]
fn only_final_assignments_reserve_resource_slots() {
    use litchi_ops::Key;
    let raw =
        br"{\rtf1{\fonttbl{\f0 Arial;}}{\colortbl;\red1;}\f0\cf0\highlight1\ulc1\chcbpat1 Text}";
    let file = open_bytes(raw).unwrap();
    let mut changes = Props::new();
    for name in ["highlight", "underline.color", "fill", "color"] {
        changes.push(Key::wire(name), "#998877");
        changes.push(
            Key::wire(name.to_ascii_uppercase()),
            if name == "color" { "auto" } else { "#010000" },
        );
    }
    changes.push(Key::wire("font"), "Temporary");
    changes.push(Key::wire("FONT"), "Arial");
    assert_eq!(
        file.set("/body/p[1]/r[1]", changes)
            .unwrap()
            .to_bytes()
            .unwrap(),
        raw
    );
}

#[path = "rtf_unified_run_format/resources.rs"]
mod resources;

#[path = "rtf_unified_run_format/replay.rs"]
mod replay;

#[path = "rtf_unified_run_format/paragraph.rs"]
mod paragraph;

#[test]
fn a_named_style_stays_on_the_edited_paragraph() {
    let input = br"{\rtf1\ansi{\stylesheet{\s1 Styled;}}\s1 Text}".as_slice();
    let file = open_bytes(input).unwrap();
    let changed = file
        .set(
            "/body/p[1]/r[1]",
            props! {litchi_ops::Key::wire("bold")=>true},
        )
        .unwrap();
    assert_eq!(property(&changed, "/body/p[1]/r[1]", "bold"), "true");
    assert_eq!(property(&changed, "/body/p[1]", "style"), "Styled");
    assert_eq!(file.to_bytes().unwrap(), input);
}
