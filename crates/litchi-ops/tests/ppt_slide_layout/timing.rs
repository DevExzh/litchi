//! PowerPoint stores a speed with the no-effect direction, including on hidden slides.
use super::{SLIDE, change, owners, prop};
use litchi_core::FileFormat;
use litchi_ops::batch::{ItemResult, Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, NewNode, Props, create, open_bytes};

const OFFICE: &[u8] = include_bytes!(
    "../../../../test-data/microsoft-office/powerpoint/powerpoint-navigation-review.ppt"
);
const HIDDEN: &str = "/slide[3]";

fn atom(file: &File, index: usize) -> Vec<u8> {
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let page = reader.slide_at(index).unwrap().unwrap();
    let mut records = page
        .record()
        .children
        .iter()
        .filter(|r| r.record_type == litchi_ppt::RecordType::SSSlideInfoAtom);
    let data = records.next().unwrap().data.to_vec();
    assert!(records.next().is_none());
    data
}

#[test]
fn no_effect_is_distinct_from_cut_for_speed_and_advance_alone() {
    let blank = create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file;
    for file in [blank, open_bytes(OFFICE).unwrap()] {
        for (speed, value) in ["slow", "medium", "fast"].into_iter().enumerate() {
            let key = format!("transitionSpeed={value}");
            let changed = change(&file, &[&key]);
            assert_eq!(prop(&changed, "transitionSpeed"), value);
            assert_eq!(&atom(&changed, 0)[8..13], &[2, 0, 1, 0, speed as u8]);
        }
        let timed = change(&file, &["advanceTime=3250"]);
        assert_eq!(&atom(&timed, 0)[8..12], &[2, 0, 1, 4]);
        let cleared = timed
            .set(
                SLIDE,
                Props::from_wire([("advanceTime", litchi_ops::PropValue::Null)]),
            )
            .unwrap();
        assert_eq!(&atom(&cleared, 0)[..4], &3250u32.to_le_bytes());
        assert_eq!(&atom(&cleared, 0)[10..12], &[1, 0]);
    }
}

fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(HIDDEN.into());
    item.props = Some(props);
    item
}

#[test]
fn timing_survives_replay_and_undo_in_both_orders() {
    let mut fields = [
        ("transition", "none"),
        ("transitionSpeed", "fast"),
        ("advanceTime", "3250"),
        ("advanceClick", "false"),
    ];
    for source in owners(OFFICE) {
        let original = atom(&source, 2);
        assert_eq!(original[8..13], [2, 0, 5, 0, 0]);
        let same = set(Props::from_wire([("transitionSpeed", "slow")]));
        assert!(source.apply(&same).unwrap().file().to_bytes().unwrap() == OFFICE);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            fields.reverse();
            let update = set(Props::from_wire(fields));
            let switch = set(Props::from_wire([
                ("transition", "wipe"),
                ("transitionSpeed", "slow"),
                ("advanceTime", "0"),
                ("advanceClick", "true"),
            ]));
            let commit = source.batch([&update, &switch, &update], mode).unwrap();
            let expected = [178, 12, 0, 0, 0, 0, 0, 0, 2, 0, 4, 4, 2, 0, 0, 0];
            assert_eq!(atom(commit.file(), 2), expected);
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == OFFICE
            );
            let dump = commit.file().dump().unwrap();
            let replay = create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(atom(replay.file(), 2), expected);
        }
    }
}

#[test]
fn warning_names_the_unsupported_visual_and_keeps_the_other_edit() {
    let mut bytes = OFFICE.to_vec();
    let header = [
        0, 0, 249, 3, 16, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 2, 0, 5, 0,
    ];
    let i = bytes
        .windows(header.len())
        .position(|w| w == header)
        .unwrap();
    bytes[i + 16] = 42;
    let file = open_bytes(bytes).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let item = set(Props::from_wire([
            ("TrAnSitionSpeed", "fast"),
            ("advanceTime", "2500"),
        ]));
        let result = file.batch_with([&item], &options).unwrap();
        assert!(
            matches!(result.value(), [ItemResult::Applied(item)] if item.changed
            && item.warnings[0].code() == Code::UnsupportedProperty
            && item.warnings[0].property_wire() == Some("TrAnSitionSpeed"))
        );
        let data = atom(result.file(), 2);
        assert_eq!(&data[..4], &2500u32.to_le_bytes());
        assert_eq!(data[8..13], [42, 0, 5, 4, 0]);
    }
}

#[test]
fn cut_is_plain_on_add_and_set_including_over_cut_through_black() {
    let file = create(FileFormat::Ppt)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(litchi_ops::Key::wire("transition"), "cut"),
        )
        .unwrap()
        .file;
    let plain = atom(&file, 0);
    assert_eq!(&plain[8..10], &[0, 0]);
    let mut through_black = file.to_bytes().unwrap();
    let start = through_black
        .windows(24)
        .position(|w| w[..8] == [0, 0, 249, 3, 16, 0, 0, 0] && w[8..] == plain)
        .unwrap();
    through_black[start + 16] = 1;
    for source in [
        open_bytes(OFFICE).unwrap(),
        open_bytes(through_black).unwrap(),
    ] {
        let before = source.to_bytes().unwrap();
        let edited = change(&source, &["transition=cut"]);
        assert_eq!(&atom(&edited, 0)[8..10], &[0, 0]);
        let mut cut = set(Props::from_wire([("transition", "cut")]));
        cut.path = Some(SLIDE.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch([&cut, &cut], mode).unwrap();
            assert_eq!(atom(commit.file(), 0), atom(&edited, 0));
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
        }
    }
}
