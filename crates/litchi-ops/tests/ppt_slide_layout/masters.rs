//! The native master ID, round-trip layout and shape references must agree.
use super::{MASTERS, SLIDE, change, owners, prop, wire_entries};
use litchi_ops::batch::{ItemResult, Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, NewNode, Props};
use litchi_ppt::{Package, Record, RecordType as T};

const MODERN: &[u8] = include_bytes!(
    "../../../../test-data/microsoft-office/powerpoint/powerpoint-master-motion.ppt"
);

fn page(file: &File, index: usize) -> Record {
    let pkg = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = pkg.presentation().unwrap();
    reader.slide_at(index).unwrap().unwrap().record().clone()
}

fn set(props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(SLIDE.into());
    item.props = Some(props);
    item
}

#[test]
fn switching_to_a_composite_layout_and_back_restores_the_original_records() {
    for file in owners(MODERN) {
        let original = page(&file, 0);
        let other = page(&file, 1);
        let switched = change(&file, &["master=2147483678"]);
        assert_eq!(prop(&switched, "masterId"), "2147483678");
        let edited = page(&switched, 0);
        assert_eq!(
            edited.find_child(T::RoundTripCompositeMasterId12Atom),
            other.find_child(T::RoundTripCompositeMasterId12Atom)
        );
        assert!(
            edited
                .find_child(T::PPDrawing)
                .unwrap()
                .data
                .windows(6)
                .any(|w| w == [1, 3, 12, 8, 0, 0])
        );
        assert_eq!(page(&switched, 1), other);
        // Office wrote the second slide directly on the composite, so it
        // has no earlier layout reference. Resolve by type, not list order.
        let plain = file
            .set("/slide[2]", wire_entries(["master=2147483660"]))
            .unwrap();
        assert_eq!(
            page(&plain, 1).find_child(T::RoundTripContentMasterId12Atom),
            original.find_child(T::RoundTripContentMasterId12Atom)
        );
        assert_eq!(switched.text().unwrap(), file.text().unwrap());
        let alternate = change(&switched, &["layout=titleOnly", "masterId=2147483660"]);
        let binding = page(&alternate, 0);
        let content = binding
            .find_child(T::RoundTripContentMasterId12Atom)
            .unwrap();
        assert_eq!(&content.data[4..6], &6_u16.to_le_bytes());
        let restored = change(&switched, &["masterId=2147483660"]);
        assert_eq!(page(&restored, 0), original);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let forward = set(Props::from_wire([("masterId", "2147483678")]));
            let back = set(Props::from_wire([("masterId", "2147483660")]));
            let result = file.batch([&forward, &back], mode).unwrap();
            assert_eq!(page(result.file(), 0), original);
            assert!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == MODERN
            );
        }
    }
}

#[test]
fn title_masters_use_their_own_placeholder_roles() {
    for file in owners(MASTERS) {
        let mut fields = ["layout=Title Slide", "masterId=2147483651"];
        for _ in 0..2 {
            fields.reverse();
            let title = change(&file, &fields);
            assert_eq!(prop(&title, "masterId"), "2147483651");
            assert_eq!(title.text().unwrap(), file.text().unwrap());
            let renamed = change(&title, &["title=Opening"]);
            assert_eq!(prop(&renamed, "title"), "Opening");
            let restored = change(&title, &["master=2147483649", "layout=titleBody"]);
            assert_eq!(page(&restored, 0), page(&file, 0));
        }
        let added = file
            .add(
                "/",
                NewNode::wire("slide").prop(litchi_ops::Key::wire("title"), "New"),
            )
            .unwrap()
            .file;
        let switched = added
            .set(
                "/slide[4]",
                wire_entries(["layout=titleSlide", "master=2147483651"]),
            )
            .unwrap();
        assert_eq!(
            page(&switched, 3).find_child(T::SlideAtom).unwrap().data[12..16],
            2147483651u32.to_le_bytes()
        );
    }
}

#[test]
fn unsupported_master_names_the_authored_key_and_keeps_the_other_property() {
    let file = litchi_ops::open_bytes(MASTERS.to_vec()).unwrap();
    for key in ["MaStEr", "MasterID"] {
        let bad = set(Props::from_wire([(key, "2147483651"), ("hidden", "true")]));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([&bad], &options).unwrap();
            assert!(
                matches!(result.value(), [ItemResult::Applied(item)] if item.changed
                && item.warnings[0].code()==Code::UnsupportedProperty
                && item.warnings[0].property_wire()==Some(key))
            );
            assert_eq!(prop(result.file(), "hidden"), "true");
            assert_eq!(prop(result.file(), "masterId"), "2147483649");
        }
    }
    let mut keys = ["masterId=2147483649", "master=2147483650"];
    for _ in 0..2 {
        keys.reverse();
        assert!(file.set(SLIDE, wire_entries(keys)).is_err());
    }
}
