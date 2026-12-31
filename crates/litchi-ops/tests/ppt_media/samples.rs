//! Storage and replay of embedded sounds in binary PowerPoint.
use super::{BatchItem, CLIP, File, ItemResult, MODES, Props, SOUND, WAV};
use litchi_core::FileFormat;

fn sources(dir: &std::path::Path, count: u8) -> Vec<String> {
    let length = 300 * 1024u32;
    let mut bytes = WAV[..44].to_vec();
    bytes[4..8].copy_from_slice(&(length + 36).to_le_bytes());
    bytes[40..44].copy_from_slice(&length.to_le_bytes());
    bytes.resize(length as usize + 44, 0);
    (1..=count)
        .map(|i| {
            let path = dir.join(format!("{i}.wav"));
            bytes[44] = i;
            std::fs::write(&path, &bytes).unwrap();
            path.into_os_string().into_string().unwrap()
        })
        .collect()
}

fn samples(file: &File) -> Vec<u8> {
    let bytes = file.to_bytes().unwrap();
    let deck = litchi_ppt::Package::from_bytes(&bytes)
        .unwrap()
        .presentation()
        .unwrap();
    deck.sound_inventory()
        .unwrap()
        .unwrap()
        .sounds
        .iter()
        .filter(|clip| clip.data.len() == 300 * 1024 + 44)
        .map(|clip| clip.data[44])
        .collect()
}

#[test]
fn a_batch_of_distinct_sounds_replays_within_the_history_limit() {
    let dir = tempfile::tempdir().unwrap();
    let paths = sources(dir.path(), 12);
    let mut slide = BatchItem::new("add");
    slide.kind = Some("slide".into());
    slide.parent = Some("/".into());
    let mut items = vec![slide; 11];
    for (index, path) in paths.iter().enumerate() {
        let mut item = BatchItem::new("add");
        item.parent = Some(format!("/slide[{}]", index + 1).into());
        item.kind = Some("audio".into());
        item.props = Some(Props::from_wire([("src", path.as_str())]));
        items.push(item);
    }
    let deck = litchi_ops::open_bytes(SOUND.to_vec()).unwrap();
    for mode in MODES {
        let added = deck.batch(&items, mode).unwrap();
        let expected: Vec<_> = (1..=12).collect();
        assert_eq!(samples(added.file()), expected);
        assert!(added.file().to_bytes().unwrap().len() < 5 * 1024 * 1024);
        assert!(
            added
                .patch()
                .inverse()
                .apply(added.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == SOUND
        );
        let dump = added.file().dump().unwrap();
        let empty = litchi_ops::create(FileFormat::Ppt).unwrap();
        let replay = empty.batch(dump.items(), mode).unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|v| matches!(v, ItemResult::Applied(_)))
        );
        assert_eq!(samples(replay.file()), expected);
    }
}

#[test]
fn replacing_a_wave_reclaims_the_sample_space() {
    let dir = tempfile::tempdir().unwrap();
    let paths = sources(dir.path(), 2);
    let file = litchi_ops::open_bytes(SOUND.to_vec()).unwrap();
    let mut edit = BatchItem::new("set");
    edit.path = Some(CLIP.into());
    let items: Vec<_> = paths
        .iter()
        .cycle()
        .take(20)
        .map(|path| {
            let mut replace = edit.clone();
            replace.props = Some(Props::from_wire([("src", path.as_str())]));
            replace
        })
        .collect();
    for mode in MODES {
        let result = file.batch(&items, mode).unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|v| matches!(v, ItemResult::Applied(a) if a.changed))
        );
        assert_eq!(samples(result.file()), [2]);
        assert!(result.file().to_bytes().unwrap().len() < 1024 * 1024);
        assert!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == SOUND
        );
    }
}
