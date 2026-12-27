use super::*;

#[test]
fn binary_sound_is_held_once_outside_the_frames() {
    let ppt = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../../../test-data/microsoft-office/powerpoint/powerpoint-media-objects.ppt"
    ))
    .unwrap();
    let deck = read(&ppt, &mut Recorder::new(&crate::Options::new())).unwrap();
    let payload = deck.deck.slides[2]
        .shapes
        .iter()
        .find_map(|s| match &s.kind {
            ShapeKind::Opaque {
                what: Opaque::Media,
                payload,
                ..
            } => payload.as_ref(),
            _ => None,
        })
        .unwrap();
    assert!(payload.bytes.is_empty());
    assert!(deck.media.parts[payload.target.as_ref().unwrap()].starts_with(b"RIFF"));
}
