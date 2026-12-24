use super::{Builder, FloatingPosition, Key, Picture, bytes, open_bytes, props};
use base64::Engine as _;

#[test]
fn an_undercounted_shared_bitmap_cannot_be_overwritten() {
    let red = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
    let green = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AAD/AAICAQBBFd1CAAAAAElFTkSuQmCC";
    let mut writer = Builder::new();
    for x in [120, 240] {
        writer
            .insert_floating_picture(
                Picture::new(
                    base64::engine::general_purpose::STANDARD
                        .decode(red)
                        .unwrap(),
                )
                .unwrap(),
                FloatingPosition::new(x, 720),
            )
            .unwrap();
    }
    let mut source = bytes(writer);
    let at = source
        .windows(6)
        .position(|p| p == [4, 0x41, 2, 0, 0, 0])
        .unwrap();
    source[at + 2] = 1;
    let file = open_bytes(source.clone()).unwrap();
    let path = "/body/p[1]/picture[1]";
    let set = |data: &str| {
        let url = format!("data:image/png;base64,{data}");
        file.set(path, props! {Key::wire("SrC")=>url.as_str()})
    };
    assert_eq!(set(red).unwrap().to_bytes().unwrap(), source);
    let error = set(green).unwrap_err();
    assert_eq!(error.code(), crate::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("SrC"));
    assert_eq!(file.to_bytes().unwrap(), source);
}
