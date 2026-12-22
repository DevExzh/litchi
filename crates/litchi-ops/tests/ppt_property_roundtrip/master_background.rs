use super::{open, props, same, set};

#[test]
fn solid_background_changes_only_the_selected_main_or_title_master() {
    let mut deck = open("poi/test-data/slideshow/slide_master.ppt");
    for (path, color) in [
        ("/slideMaster[1]", "#334455"),
        ("/slideMaster[3]", "#558899"),
    ] {
        let other = props(&deck, "/slideMaster[2]");
        let edit = [format!("background={color}")];
        deck = set(&deck, path, &[&edit[0]]);
        assert_eq!(props(&deck, path)["background"], color);
        assert_eq!(props(&deck, "/slideMaster[2]"), other);
        same(&deck, path, &[&edit[0]]);
    }
}
