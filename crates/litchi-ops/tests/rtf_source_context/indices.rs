use litchi_core::Position;
use litchi_ops::{Code, Placement, open_bytes};

#[test]
fn run_move_errors_use_the_same_indices_as_paths() {
    let file = open_bytes(br"{\rtf1\ansi A{\b B}\par C\par}").unwrap();
    for (place, path) in [
        (Placement::Position(Position::new(2)), "/body/p[1]/r[3]"),
        (
            Placement::inside_at("/body/p[2]", Position::new(3)).unwrap(),
            "/body/p[2]/r[4]",
        ),
    ] {
        let err = file.move_to("/body/p[1]/r[1]", place).unwrap_err();
        assert_eq!(err.code(), Code::OutOfRange);
        assert!(err.message().contains(path), "{err}");
    }
}
