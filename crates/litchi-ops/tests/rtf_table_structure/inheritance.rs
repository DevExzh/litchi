//! New rows and cells keep the surrounding producer's definition.
use super::*;

#[test]
fn word_grid_keeps_offsets_borders_and_padding() {
    let input =
        include_bytes!("../../../../test-data/microsoft-office/word/word-rtf-table-grid.rtf");
    let f = open_bytes(input.to_vec()).unwrap();
    let added = f.add(TABLE, NewNode::wire("row")).unwrap();
    let bytes = added.file.to_bytes().unwrap();
    let (before, after) = (
        litchi_rtf::Package::from_bytes(input).unwrap(),
        litchi_rtf::Package::from_bytes(&bytes).unwrap(),
    );
    let (old, new) = (&before.tables()[0].rows()[1], &after.tables()[0].rows()[2]);
    assert_eq!(new.geometry(), old.geometry());
    assert_eq!(new.borders(), old.borders());
    assert_eq!(new.table_style(), old.table_style());
    assert_eq!(new.padding(), old.padding());
    for (a, b) in new.cells().iter().zip(old.cells()) {
        assert_eq!(a.borders(), b.borders());
        assert_eq!(a.right_boundary(), b.right_boundary());
    }
    let cell = f
        .add(ROW, NewNode::wire("cell").prop(Key::wire("width"), "720"))
        .unwrap();
    let bytes = cell.file.to_bytes().unwrap();
    let table = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    let cells = table.tables()[0].rows()[0].cells();
    assert_eq!(cells[2].right_boundary(), Some(10188));
    assert_eq!(cells[2].borders(), cells[1].borders());
}

#[test]
fn resized_grid_keeps_width_without_header_or_height() {
    let f=open_bytes(br"{\rtf1\trowd\trleft-108\trqc\rtlrow\trhdr\trrh-500\clcbpat0\cellx900\clbrdrt\brdrs\brdrw10\cellx2993\pard\intbl A\cell B\cell\row}".to_vec()).unwrap();
    let added = f
        .add(TABLE, NewNode::wire("row").prop(Key::wire("cols"), 3))
        .unwrap();
    let bytes = added.file.to_bytes().unwrap();
    let table = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    let rows = table.tables()[0].rows();
    assert_eq!(rows[0].layout().alignment, rows[1].layout().alignment);
    assert_eq!(rows[0].direction(), rows[1].direction());
    assert_eq!(rows[1].geometry().left_edge_twips(), Some(-108));
    assert_eq!(rows[1].cells()[2].right_boundary(), Some(2993));
    assert_eq!(rows[1].cells()[2].borders(), rows[0].cells()[1].borders());
    assert!(!rows[1].layout().header);
    assert_eq!(
        rows[1].geometry().height(),
        litchi_rtf::TableRowHeight::Automatic
    );
}

#[test]
fn rows_copy_positioning_even_from_closing_definitions() {
    for name in [
        "rtftok/data/floating-table.rtf",
        "rtftok/data/floattable-tbl-overlap.rtf",
        "dmapper/data/floattable-vertical-frame-offset.rtf",
    ] {
        let input = std::fs::read(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/libreoffice-core/sw/qa/writerfilter")
                .join(name),
        )
        .unwrap();
        let source = open_bytes(input.clone()).unwrap();
        let before = litchi_rtf::Package::from_bytes(&input).unwrap();
        for (i, tbl) in before.tables().iter().enumerate() {
            let path = format!("/body/tbl[{}]", i + 1);
            let change = source
                .add(path.as_str(), NewNode::wire("row"))
                .unwrap_or_else(|e| panic!("{name} {i} {e}"));
            let bytes = change.file.to_bytes().unwrap();
            let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
            let table = &package.tables()[i];
            assert_eq!(table.row_count(), tbl.row_count() + 1);
            assert_eq!(
                table.rows().last().unwrap().positioning(),
                tbl.rows()[0].positioning()
            );
        }
    }
}

#[test]
fn a_cell_that_does_not_fit_a_positioned_row_is_unsupported() {
    let bytes = include_bytes!(
        "../../../../test-data/libreoffice-core/sw/qa/writerfilter/dmapper/data/floattable-vertical-frame-offset.rtf"
    );
    let file = open_bytes(bytes.to_vec()).unwrap();
    let error = file.add(ROW, NewNode::wire("cell")).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}
