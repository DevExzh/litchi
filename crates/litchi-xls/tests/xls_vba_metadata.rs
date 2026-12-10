use litchi_vba::{
    Limits,
    build::{Module, Project},
};
use litchi_xls::{Builder, raw::Reader};
use std::fs::File;
use std::io::Cursor;
use std::path::{Path, PathBuf};

fn poi_fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/spreadsheet")
        .join(name)
}

#[test]
fn reads_macro_fixture_without_opening_project_streams() {
    let workbook = Reader::new(File::open(poi_fixture("SimpleMacro.xls")).unwrap()).unwrap();
    let metadata = workbook.vba_metadata();
    assert!(metadata.has_project_marker());
    assert!(metadata.has_project_storage());
    assert!(!metadata.has_no_macros_marker());
    assert!(metadata.may_contain_executable_code());
    assert_eq!(metadata.workbook_code_name(), Some("ThisWorkbook"));
    assert_eq!(
        workbook.xls_worksheet(0).unwrap().vba_code_name(),
        Some("Sheet1")
    );
}

#[test]
fn empty_project_metadata_round_trips_as_non_executable() {
    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Data").unwrap();
    let project = Project::new("VBAProject")
        .finish(&Limits::default())
        .unwrap();
    writer.put_vba("ThisWorkbook", project).unwrap();
    writer
        .set_worksheet_vba_code_name(sheet, Some("DataSheet"))
        .unwrap();
    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let mut workbook = Reader::new(Cursor::new(bytes.into_inner())).unwrap();
    let metadata = workbook.vba_metadata();
    assert!(metadata.has_project_marker());
    assert!(metadata.has_no_macros_marker());
    assert!(metadata.has_project_storage());
    assert!(!metadata.may_contain_executable_code());
    assert_eq!(metadata.workbook_code_name(), Some("ThisWorkbook"));
    assert_eq!(
        workbook.xls_worksheet(0).unwrap().vba_code_name(),
        Some("DataSheet")
    );
    let storage = workbook.vba_project_storage().unwrap();
    assert!(storage.is_structurally_complete());
    assert!(storage.candidate_module_stream_names().is_empty());
    let project = workbook.vba(&Limits::default()).unwrap().unwrap();
    assert_eq!(project.name(), "VBAProject");
    assert!(project.modules().is_empty());
}

#[test]
fn complete_project_with_modules_round_trips_as_inert_source() {
    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Data").unwrap();
    let project = Project::new("Analytics")
        .module(Module::standard(
            "Module1",
            "Public Sub RefreshReport()\r\nEnd Sub\r\n",
        ))
        .module(Module::document(
            "ThisWorkbook",
            0,
            "Private Sub Workbook_Open()\r\nEnd Sub\r\n",
        ));
    writer.set_vba("ThisWorkbook", project).unwrap();
    writer
        .set_worksheet_vba_code_name(sheet, Some("DataSheet"))
        .unwrap();

    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let mut workbook = Reader::new(Cursor::new(bytes.into_inner())).unwrap();
    let metadata = workbook.vba_metadata();
    assert!(metadata.has_project_marker());
    assert!(!metadata.has_no_macros_marker());
    assert!(metadata.has_project_storage());
    assert!(metadata.may_contain_executable_code());
    assert_eq!(metadata.workbook_code_name(), Some("ThisWorkbook"));

    let storage = workbook.vba_project_storage().unwrap();
    assert!(storage.is_structurally_complete());
    assert_eq!(
        storage.candidate_module_stream_names(),
        ["Module1", "ThisWorkbook"]
    );
    let project = workbook.vba(&Limits::default()).unwrap().unwrap();
    assert_eq!(project.name(), "Analytics");
    assert_eq!(project.modules().len(), 2);
    assert_eq!(project.modules()[0].name(), "Module1");
    assert!(
        project.modules()[0]
            .source()
            .text()
            .contains("Public Sub RefreshReport()")
    );
    assert_eq!(project.modules()[1].name(), "ThisWorkbook");
    assert!(
        project.modules()[1]
            .source()
            .text()
            .contains("Private Sub Workbook_Open()")
    );
}

#[test]
fn configured_project_and_sheet_code_names_can_be_cleared() {
    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Data").unwrap();
    writer
        .set_vba("ThisWorkbook", Project::new("VBAProject"))
        .unwrap();
    writer
        .set_worksheet_vba_code_name(sheet, Some("DataSheet"))
        .unwrap();
    assert!(writer.has_vba());

    writer.clear_vba();
    assert!(!writer.has_vba());

    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let workbook = Reader::new(Cursor::new(bytes.into_inner())).unwrap();
    assert!(!workbook.vba_metadata().has_project_storage());
    assert_eq!(workbook.xls_worksheet(0).unwrap().vba_code_name(), None);
}

#[test]
fn failed_project_build_does_not_replace_existing_configuration() {
    let mut writer = Builder::new();
    writer.add_worksheet("Data").unwrap();
    writer
        .set_vba("ExistingBook", Project::new("VBAProject"))
        .unwrap();
    let project =
        Project::new("TooMany").module(Module::standard("Module1", "Sub A()\r\nEnd Sub\r\n"));
    let limits = Limits {
        max_modules: 0,
        ..Limits::default()
    };
    assert!(
        writer
            .set_vba_with("ReplacementBook", project, &limits)
            .is_err()
    );

    let mut bytes = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut bytes).unwrap();
    let workbook = Reader::new(Cursor::new(bytes.into_inner())).unwrap();
    assert_eq!(
        workbook.vba_metadata().workbook_code_name(),
        Some("ExistingBook")
    );
    assert!(workbook.vba_metadata().has_no_macros_marker());
}

#[test]
fn writer_rejects_invalid_code_names_and_unscoped_sheet_names() {
    let mut writer = Builder::new();
    let sheet = writer.add_worksheet("Data").unwrap();
    assert!(
        writer
            .set_worksheet_vba_code_name(sheet, Some("Sheet1"))
            .is_err()
    );
    assert!(
        writer
            .set_vba("1Workbook", Project::new("VBAProject"))
            .is_err()
    );
    writer
        .set_vba("ThisWorkbook", Project::new("VBAProject"))
        .unwrap();
    assert!(
        writer
            .set_worksheet_vba_code_name(sheet, Some("bad-name"))
            .is_err()
    );
}

#[test]
fn incomplete_vba_storage_cannot_be_published_as_a_standalone_project() {
    use std::io::Cursor;
    let original = litchi_xls::Package::new().unwrap().to_bytes().unwrap();
    let mut source = litchi_cfb::OleFile::open(Cursor::new(original), Default::default()).unwrap();
    let mut writer = litchi_cfb::writer::OleWriter::new();
    writer
        .create_stream_owned(&["Workbook"], source.open_stream(&["Workbook"]).unwrap())
        .unwrap();
    writer
        .create_stream(&["_VBA_PROJECT_CUR", "PROJECT"], b"ID=project")
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let book = litchi_xls::Package::from_bytes(output.get_ref()).unwrap();
    assert!(book.has_vba_project().unwrap());
    assert!(matches!(
        book.vba_project_bin(),
        Err(litchi_xls::package::Error::Cfb(
            litchi_cfb::OleError::StreamNotFound
        ))
    ));
}
