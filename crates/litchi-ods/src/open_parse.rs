//! Fused single-tokenization open parse for ODS `content.xml`.
//!
//! [`crate::facade::SourceBackedSpreadsheet`] opening historically tokenized
//! the same `content.xml` once per consumer.  This module runs the
//! package-content structure validation ([`crate::authoring`]), the semantic
//! calculation-settings parse ([`litchi_odf_common::calculation`]), the
//! calculation-settings location scan ([`crate::settings::codec`]), the
//! named-definition scan ([`crate::codec::names`]), and the worksheet parse
//! ([`crate::worksheet::codec`]) over one shared namespace-aware event stream.
//!
//! Observable behavior is identical to the sequential passes: each handler
//! keeps its own limits and error messages, a quick_xml read failure is
//! mapped with the first still-active handler in pass order, and the final
//! error selection follows the original call order — content validation, the
//! semantic calculation-settings parse, settings locate, the semantic/XML
//! disagreement check, named definitions, then worksheets.  The split into
//! [`OpenParse::run`] (the shared tokenization) and [`OpenParse::finish`]
//! (the post-stream pass checks and error selection) keeps the historical
//! interleave in which the styles/meta/metadata package members load after
//! the content validation has completed.

mod replay;

use litchi_core::{Error, Result};
use litchi_odf_common::calculation::{CalculationHandler, Settings};
use litchi_odf_common::{ResolvedReader, XmlStreamLimits};
use quick_xml::events::Event;

use crate::authoring::ValidateHandler;
use crate::codec::names::{self, NamesHandler};
use crate::model::names::{Definition, validate_collection};
use crate::settings::codec::{self, LocateHandler, Location};
use crate::worksheet::Sheet;
use crate::worksheet::codec::WorksheetHandler;

/// Sheet hosts and empty catalogs read before structural admission. Beyond
/// this, the rest of the document is validated first, as the separate
/// validation pass did, so a refusal costs little more than validation.
const MAX_UNADMITTED_HOSTS: usize = 128;

/// Column declarations recorded before structural admission. They have no
/// cell storage, so a long run would otherwise fill the replay budget.
const MAX_UNADMITTED_COLUMNS: usize = 1024;

/// Replay the recorded worksheet prefix once cells may be allocated. Returns
/// whether later worksheet events go to the handler directly; otherwise the
/// worksheet is projected after the stream. A failed pass already decides
/// the result and stopped the recording, so its partial stream is dropped.
fn replay_prefix(
    tokens: &mut Option<replay::Tokens<'_>>,
    failed: bool,
    decoder: quick_xml::encoding::Decoder,
    worksheet: &mut WorksheetHandler,
    worksheet_error: &mut Option<Error>,
) -> bool {
    let Some(buffer) = tokens.take() else {
        return false;
    };
    if failed {
        return true;
    }
    match buffer.project(decoder) {
        Ok(Some(cells)) => {
            *worksheet = cells;
            true
        },
        Ok(None) => false,
        Err(error) => {
            *worksheet_error = Some(error);
            true
        },
    }
}

/// The outputs of the fused open passes over `content.xml`.
#[derive(Debug)]
pub(crate) struct OpenOutputs {
    /// The spreadsheet host and calculation-settings spans (pass 2b).
    pub(crate) location: Location,
    /// The validated named-definition catalog (pass 3).
    pub(crate) definitions: Vec<Definition>,
    /// The typed worksheets in document order (pass 4).
    pub(crate) sheets: Vec<Sheet>,
    pub(crate) columns: crate::worksheet::codec::ColumnDefaults,
    /// The content repairs applied while parsing,
    /// for the opening document handle to carry after its package report.
    pub(crate) tolerance: litchi_odf_common::leniency::ToleranceReport,
}

/// The two-phase fused open parse over `content.xml`.
///
/// [`OpenParse::run`] performs the size pre-checks and the single shared
/// tokenization driving the content-validation (pass 1), semantic
/// calculation-settings (pass 2a), settings-locate (pass 2b),
/// named-definition (pass 3), and worksheet (pass 4) handlers.
/// [`OpenParse::finish`] runs the post-stream pass checks and the final
/// error selection.  The caller loads the styles/meta/metadata package
/// members between the two phases, exactly where the historical sequential
/// opening loaded them.
pub(crate) struct OpenParse<'a> {
    content_xml: &'a str,
    xml_limits: XmlStreamLimits,
    validate: ValidateHandler,
    calculation: CalculationHandler,
    locate: LocateHandler,
    named: NamesHandler,
    worksheet: WorksheetHandler,
    calculation_error: Option<Error>,
    locate_error: Option<Error>,
    names_error: Option<Error>,
    worksheet_error: Option<Error>,
}

impl<'a> OpenParse<'a> {
    /// Tokenize `content_xml` once, driving the content-validation,
    /// calculation-settings, settings-locate, named-definition, and
    /// worksheet handlers over the shared event stream.
    ///
    /// Content validation is the first pass of the sequential opening, so
    /// its size limit runs up front and its mid-stream errors return
    /// immediately; its end-of-stream checks are reported when the loop
    /// finishes, still before [`OpenParse::finish`] selects among the
    /// pass-2+ results and before the caller loads the styles/meta/metadata
    /// members.  The calculation-settings, settings-locate,
    /// named-definition, and worksheet size limits historically fired only
    /// after the earlier passes had succeeded, so they are recorded as
    /// pre-stream pass errors: the handlers stay inactive and
    /// [`OpenParse::finish`] reports them at their original precedence
    /// positions.
    pub(crate) fn run(content_xml: &'a str, xml_limits: XmlStreamLimits) -> Result<Self> {
        Self::read::<false>(content_xml, xml_limits)
    }

    /// The owned package requires structural admission before allocating cells.
    /// Keep its tighter depth limits on the shared stream.
    pub(crate) fn run_package(content_xml: &'a str) -> Result<Self> {
        // Oversized members take the original validation-first path. Do not
        // construct a settings error before checking the XML stream limits.
        if content_xml.len() > codec::MAX_XML_BYTES {
            crate::authoring::validate_content_xml(content_xml)?;
            litchi_odf_common::calculation::validate_size(content_xml)?;
            codec::validate_size(content_xml)?;
        }
        Self::read::<true>(content_xml, crate::authoring::content_limits()?)
    }

    fn read<const DEFER_CELLS: bool>(
        content_xml: &'a str,
        xml_limits: XmlStreamLimits,
    ) -> Result<Self> {
        crate::authoring::validate_size(content_xml)?;
        let mut calculation_error =
            litchi_odf_common::calculation::validate_size(content_xml).err();
        let mut locate_error = codec::validate_size(content_xml).err();
        let mut names_error = names::validate_size(content_xml).err();
        let mut worksheet_error =
            crate::worksheet::validation::validate_content_xml_size(content_xml).err();

        let mut reader = ResolvedReader::from_xml(content_xml, xml_limits)?;
        let mut validate = ValidateHandler::default();
        let mut calculation = CalculationHandler::default();
        let mut locate = LocateHandler::default();
        let mut named = NamesHandler::default();
        let mut worksheet = WorksheetHandler::new();
        let mut tokens = if DEFER_CELLS && names_error.is_none() {
            Some(replay::Tokens::new(content_xml))
        } else {
            None
        };
        let mut validate_error = None;
        let mut admitted = false;
        let mut hosts = 0_usize;
        let mut columns = 0_usize;
        // After admission, worksheet events go to the handler directly.
        let mut live = false;

        loop {
            let pos_before = reader.buffer_position();
            let (namespace, event) = match reader.read_resolved_event() {
                Ok(resolved) => resolved,
                Err(error) => {
                    // A broken stream stops every pass.  Standalone, the
                    // earliest still-running pass reports the failure with
                    // its own mapping and later passes never run, so record
                    // the error for the first still-active handler in pass
                    // order using its mapping.  Content validation is active
                    // on every read failure (its mid-stream errors stop the
                    // loop above and its end-of-stream errors end it), so
                    // the later arms exist only for structural completeness.
                    if validate_error.is_none() {
                        validate_error = Some(litchi_odf_common::map_resolved_reader_error(
                            error,
                            "invalid ODS content.xml",
                        ));
                    } else if calculation_error.is_none() {
                        calculation_error = Some(litchi_odf_common::map_resolved_reader_error(
                            error,
                            "XML parsing error",
                        ));
                    } else if locate_error.is_none() {
                        locate_error = Some(litchi_odf_common::map_resolved_reader_error(
                            error,
                            "invalid ODS content.xml",
                        ));
                    } else if names_error.is_none() {
                        names_error = Some(litchi_odf_common::map_resolved_reader_error(
                            error,
                            "invalid ODS content.xml",
                        ));
                    } else if worksheet_error.is_none() {
                        worksheet_error = Some(litchi_odf_common::map_resolved_reader_error(
                            error,
                            "invalid ODS XML",
                        ));
                    }
                    break;
                },
            };
            // The resolved namespace borrows the reader mutably, so classify
            // it for all five passes before touching the reader again,
            // exactly where each historical loop body classified it.
            let validate_office = crate::authoring::is_office_namespace(&namespace);
            let (calculation_table, calculation_office) =
                litchi_odf_common::calculation::classify(&namespace);
            let locate_namespace = codec::namespace_kind(&namespace);
            let (is_table, is_office) = names::classify(&namespace);
            let worksheet_namespace = crate::worksheet::codec::namespace_kind(&namespace);
            let pos_after = reader.buffer_position();
            let is_eof = matches!(event, Event::Eof);
            if !admitted
                && validate_error.is_none()
                && let Err(error) = validate.on_event(validate_office, &event)
            {
                // Content validation ran to completion before the later
                // passes in the sequential opening, so its mid-stream errors
                // end the open immediately; the end-of-stream checks are
                // recorded and reported below, still ahead of pass 2a.
                if is_eof {
                    validate_error = Some(error);
                } else {
                    return Err(error);
                }
            }
            if calculation_error.is_none()
                && let Err(error) = calculation.on_event(
                    calculation_table,
                    calculation_office,
                    &event,
                    reader.resolver(),
                    reader.decoder(),
                )
            {
                calculation_error = Some(error);
            }
            if locate_error.is_none()
                && let Err(error) = locate.on_event(
                    locate_namespace,
                    &event,
                    reader.resolver(),
                    reader.decoder(),
                    pos_before,
                    pos_after,
                )
            {
                locate_error = Some(error);
            }
            // A definition can allocate a name, a range and a formula.
            // Validate the unread suffix once before entering the first
            // catalog. Keep the semantic reader at the original position.
            // Each sheet host and empty catalog also costs the names pass an
            // attribute decode that a refusal by validation alone does not
            // pay, so admit once their number is no longer small.
            if DEFER_CELLS
                && !admitted
                && names_error.is_none()
                && is_table
                && match &event {
                    Event::Start(tag) | Event::Empty(tag) => match tag.local_name().as_ref() {
                        b"named-expressions" if matches!(event, Event::Start(_)) => true,
                        b"table" | b"named-expressions" => {
                            hosts += 1;
                            hosts >= MAX_UNADMITTED_HOSTS
                        },
                        b"table-column" => {
                            columns += 1;
                            columns >= MAX_UNADMITTED_COLUMNS
                        },
                        _ => false,
                    },
                    _ => false,
                }
            {
                crate::authoring::validate_remaining(reader.clone(), &validate)?;
                admitted = true;
                let failed = calculation_error.is_some()
                    || locate_error.is_some()
                    || names_error.is_some()
                    || worksheet_error.is_some();
                live = replay_prefix(
                    &mut tokens,
                    failed,
                    reader.decoder(),
                    &mut worksheet,
                    &mut worksheet_error,
                );
            }
            if names_error.is_none()
                && let Err(error) = named.on_event(
                    is_table,
                    is_office,
                    &event,
                    reader.resolver(),
                    reader.decoder(),
                )
            {
                names_error = Some(error);
            }
            // A failed earlier pass already determines the result of finish().
            // Keep validating the shared stream and earlier passes, but avoid
            // materializing cells that cannot be returned to the caller.
            if calculation_error.is_none()
                && locate_error.is_none()
                && names_error.is_none()
                && worksheet_error.is_none()
            {
                if DEFER_CELLS && !live {
                    if let Some(buffer) = &mut tokens
                        && buffer
                            .record(reader.resolver(), worksheet_namespace, &event)
                            .is_none()
                    {
                        // The recording is full. Admit here and read the rest
                        // directly, which costs what separate validation did.
                        if tokens.as_ref().is_some_and(replay::Tokens::replayable) {
                            if !admitted {
                                crate::authoring::validate_remaining(reader.clone(), &validate)?;
                                admitted = true;
                            }
                            live = replay_prefix(
                                &mut tokens,
                                false,
                                reader.decoder(),
                                &mut worksheet,
                                &mut worksheet_error,
                            );
                        }
                        tokens = None;
                    }
                }
                if (!DEFER_CELLS || live)
                    && worksheet_error.is_none()
                    && let Err(error) = worksheet.on_event(
                        worksheet_namespace,
                        &event,
                        reader.resolver(),
                        reader.decoder(),
                    )
                {
                    worksheet_error = Some(error);
                }
            }
            if is_eof {
                break;
            }
        }

        // Content validation completed before the later passes historically
        // ran, so its recorded end-of-stream or read-failure error still
        // beats every pass-2 result and the styles/meta/metadata member
        // loads the caller performs next.
        if let Some(error) = validate_error {
            return Err(error);
        }

        if DEFER_CELLS
            && !live
            && calculation_error.is_none()
            && locate_error.is_none()
            && names_error.is_none()
            && worksheet_error.is_none()
        {
            let replayed = match tokens {
                Some(buffer) => buffer.project(reader.decoder()),
                None => Ok(None),
            };
            let projected = match replayed {
                Ok(None) => WorksheetHandler::project_normalized(content_xml, xml_limits)
                    .map(|value| value.map(|(cells, _)| cells)),
                other => other,
            };
            match projected {
                Ok(Some(cells)) => worksheet = cells,
                // If a fresh reader fails, retain the normal reader error mapping.
                Ok(None) => return Self::run(content_xml, xml_limits),
                Err(error) => worksheet_error = Some(error),
            }
        }

        Ok(Self {
            content_xml,
            xml_limits,
            validate,
            calculation,
            locate,
            named,
            worksheet,
            calculation_error,
            locate_error,
            names_error,
            worksheet_error,
        })
    }

    /// Run the post-stream pass checks and select the first error in the
    /// original call order: content validation, the semantic
    /// calculation-settings parse, settings locate, the semantic/XML
    /// disagreement check, named definitions, then worksheets.
    pub(crate) fn finish(self) -> Result<(Option<Settings>, OpenOutputs)> {
        // `run` surfaces every content-validation error before returning, so
        // this finish can never fail; it only keeps the handler exhausted.
        self.validate.finish()?;
        if let Some(error) = self.calculation_error {
            return Err(error);
        }
        let (calculation, mut tolerance) = self.calculation.finish_with_report()?;
        if let Some(error) = self.locate_error {
            return Err(error);
        }
        let location = self.locate.finish()?;
        if calculation.is_some() != location.calculation.is_some() {
            return Err(Error::InvalidFormat(
                "calculation-settings semantic and XML locations disagree".to_string(),
            ));
        }
        if let Some(error) = self.names_error {
            return Err(error);
        }
        let definitions = self.named.finish()?;
        validate_collection(&definitions)?;
        if let Some(error) = self.worksheet_error {
            return Err(error);
        }
        // The worksheet handler has already checked all character references
        // and balanced the element stack on this same resolved stream. Only
        // title/desc elements need the additional metadata checks. Look for
        // them even inside ignored subtrees so misplaced metadata still fails.
        let has_metadata = self.worksheet.has_table_metadata();
        let (mut sheets, worksheet_tolerance, columns) = self.worksheet.finish()?;
        if has_metadata {
            crate::worksheet::codec::apply_table_metadata(
                self.content_xml,
                &mut sheets,
                self.xml_limits,
            )?;
        }
        // Calculation settings precede the tables in `content.xml`, so this
        // keeps the report in discovery order.
        tolerance.append(&worksheet_tolerance);

        Ok((
            calculation,
            OpenOutputs {
                location,
                definitions,
                sheets,
                columns,
                tolerance,
            },
        ))
    }
}

#[cfg(test)]
mod tests {
    use super::{OpenOutputs, OpenParse};
    use litchi_core::{Error, Result};
    use litchi_odf_common::XmlStreamLimits;
    use std::io::Read as _;
    use std::path::{Path, PathBuf};

    const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    const TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    const DISAGREE: &str = "calculation-settings semantic and XML locations disagree";

    type Compared = (
        String,
        String,
        Vec<crate::model::names::Definition>,
        Vec<crate::worksheet::Sheet>,
    );

    /// The standalone calculation-settings parse under the historical
    /// envelope that the fused handler applies (64 MiB, depth 256, one
    /// million events, owner defaults elsewhere).
    fn calculation(xml: &str) -> Result<Option<litchi_odf_common::calculation::Settings>> {
        let owner = XmlStreamLimits::owner_default_value();
        let limits = XmlStreamLimits::new(
            64 * 1_048_576,
            256,
            1_000_000,
            owner.max_attributes(),
            owner.max_token_bytes(),
        )
        .and_then(|limits| {
            limits.namespace_limits(
                owner.max_namespace_scope_depth(),
                owner.max_namespace_declarations(),
                owner.max_namespace_bindings(),
                owner.max_namespace_bytes(),
                owner.max_namespace_prefix_bytes(),
                owner.max_namespace_uri_bytes(),
            )
        })?;
        litchi_odf_common::calculation::parse(xml, limits).map_err(Error::from)
    }

    /// The original sequential open passes with their exact error precedence.
    fn sequential(xml: &str) -> Result<Compared> {
        crate::authoring::validate_content_xml(xml)?;
        let calculation = calculation(xml)?;
        let location = crate::settings::codec::locate(xml)?;
        if calculation.is_some() != location.calculation.is_some() {
            return Err(Error::InvalidFormat(DISAGREE.to_string()));
        }
        let definitions = crate::codec::names::parse(xml)?;
        let sheets = crate::worksheet::codec::parse(xml)?;
        Ok((
            format!("{calculation:?}"),
            format!("{location:?}"),
            definitions,
            sheets,
        ))
    }

    /// The fused two-phase open parse with the same comparison projection.
    fn fused(xml: &str) -> Result<Compared> {
        compared(OpenParse::run(xml, XmlStreamLimits::owner_default_value())?)
    }

    fn compared(open: OpenParse<'_>) -> Result<Compared> {
        let (calculation, outputs) = open.finish()?;
        Ok((
            format!("{calculation:?}"),
            format!("{:?}", outputs.location),
            outputs.definitions,
            outputs.sheets,
        ))
    }

    fn assert_equivalent(label: &str, xml: &str) {
        let expected = sequential(xml).map_err(|error| error.to_string());
        let actual = fused(xml).map_err(|error| error.to_string());
        assert_eq!(expected, actual, "{label}: fused and sequential disagree");
        let package = OpenParse::run_package(xml)
            .and_then(compared)
            .map_err(|error| error.to_string());
        assert_eq!(
            expected, package,
            "{label}: package and sequential disagree"
        );
    }

    #[test]
    fn package_projection_matches_the_source_reader_on_repeated_tokens_and_fallbacks() {
        let cell = r#"<t:table-cell o:value-type="string"><p:p>A long paragraph keeps the repeated text and character references within the replay budget even for separate XML events. é&amp;<![CDATA[文]]>&#33;</p:p ></t:table-cell>"#;
        for cells in [
            cell.repeat(1200),
            format!("{}{}", "<t:table-column/>".repeat(5000), cell),
            format!("{cell}{}", cell.replace('é', "ü")),
            format!(r#"{cell}<t:table-cell xmlns:o="urn:other" o:value="2"/>{cell}"#),
            format!(r#"{cell}<!--{}-->{cell}"#, "x".repeat(300)),
            format!(
                "<t:table-cell><p:p>{}</p:p></t:table-cell>",
                "a".repeat(65536)
            ),
            format!(r#"{cell}<t:table-cell o:value="&unknown;"/>"#),
            format!(r#"{cell}<t:table-cell unbound:name="x"/><o:body/>"#),
            (1..=300)
                .map(|n| format!("<t:table-cell><p:p>{}</p:p></t:table-cell>", "b".repeat(n)))
                .collect(),
        ] {
            let xml = format!(
                r#"<o:document-content xmlns:o="{}" xmlns:t="{TABLE}" xmlns:p="{TEXT}"><o:body><o:spreadsheet><t:table t:name="Sheet"><t:table-row>{cells}</t:table-row></t:table></o:spreadsheet></o:body></o:document-content>"#,
                OFFICE.replace("office", "off&#105;ce")
            );
            let source = fused(&xml).map_err(|e| e.to_string());
            let package = OpenParse::run_package(&xml)
                .and_then(compared)
                .map_err(|e| e.to_string());
            assert_eq!(source, package);
        }
    }

    fn corpus_files() -> Vec<PathBuf> {
        let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
        let mut files = Vec::new();
        for base in [
            "test-data/odf",
            "test-data/odfdo",
            "test-data/odfpy",
            "test-data/libreoffice-core/sc/qa/unit/data/ods",
            "test-data/libreoffice-core/sc/qa/extras/testdocuments",
        ] {
            collect_ods(&root.join(base), &mut files);
        }
        files.sort();
        files
    }

    fn collect_ods(directory: &Path, files: &mut Vec<PathBuf>) {
        let Ok(entries) = std::fs::read_dir(directory) else {
            return;
        };
        for entry in entries.flatten() {
            let path = entry.path();
            if path.is_dir() {
                collect_ods(&path, files);
            } else if path.extension().is_some_and(|extension| extension == "ods") {
                files.push(path);
            }
        }
    }

    fn content_xml(path: &Path) -> Option<String> {
        let bytes = std::fs::read(path).ok()?;
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).ok()?;
        let mut entry = archive.by_name("content.xml").ok()?;
        let mut content = String::new();
        entry.read_to_string(&mut content).ok()?;
        Some(content)
    }

    #[test]
    fn fused_parse_matches_sequential_passes_on_ods_corpus() {
        let files = corpus_files();
        assert!(!files.is_empty(), "no .ods corpus fixtures discovered");
        let mut compared = 0usize;
        for path in &files {
            let Some(xml) = content_xml(path) else {
                continue;
            };
            assert_equivalent(&path.display().to_string(), &xml);
            compared += 1;
        }
        assert!(compared > 0, "no .ods corpus fixtures yielded content.xml");
    }

    #[test]
    fn fused_parse_matches_sequential_passes_on_minimal_document() {
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:calculation-settings table:case-sensitive="true"/><table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="string"><text:p>hi</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
        );
        let calculation = calculation(&xml).expect("minimal document parses");
        assert!(calculation.is_some(), "fixture must declare settings");
        assert_equivalent("minimal", &xml);
    }

    #[test]
    fn package_depth_refusal_precedes_recorded_handler_errors() {
        let limits = crate::authoring::content_limits().unwrap();
        let nesting = limits.max_depth();
        let xml = format!(
            r#"<o:document-content xmlns:o="{OFFICE}" xmlns:t="{TABLE}"><o:body><o:spreadsheet><t:table-row/>{}{}</o:spreadsheet></o:body></o:document-content>"#,
            "<child>".repeat(nesting),
            "</child>".repeat(nesting)
        );
        let expected = crate::authoring::validate_content_xml(&xml).unwrap_err();
        let actual = OpenParse::run(&xml, limits)
            .and_then(OpenParse::finish)
            .unwrap_err();
        assert!(matches!(actual, Error::ResourceLimit(_)));
        assert_eq!(actual.to_string(), expected.to_string());
    }

    #[test]
    fn table_metadata_respects_local_bindings_and_ignored_subtrees() {
        for children in [
            r#"<t:title>A&amp;B</t:title><t:desc/>"#,
            r#"<t:title/><t:title/>"#,
            r#"<t:table-row><t:desc/></t:table-row>"#,
            r#"<t:title xmlns:t="urn:foreign"/><t:title>Bound</t:title>"#,
        ] {
            let xml = format!(
                r#"<o:document-content xmlns:o="{OFFICE}" xmlns:t="{TABLE}"><o:body><o:spreadsheet><t:table t:name="Sheet">{children}</t:table></o:spreadsheet></o:body></o:document-content>"#
            );
            assert_equivalent(children, &xml);
        }
    }

    #[test]
    fn borrowed_events_reject_duplicate_and_invalid_cell_attributes() {
        for attributes in [
            r#"office:value="1" office:value="2""#,
            r#"office:value="&undefined;""#,
            r#"unbound:cell="bad""#,
        ] {
            let xml = format!(
                r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-row><table:table-cell {attributes}/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
            );
            assert!(fused(&xml).is_err());
            assert_equivalent("invalid cell attributes", &xml);
        }
    }

    #[test]
    fn validate_error_beats_semantic_parse() {
        // Two office:body elements fail content validation while the
        // duplicate calculation-settings would fail the semantic parse; the
        // content-validation pass runs first.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet><table:calculation-settings/><table:calculation-settings/></office:spreadsheet></office:body><office:body/></office:document-content>"#
        );
        let semantic = calculation(&xml).expect_err("semantic parse must fail on duplicates");
        assert_eq!(
            semantic.to_string(),
            "Invalid format: duplicate table:calculation-settings"
        );
        let fused = OpenParse::run(&xml, XmlStreamLimits::owner_default_value())
            .err()
            .expect("content validation must fail in run");
        assert_eq!(
            fused.to_string(),
            "Invalid format: ODS content.xml has more than one office:body"
        );
        assert_equivalent("validate-beats-semantic", &xml);
    }

    #[test]
    fn semantic_parse_beats_locate_error() {
        // Duplicate calculation-settings elements: content validation
        // accepts the structure, the semantic parse fails, and locate
        // reports its own duplicate; pass 2a is selected before locate.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet><table:calculation-settings/><table:calculation-settings/></office:spreadsheet></office:body></office:document-content>"#
        );
        crate::authoring::validate_content_xml(&xml).expect("structure is valid");
        let located = crate::settings::codec::locate(&xml).expect_err("locate must fail");
        assert_eq!(
            located.to_string(),
            "Invalid format: ODS content.xml has duplicate table:calculation-settings"
        );
        let fused = fused(&xml).expect_err("fused parse must fail");
        assert_eq!(
            fused.to_string(),
            "Invalid format: duplicate table:calculation-settings"
        );
        assert_equivalent("semantic-beats-locate", &xml);
    }

    #[test]
    fn locate_error_beats_names_error() {
        // An unknown calculation-settings attribute fails locate (content
        // validation and the semantic pass ignore it), and a nested
        // named-expressions host fails names.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet><table:calculation-settings table:bogus="1"/><table:named-expressions><table:named-expressions/></table:named-expressions></office:spreadsheet></office:body></office:document-content>"#
        );
        crate::authoring::validate_content_xml(&xml).expect("structure is valid");
        let calculation =
            calculation(&xml).expect("unknown attributes are inert to the semantic parse");
        assert!(calculation.is_some(), "fixture must declare settings");
        assert!(
            crate::codec::names::parse(&xml).is_err(),
            "names pass must fail on this fixture"
        );
        let fused = fused(&xml).expect_err("fused parse must fail");
        let located = crate::settings::codec::locate(&xml).expect_err("locate must fail");
        assert_eq!(fused.to_string(), located.to_string());
        assert!(fused.to_string().contains("unknown attribute"));
        assert_equivalent("locate-error-beats-names", &xml);
    }

    #[test]
    fn disagreement_beats_names_error() {
        // The calculation-settings element sits inside an office:text
        // sibling of the spreadsheet host: the semantic pass accepts it as a
        // document-body child while locate classifies the host as foreign,
        // and a nested named-expressions host fails names.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet><table:named-expressions><table:named-expressions/></table:named-expressions></office:spreadsheet><office:text><table:calculation-settings/></office:text></office:body></office:document-content>"#
        );
        crate::authoring::validate_content_xml(&xml).expect("structure is valid");
        let calculation = calculation(&xml).expect("sibling settings parse");
        assert!(calculation.is_some(), "fixture must disagree semantically");
        assert!(
            crate::codec::names::parse(&xml).is_err(),
            "names pass must fail on this fixture"
        );
        let fused = fused(&xml).expect_err("fused parse must fail");
        assert_eq!(fused.to_string(), format!("Invalid format: {DISAGREE}"));
        assert_equivalent("disagreement-beats-names", &xml);
    }

    #[test]
    fn structural_errors_after_names_win_over_catalog_errors() {
        let entries =
            r#"<t:named-range t:name="A" t:cell-range-address="A.A1:A.B1"/>"#.repeat(1000);
        for tail in ["", "<o:body/>", "<unexpected></other>", "&bad;"] {
            let xml = format!(
                r#"<o:document-content xmlns:o="{OFFICE}" xmlns:t="{TABLE}"><o:body><o:spreadsheet><t:named-expressions>{entries}</t:named-expressions>{tail}"#
            );
            let expected = crate::authoring::validate_content_xml(&xml).unwrap_err();
            let error = OpenParse::run_package(&xml).err().unwrap();
            assert_eq!(error.to_string(), expected.to_string());
        }
    }

    #[test]
    fn many_sheet_hosts_and_empty_catalogs_admit_early_with_the_same_results() {
        let tables = r#"<t:table t:name="T"><t:named-expressions/></t:table><t:table t:name="E"/>"#
            .repeat(700);
        let catalogs = "<t:named-expressions/>".repeat(1100);
        let named = r#"<t:named-expressions><t:named-range t:name="A" t:cell-range-address="T.A1:T.B1"/></t:named-expressions>"#;
        let open = format!(
            r#"<o:document-content xmlns:o="{OFFICE}" xmlns:t="{TABLE}"><o:body><o:spreadsheet>"#
        );
        for body in [
            format!("{tables}{named}"),
            format!("{catalogs}{named}"),
            format!(r#"{tables}<t:table t:name="X"><t:named-expressions/>{catalogs}</t:table>"#),
        ] {
            let xml = format!("{open}{body}</o:spreadsheet></o:body></o:document-content>");
            assert_equivalent("many-hosts", &xml);
            for cut in [format!("{open}{body}"), format!("{open}{body}<o:body/>")] {
                let expected = crate::authoring::validate_content_xml(&cut).unwrap_err();
                let error = OpenParse::run_package(&cut).err().unwrap();
                assert_eq!(error.to_string(), expected.to_string());
            }
        }
        // Without a table name, the scope error still wins after admission.
        let unnamed = format!(
            "{open}{}<t:table><t:named-expressions/></t:table></o:spreadsheet></o:body></o:document-content>",
            "<t:table t:name=\"T\"/>".repeat(1100)
        );
        assert_equivalent("many-hosts-unnamed", &unnamed);
    }

    #[test]
    fn a_full_recording_admits_and_reads_the_rest_directly() {
        let cell = r#"<t:table-cell o:value-type="string"><p:p>text</p:p></t:table-cell>"#;
        let open = format!(
            r#"<o:document-content xmlns:o="{OFFICE}" xmlns:t="{TABLE}" xmlns:p="{TEXT}"><o:body><o:spreadsheet><t:table t:name="S">"#
        );
        for body in [
            format!(
                "<t:table-row>{cell}{}{cell}</t:table-row>",
                "<t:table-cell/>".repeat(4000)
            ),
            format!(
                "{}<t:table-row>{cell}</t:table-row>",
                "<t:table-column/>".repeat(1100)
            ),
            format!(
                "<t:table-row><t:table-cell><p:p>xmlns</p:p></t:table-cell>{}{cell}</t:table-row>",
                "<t:table-cell/>".repeat(4000)
            ),
        ] {
            let xml =
                format!("{open}{body}</t:table></o:spreadsheet></o:body></o:document-content>");
            let source = fused(&xml).map_err(|e| e.to_string());
            assert!(source.is_ok());
            let package = OpenParse::run_package(&xml)
                .and_then(compared)
                .map_err(|e| e.to_string());
            assert_eq!(source, package);
            for cut in [format!("{open}{body}"), format!("{open}{body}<o:body/>")] {
                let expected = crate::authoring::validate_content_xml(&cut).unwrap_err();
                let error = OpenParse::run_package(&cut).err().unwrap();
                assert_eq!(error.to_string(), expected.to_string());
            }
        }
    }

    #[test]
    fn names_error_beats_worksheet_error() {
        // A nested named-expressions host fails names, and the stray empty
        // table row fails the worksheet pass; locate accepts the document.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet><table:named-expressions><table:named-expressions/></table:named-expressions><table:table-row/></office:spreadsheet></office:body></office:document-content>"#
        );
        let fused = fused(&xml).expect_err("fused parse must fail");
        assert_eq!(
            fused.to_string(),
            "Invalid format: nested table:named-expressions element"
        );
        assert_equivalent("names-error-beats-worksheet", &xml);
    }

    /// Build a document with a comment padding it past the named-definition
    /// 16 MiB size limit, with `tail` appended inside `office:body`.
    fn oversized_xml(tail: &str) -> String {
        let padding = "x".repeat(17 * 1024 * 1024);
        format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><!--{padding}-->{tail}</office:body></office:document-content>"#
        )
    }

    /// Build a document padded past the calculation-settings 64 MiB size
    /// limit but under the content-validation 256 MiB limit.
    fn past_calculation_limit_xml(tail: &str) -> String {
        let padding = "x".repeat(65 * 1024 * 1024);
        format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><!--{padding}-->{tail}</office:body></office:document-content>"#
        )
    }

    #[test]
    fn calculation_size_limit_beats_later_passes() {
        // Over the calculation-settings size limit but otherwise
        // well-formed: pass 2a's size error surfaces at its original
        // position, ahead of the locate/names/worksheet results (whose own
        // size limits also trip but lose the selection).
        let xml = past_calculation_limit_xml(r#"<office:spreadsheet/>"#);
        crate::authoring::validate_content_xml(&xml).expect("structure is valid");
        let semantic = calculation(&xml).expect_err("semantic size check must fail");
        let fused = fused(&xml).expect_err("fused parse must fail");
        assert_eq!(fused.to_string(), semantic.to_string());
        let Error::ResourceLimit(limit) = &fused else {
            panic!("calculation size refusal is not a typed limit: {fused}");
        };
        assert_eq!(limit.scope.as_ref(), "ODF raw XML input bytes");
        assert_eq!(limit.observed, xml.len() as u64);
        assert_eq!(limit.limit, 64 * 1_048_576);
        assert_equivalent("calculation-size-limit", &xml);
    }

    #[test]
    fn owner_default_keeps_large_tokens_but_explicit_token_policy_is_exact() {
        let padding = "x".repeat(64 * 1024 + 1);
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}"><office:body><!--{padding}--><office:spreadsheet/></office:body></office:document-content>"#
        );

        // The owner ingress profile follows the established content-member
        // envelope, so the raw reader does not narrow a legal comment before
        // the format handler sees it.
        OpenParse::run(&xml, XmlStreamLimits::owner_default_value())
            .and_then(OpenParse::finish)
            .expect("the owner default admits the historical token envelope");

        // A caller-selected raw policy remains authoritative.  This is a
        // typed raw-token refusal, rather than a generic ODS format error.
        let strict =
            XmlStreamLimits::new(256 * 1024 * 1024, 4_096, 4_000_000, 1_000_000, 64 * 1024)
                .expect("strict token policy is finite");
        let result = OpenParse::run(&xml, strict);
        assert!(result.is_err(), "strict token policy must refuse");
        let error = match result {
            Err(error) => error,
            Ok(_) => return,
        };
        assert!(matches!(
            error,
            Error::ResourceLimit(limit)
                if limit.resource == litchi_core::Resource::Memory
                    && limit.scope.as_ref() == "ODF raw XML token bytes"
                    && limit.observed > 64 * 1024
                    && limit.limit == 64 * 1024
        ));
    }

    #[test]
    fn locate_error_beats_names_size_limit() {
        // Over the named-definition size limit AND with a
        // calculation-settings attribute locate rejects: the sequential
        // passes report the locate failure because it runs before the
        // named-definition size check.
        let xml = oversized_xml(
            r#"<office:spreadsheet><table:calculation-settings table:bogus="1"/></office:spreadsheet>"#,
        );
        crate::authoring::validate_content_xml(&xml).expect("structure is valid");
        let calculation =
            calculation(&xml).expect("unknown attributes are inert to the semantic parse");
        assert!(calculation.is_some(), "fixture must declare settings");
        let fused = fused(&xml).expect_err("fused parse must fail");
        assert!(
            fused.to_string().contains("unknown attribute"),
            "unexpected error: {fused}"
        );
        assert_equivalent("locate-error-beats-names-size", &xml);
    }

    #[test]
    fn names_size_limit_beats_worksheet_pass() {
        // Over the named-definition size limit but otherwise well-formed: the
        // named-definition size error surfaces at its original position.
        let xml = oversized_xml(r#"<office:spreadsheet/>"#);
        let fused = fused(&xml).expect_err("fused parse must fail");
        assert_eq!(
            fused.to_string(),
            "Invalid format: ODS content.xml exceeds the mutation limit"
        );
        assert_equivalent("names-size-limit", &xml);
    }

    #[test]
    fn malformed_xml_reports_the_validate_mapping() {
        // The read failure mapping belongs to the first still-active pass;
        // with every handler active that is the content-validation mapping
        // (the same "invalid ODS content.xml: ..." string locate uses).
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}"><office:body></office:document-content>"#
        );
        let fused = fused(&xml).expect_err("fused parse must fail");
        let validated =
            crate::authoring::validate_content_xml(&xml).expect_err("validate must fail");
        assert_eq!(fused.to_string(), validated.to_string());
        assert!(
            fused
                .to_string()
                .starts_with("Invalid format: invalid ODS content.xml: ")
        );
    }

    #[test]
    fn standalone_shells_match_their_handlers() {
        // The thin standalone shells drive the same handlers as the fused
        // driver, so pin shell behavior against direct handler use here.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" xmlns:text="{TEXT}"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="1.5"><text:p>1.5</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
        );
        crate::authoring::validate_content_xml(&xml).expect("validate shell");
        let located = crate::settings::codec::locate(&xml).expect("locate shell");
        assert!(located.calculation.is_none());
        let definitions = crate::codec::names::parse(&xml).expect("names shell");
        assert!(definitions.is_empty());
        let sheets = crate::worksheet::codec::parse(&xml).expect("worksheet shell");
        assert_eq!(sheets.len(), 1);
        assert_equivalent("shells", &xml);
    }

    #[test]
    fn open_outputs_are_constructible_for_debug() {
        // Keep the output projection shape exercised outside the driver.
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}"><office:body><office:spreadsheet/></office:body></office:document-content>"#
        );
        let (calculation, outputs): (_, OpenOutputs) =
            OpenParse::run(&xml, XmlStreamLimits::owner_default_value())
                .and_then(OpenParse::finish)
                .expect("fused parse");
        assert!(calculation.is_none());
        assert!(outputs.definitions.is_empty());
        assert!(outputs.sheets.is_empty());
        assert!(outputs.location.calculation.is_none());
    }
}
