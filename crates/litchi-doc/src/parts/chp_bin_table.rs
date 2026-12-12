use super::bin_table::{BinRun, FormatCache, normalize};
use super::chp::{CharacterProperties, CharacterSource};
use super::fkp::{ChpxFkp, FkpEntryRef};
use super::piece_table::PieceTable;
/// `CHPBinTable` (Character Property Bin Table) parser.
///
/// Based on Apache POI's `CHPBinTable` class.
/// This handles the two-level structure of character properties in DOC files:
/// 1. `PlcfBteChpx`: Contains BTE entries with page numbers
/// 2. CHPXFKP pages: 512-byte pages containing actual character runs
///
/// References:
/// - org.apache.poi.hwpf.model.CHPBinTable
/// - org.apache.poi.hwpf.model.CHPFormattedDiskPage
/// - [MS-DOC] 2.8.5 `PlcfBteChpx`
use crate::leniency::{ChpDefect, ToleranceReport};
use litchi_core::binary::read_u32_le;
use std::sync::{Arc, OnceLock};

/// A character run with properties.
///
/// Represents a contiguous range of text with the same formatting.
#[derive(Debug, Clone)]
pub struct CharacterRun {
    /// Start character position
    pub start_cp: u32,
    /// End character position
    pub end_cp: u32,
    /// Character properties
    pub properties: CharacterProperties,
    /// Direct CHPX followed by piece modifiers, retained for style cascading.
    #[allow(
        dead_code,
        reason = "the public owned run retains this field for Debug and Clone"
    )]
    pub(crate) direct_grpprl: Vec<u8>,
}

#[derive(Debug, Default)]
pub(crate) struct CharacterFormat {
    pub(crate) properties: Arc<CharacterProperties>,
    pub(crate) source: CharacterSource,
    /// A successfully decoded group without a character-style switch.
    pub(crate) direct_only: bool,
    pub(crate) project_inline: bool,
    /// One paragraph-style cascade shared by runs with the same direct CHPX.
    pub(crate) styled: OnceLock<(Arc<[u8]>, ResolvedCharacterFormat)>,
    pub(crate) direct_grpprl: Vec<u8>,
}
#[derive(Debug, Clone)]
pub(crate) struct ResolvedCharacterFormat {
    pub(crate) properties: Arc<CharacterProperties>,
    pub(crate) source: CharacterSource,
}

type StoredRun = BinRun<Arc<CharacterFormat>>;

/// `CHPBinTable` - manages character property bin table.
///
/// Based on Apache POI's `CHPBinTable`.
#[derive(Debug)]
pub struct ChpBinTable {
    /// All character runs extracted from FKP pages
    runs: Vec<StoredRun>,
    owned_runs: OnceLock<Vec<CharacterRun>>,
    /// Word-compatible repairs applied while the runs were parsed.
    tolerance: ToleranceReport,
}

impl ChpBinTable {
    /// Parse `CHPBinTable` from `PlcfBteChpx` data.
    ///
    /// # Arguments
    ///
    /// * `plcf_bte_chpx_data` - The `PlcfBteChpx` data from table stream
    /// * `word_document` - The `WordDocument` stream (FKP pages are stored here!)
    /// * `piece_table` - The piece table for FC-to-CP conversion
    ///
    /// # Returns
    ///
    /// Parsed `CHPBinTable` or None if invalid
    #[must_use]
    pub fn parse(
        plcf_bte_chpx_data: &[u8],
        word_document: &[u8],
        piece_table: &PieceTable,
    ) -> Option<Self> {
        // PlcfBteChpx structure:
        // - Array of FC positions (4 bytes each, n+1 entries)
        // - Array of PnBteChpx structures (4 bytes each, n entries)
        //
        // Each PnBteChpx contains:
        // - pn (PN): Page number (offset / 512) of CHPXFKP page

        if plcf_bte_chpx_data.len() < 12 || !(plcf_bte_chpx_data.len() - 4).is_multiple_of(8) {
            return None;
        }

        // Calculate number of BTE entries
        // PlcfBteChpx structure: array of (n+1) FCs followed by n PnFkpChpx structures
        // Each FC is 4 bytes, each PnFkpChpx is 4 bytes
        // Size = (n+1)*4 + n*4 = 8n + 4
        // So n = (size - 4) / 8
        let n = (plcf_bte_chpx_data.len() - 4) / 8;

        // Parsing PlcfBteChpx with n BTE entries
        // Pre-allocate: estimate ~10 runs per FKP page (conservative estimate)
        let estimated_runs = n.saturating_mul(10);
        let mut all_runs = Vec::with_capacity(estimated_runs);
        let mut tolerance = ToleranceReport::default();
        let mut formats = FormatCache::new();

        // Parse each BTE entry
        for i in 0..n {
            // Read PN from PnFkpChpx array (starts after FC array)
            let pn_offset = (n + 1) * 4 + i * 4;
            if pn_offset + 4 > plcf_bte_chpx_data.len() {
                continue;
            }

            let pn_raw = read_u32_le(plcf_bte_chpx_data, pn_offset).unwrap_or(0);

            // PnFkpChpx structure (from [MS-DOC]):
            // - Bits 0-21 (22 bits): pn (Page Number)
            // - Bits 22-31 (10 bits): unused (MUST be ignored)
            // The ChpxFkp structure begins at offset pn * 512 in WordDocument stream
            let pn = pn_raw & 0x3FFFFF; // Mask to get 22-bit page number

            // PN (Page Number) format:
            // pageOffset = 512 * pn
            // FKP pages are stored in the WordDocument stream, not table stream!
            if pn == 0 {
                // Invalid PN - skip this entry
                continue;
            }

            let page_offset = (pn as usize) * 512;

            if page_offset + 512 > word_document.len() {
                // Page offset exceeds document size - skip
                continue;
            }

            // Extract the 512-byte FKP page from WordDocument stream
            let fkp_page = &word_document[page_offset..page_offset + 512];

            // Parse CHPX FKP
            if let Some(fkp) = ChpxFkp::parse_entries::<FkpEntryRef<'_>>(fkp_page) {
                let mut page_formats = [const { None }; 256];
                for entry in fkp {
                    piece_table.visit_cp_ranges(
                        entry.fc,
                        entry.end_fc,
                        |start_cp, end_cp, piece_modifier| {
                            let format = formats.resolve(
                                &mut page_formats[usize::from(entry.slot)],
                                entry.grpprl,
                                piece_modifier,
                                || {
                                    let (format, clean) = Self::parse_chpx(
                                        entry.grpprl,
                                        piece_modifier,
                                        i,
                                        &mut tolerance,
                                    );
                                    (Arc::new(format), clean)
                                },
                            );
                            all_runs.push(BinRun {
                                start_cp,
                                end_cp,
                                format,
                                height: (),
                            });
                        },
                    );
                }
            }
        }

        normalize(&mut all_runs);
        Some(Self {
            runs: all_runs,
            owned_runs: OnceLock::new(),
            tolerance,
        })
    }

    /// Parse CHPX data (grpprl) into `CharacterProperties`.
    ///
    /// Delegates to `CharacterProperties::from_sprm` for consistent behavior
    /// with the full SPRM parser (handles `is_spec`, `is_obj`, `is_data` flags correctly).
    #[inline]
    ///
    /// A run whose grpprl cannot be decoded reads with default character
    /// properties and records [`ChpDefect::Run`] against its bin-table page;
    /// operand repairs inside a run are recorded only when the run is kept.
    fn parse_chpx(
        grpprl: &[u8],
        piece_modifier: &[u8],
        page_index: usize,
        tolerance: &mut ToleranceReport,
    ) -> (CharacterFormat, bool) {
        if grpprl.is_empty() && piece_modifier.is_empty() {
            return (
                CharacterFormat {
                    direct_only: true,
                    ..Default::default()
                },
                true,
            );
        }

        let direct = [grpprl, piece_modifier].concat();

        // Use the complete SPRM parser from CharacterProperties
        // This ensures all flags (is_spec, is_obj, is_data, etc.) are set correctly
        let mut run_repairs = ToleranceReport::default();
        let (properties, source, clean, direct_only, project_inline) =
            match CharacterProperties::decode_chpx(&direct, &mut run_repairs) {
                Ok((properties, source, selects_style, project_inline)) => {
                    tolerance.append(&run_repairs);
                    (
                        properties,
                        source,
                        run_repairs.is_clean(),
                        !selects_style,
                        project_inline,
                    )
                },
                Err(_) => {
                    tolerance.record(
                        ChpDefect::Run,
                        u16::try_from(page_index).unwrap_or(u16::MAX),
                    );
                    (
                        CharacterProperties::default(),
                        CharacterSource::default(),
                        false,
                        false,
                        false,
                    )
                },
            };
        (
            CharacterFormat {
                properties: Arc::new(properties),
                source,
                direct_only,
                project_inline,
                styled: OnceLock::new(),
                direct_grpprl: direct,
            },
            clean,
        )
    }

    /// Word-compatible repairs applied while the CHPX runs were parsed.
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance
    }

    /// Get all character runs. The first call materializes the owned records
    /// and their property values.
    #[inline]
    #[must_use]
    pub fn runs(&self) -> &[CharacterRun] {
        self.owned_runs.get_or_init(|| {
            self.runs
                .iter()
                .map(|r| CharacterRun {
                    start_cp: r.start_cp,
                    end_cp: r.end_cp,
                    properties: r.properties.as_ref().clone(),
                    direct_grpprl: r.direct_grpprl.clone(),
                })
                .collect()
        })
    }

    pub(crate) fn stored_runs(&self) -> &[StoredRun] {
        &self.runs
    }

    pub(crate) fn stored_runs_in_range(&self, start_cp: u32, end_cp: u32) -> &[StoredRun] {
        let first = self.runs.partition_point(|run| run.end_cp <= start_cp);
        let rest = &self.runs[first..];
        &rest[..rest.partition_point(|run| run.start_cp < end_cp)]
    }

    /// Find runs that overlap with a character position range.
    ///
    /// The iterator borrows the slice materialized by [`Self::runs`].
    /// Subsequent range queries reuse that slice.
    pub fn runs_in_range(&self, start_cp: u32, end_cp: u32) -> impl Iterator<Item = &CharacterRun> {
        // Parsing sorts starts and normalizes overlaps, so retained end positions are
        // strictly increasing too. Skip every run ending before the query in O(log n),
        // then stop as soon as starts can no longer overlap [start_cp, end_cp).
        let runs = self.runs();
        let first = runs.partition_point(|run| run.end_cp <= start_cp);
        runs[first..]
            .iter()
            .take_while(move |run| run.start_cp < end_cp)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn table(ranges: &[(u32, u32)]) -> ChpBinTable {
        ChpBinTable {
            runs: ranges
                .iter()
                .map(|&(start_cp, end_cp)| BinRun {
                    start_cp,
                    end_cp,
                    format: Default::default(),
                    height: (),
                })
                .collect(),
            owned_runs: OnceLock::new(),
            tolerance: ToleranceReport::default(),
        }
    }

    #[test]
    fn repeated_fkp_bytes_share_properties_until_an_owned_run_is_requested() {
        let mut clx = vec![2, 16, 0, 0, 0];
        clx.extend_from_slice(&0u32.to_le_bytes());
        clx.extend_from_slice(&10u32.to_le_bytes());
        clx.extend_from_slice(&[0; 8]);
        let pieces = PieceTable::parse(&clx).unwrap();
        let mut word = vec![0; 1024];
        let page = &mut word[512..];
        page[4..8].copy_from_slice(&10u32.to_le_bytes());
        page[8..12].copy_from_slice(&20u32.to_le_bytes());
        page[12..14].fill(125);
        page[250..254].copy_from_slice(&[3, 0x35, 0x08, 1]);
        page[511] = 2;
        let table =
            ChpBinTable::parse(&[0, 0, 0, 0, 20, 0, 0, 0, 1, 0, 0, 0], &word, &pieces).unwrap();
        let runs = table.stored_runs_in_range(0, 10);
        assert!(Arc::ptr_eq(&runs[0].format, &runs[1].format));
        assert!(table.owned_runs.get().is_none());
        let mut owned = table.runs()[0].clone();
        owned.properties.is_bold = Some(false);
        assert_ne!(owned.properties.is_bold, table.runs()[0].properties.is_bold);
        assert_eq!(table.runs()[1].properties.is_bold, Some(true));
    }

    fn indexed_ranges(table: &ChpBinTable, start_cp: u32, end_cp: u32) -> Vec<(u32, u32)> {
        table
            .runs_in_range(start_cp, end_cp)
            .map(|run| (run.start_cp, run.end_cp))
            .collect()
    }

    fn scalar_ranges(table: &ChpBinTable, start_cp: u32, end_cp: u32) -> Vec<(u32, u32)> {
        table
            .runs()
            .iter()
            .filter(|run| run.end_cp > start_cp && run.start_cp < end_cp)
            .map(|run| (run.start_cp, run.end_cp))
            .collect()
    }

    #[test]
    fn indexed_range_query_matches_scalar_overlap_boundaries() {
        let cases = [
            table(&[]),
            table(&[(0, 1)]),
            table(&[(0, 5), (5, 10), (20, 30), (31, u32::MAX)]),
            table(&[(0, 1), (2, 3), (4, 5), (6, 7), (8, 9)]),
        ];
        let queries = [
            (0, 0),
            (0, 1),
            (1, 1),
            (1, 5),
            (5, 10),
            (10, 5),
            (10, 20),
            (20, 21),
            (30, 31),
            (31, u32::MAX),
            (u32::MAX, u32::MAX),
            (0, u32::MAX),
        ];

        for table in &cases {
            for &(start_cp, end_cp) in &queries {
                assert_eq!(
                    indexed_ranges(table, start_cp, end_cp),
                    scalar_ranges(table, start_cp, end_cp),
                    "query [{start_cp}, {end_cp})"
                );
            }
        }
    }

    #[test]
    fn indexed_range_query_preserves_run_identity_and_order() {
        let table = table(&[(0, 3), (3, 8), (12, 18), (18, 21)]);
        let indexed: Vec<_> = table.runs_in_range(2, 19).collect();
        let scalar: Vec<_> = table
            .runs()
            .iter()
            .filter(|run| run.end_cp > 2 && run.start_cp < 19)
            .collect();

        assert_eq!(indexed.len(), scalar.len());
        assert!(
            indexed
                .iter()
                .zip(scalar)
                .all(|(indexed, scalar)| std::ptr::eq(*indexed, scalar))
        );
    }
}
