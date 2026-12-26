use std::{error::Error, fs, path::Path};

use sha2::{Digest, Sha256};

use super::super::production_codec_guard::source::{
    FORBIDDEN_BUFFA_OWNERSHIP_MARKERS, FORBIDDEN_MESSAGE_MARKERS, production_codec_source,
};

pub(super) fn enforce_projection_schema_ratchets(
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Every derived schema is compiled in isolation.  Keep the complete
    // source inventory, byte width, and digest explicit so a new field,
    // imported closure, or unreviewed projection file cannot silently widen a
    // lazy ingress boundary while remaining under a per-generator budget.
    const EXPECTED_PROJECTIONS: &[(&str, usize, &str)] = &[
        (
            "TSPArchiveHeaderProjection.proto",
            2006,
            "ec8e98a6b369f7391b8e908a72bebce062215d103e321767a39ad34e854fcb14",
        ),
        (
            "TSPDataReferenceProjection.proto",
            275,
            "a19e934a76924af3268fad0ac87e07ad9c3abd5e17c3bc4d0bfec56d2ec8c90a",
        ),
        (
            "TSSThemeArchiveProjection.proto",
            831,
            "b6fb2c3664913adf7ffe1befa681a1115235a77e582915432ce4d8e0b49d1b09",
        ),
        (
            "KNDocumentArchive.proto",
            844,
            "d4dba9f6a73a35531e9c8bb9731504891000d415bb981b74f783710998630236",
        ),
        (
            "KNMovieCaptionArchive.proto",
            330,
            "9cd1e92b3a0c41a3d3431c26ece99496dd2fac4e1d8eca460758adc3a437b646",
        ),
        (
            "KNMovieGeometryArchive.proto",
            503,
            "63e1be8a4d18de6fccb3c5760332109416f8d827455ce6260c900d41b69f0ae2",
        ),
        (
            "KNMoviePropertiesArchive.proto",
            577,
            "3945a92dcc3f25333d6375eb68aaaf762ea00141cfd9055f71bf65cfb4f12b02",
        ),
        (
            "KNPlaceholderTextOwnerArchive.proto",
            1108,
            "2f076952a2f963ab9fa410f2625f3eac7f5ee1f26f5b1c49f833266016f13d8c",
        ),
        (
            "KNShowArchive.proto",
            1682,
            "06641b66f5bc7c137578a29ff16e43167a6e307fe13159b07538a99e49c96d56",
        ),
        (
            "KNThemeArchiveProjection.proto",
            1116,
            "98d2406a28981181d657554b11e366b48ca733b92731e52c3acb5f0298e2ccce",
        ),
        (
            "KNSlideNumberArchive.proto",
            767,
            "0467ffa978c763fb10bf9de2097eaad354eedef61714ee4707a2e1355bc4b607",
        ),
        (
            "KNSlideTransitionArchive.proto",
            2347,
            "7a74d790563b72453833a73fa7352b0a796ba11a8b87f9c7665897b9ce3a28e0",
        ),
        (
            "KNSlideBackgroundArchive.proto",
            967,
            "6ff880181cbc9860a1d86e343c28d35d843dd3489f0c419d1d31dae93da1c7e0",
        ),
        (
            "KNSoundtrackSettingsArchive.proto",
            338,
            "7c64e558e49c485272e1c878aa93571e516a4a7730e6de945f72998829e4f2d2",
        ),
        (
            "KNSpeakerNotesArchive.proto",
            1402,
            "20500304a527d8c0531148217c3302b36eb2cee7a48d7a90533130f9a70acd77",
        ),
        (
            "KNSlideDrawableOrderArchive.proto",
            995,
            "634a8bf55f4fdab61a87c78a57acae39c8db230d680f6bd84254ce7de6e9c867",
        ),
        (
            "TNNumbersNamesArchive.proto",
            910,
            "348c2e554240f1f2800fb283bb62e025897ed5c45c720550844a83d796126e93",
        ),
        (
            "TNNumbersSheetReferenceArchive.proto",
            280,
            "5ea19e0ad657c4367b1974d0730d1ea0a75602d4e38d2da4dfeb67b1ac753436",
        ),
        (
            "TPDrawableOrderReferenceArchive.proto",
            287,
            "770783bc3a39d2c11cecd6a8774dd9aee6aa24bd781ebc36968271c862460787",
        ),
        (
            "TPDocumentBodyArchive.proto",
            2600,
            "3461ea3c1165a3fd82fba1aebbcd239a604dd56e8ea1052014e59900a3db0d7b",
        ),
        (
            "TPMovieCaptionArchive.proto",
            1055,
            "c1c8f7131f4362794811e0ce396769a37c61175d10befb63886b4a76109c6e7c",
        ),
        (
            "TPSectionArchive.proto",
            1653,
            "4f284cd2403ade092ae8e8105924e15c34f69e203307fd0aabc90e5d705041d7",
        ),
        (
            "TPSectionBackgroundArchive.proto",
            783,
            "0a6f03a7046c285e431953b8752096a1f0117206724b561da294c64092aa9cfc",
        ),
        (
            "TSCEFormulaArchive.proto",
            2651,
            "ea5986ce3394c6300f4e6a9e3508b0aeaff27ca0172bf94445ce605d2e955dc7",
        ),
        (
            "TSCETableCellDependenciesArchive.proto",
            3257,
            "b1ec4313ee2c0012f0441829de19662567457ea9b445dc557fc6354c7abfe533",
        ),
        (
            "TSCHChartCaptionArchive.proto",
            546,
            "caa27f6d9eaab23e7eb33d48744c205cf38629765be97b7f135ceb9edab04d12",
        ),
        (
            "TSCHChartTitleArchive.proto",
            526,
            "8faaf5b5fd30a2a73e34e73aa003cff591c4f2aa3e32dfca58cc1c5fce09f10a",
        ),
        (
            "TSCHChartMetadataArchive.proto",
            1346,
            "afc942459e9e469a9c10fa8790fcc2740cf8d5587cdfb8e75ddd497a4c61ae7c",
        ),
        (
            "TSCHChartDataArchive.proto",
            597,
            "479beeca75235b729119e5df39a210cd2f90ccdcab4a3ca1c4190ac6c9d197a3",
        ),
        (
            "TSCHChartLegendArchive.proto",
            440,
            "8c81e0862ee6f01742f1689207b81cc8ccc0ea37f027b338dc86996b1d9a92ba",
        ),
        (
            "TSCHChartArrangementArchive.proto",
            526,
            "bd6f3bb383ae48ab1884fc3559f003915ade36063b07bba71cb1125519da76b4",
        ),
        (
            "TSCHChartAxisTitleArchive.proto",
            630,
            "3ef9edf45976054285d35708198d42440a9fd38eb5eca7e5d57561afc156c0f5",
        ),
        (
            "TSCHChartAxisValueSettingsArchive.proto",
            1115,
            "cef1a983d4262d0d16acdbb37a5fed00e06f15cf156c4a98093651082b8a1174",
        ),
        (
            "TSDCommentStorageArchive.proto",
            1173,
            "396d98fd78f6a417a57af4a1e7f3830362e3174753687aef2fe49aaf7a88087d",
        ),
        (
            "TSKAnnotationAuthorProjection.proto",
            1135,
            "9278faa77786d60fb25867f2871c846c2bb92fba286524837bc5afd9fae8e66d",
        ),
        (
            "TSDDrawableParentArchive.proto",
            411,
            "55c88e34fb819fd629da76c77b6875ab0c2898b29433ffc75843b7be7b4adb11",
        ),
        (
            "TSDDrawableContainerArchive.proto",
            701,
            "4249f536263737ab8a5d7043dbd4cc25aab954bcaeff90d510386f6e9831a699",
        ),
        (
            "TSDKeynoteMediaCreationArchive.proto",
            2320,
            "b7123341bc1a5500152d209ea6d505fefa8f7f99ab69e5914f87adf342b8b0fa",
        ),
        (
            "TSDKeynoteShapeCreationArchive.proto",
            2710,
            "043f10b67812c842ead0510ab2df84ec781f531d42c241a05a3753d06f7f035d",
        ),
        (
            "KNKeynoteBuildCreationArchive.proto",
            1841,
            "2cb1528e4787e3a5e645796e1aa68d5b648a4f719c4d0d898dd79b0385b7ae23",
        ),
        (
            "TSDMovieAudioFlagArchive.proto",
            287,
            "2bcd9bd1076612f32ed09bafbbb0a0ce6b3ff804e16dd9478444308d7468cda4",
        ),
        (
            "TSDMoviePlaybackArchive.proto",
            598,
            "b42ebea4039c7bee3d049de00b2b7a997b6c8e5d18851aa8c6a916eb9a7986f5",
        ),
        (
            "TSDImageAdjustmentsArchive.proto",
            562,
            "d6414c6f5a1259afa01e432865b1ac964ccc638c63d41b1f671827dd085a6136",
        ),
        (
            "TSPPackageMetadataArchive.proto",
            927,
            "cbfdc5b57d0b09153a7fa083f2557bff305aa7463375173cf4fd1eb75f52fced",
        ),
        (
            "KNMediaLifecycleArchive.proto",
            1523,
            "3aaf5292d6ce41859188d13d4fdd8ed7c697ac8b59f231f8480cc159db453adc",
        ),
        (
            "TSPPackageMetadataMediaArchive.proto",
            1205,
            "628a59003db0c571772749a98e8a2293a683c4ba4b0161f82ac1492190672bca",
        ),
        (
            "TSTGroupNodeCategoryArchive.proto",
            1196,
            "3f2a9a2d2f53d6cd9f6496899f356f53cb507122c71da8dfc82acf57b5735f40",
        ),
        (
            "TSTTableCellStorageArchive.proto",
            3641,
            "17d1cd1afd6f59c46d29f2c481744ead27568ffe937a2b9d9633ce376cb754c9",
        ),
        (
            "TSTTablePhysicalSortArchive.proto",
            1532,
            "962b09a3649c41c80f508a98c1f4a49ba4363eef0a5f2a234f0927d75e3cda07",
        ),
        (
            "TSTTableCellPopUpMenuArchive.proto",
            1499,
            "1f12a6fecff8262e107e613489a3a33c800f54a0a12618ed76279b768f6eb4c9",
        ),
        (
            "TSTTableCellCurrencyFormatArchive.proto",
            641,
            "4ef644e216db906924e7ea1cc6af3a16b1441ddcc707b25a019752667eb95149",
        ),
        (
            "TSTTableCellCustomFormatArchive.proto",
            1689,
            "313411278103bc00da1d8de9e8837540a746d9f360f2f4a24ffdf1d3e7c94dde",
        ),
        (
            "TSTTableCellFractionFormatArchive.proto",
            534,
            "1589841fb465e50cdeab485b01b8177a0e0c95239d30da7dce5c013e6f5c4f8f",
        ),
        (
            "TSTTableCellTextFormatArchive.proto",
            542,
            "ad88c732d8c7ba3ebc7303e6fb8af739cd19ab6a885bdc6f4f31af3d57ad28bb",
        ),
        (
            "TSTTableCellDateTimeFormatArchive.proto",
            501,
            "108e057fc1db2d181c223aaa3b6e5d6b222d7acd69478cd77163e445be8e776a",
        ),
        (
            "TSTTableCellDurationFormatArchive.proto",
            624,
            "db2ca567faa7cefae63c48aacf29cb630bc634bb577bb92a0c60f6e855439583",
        ),
        (
            "TSTTableHeaderSettingsArchive.proto",
            930,
            "1236d9a9d0116885c7140683e5de2d33b6a083435bf3d3cfbebf91172c856d24",
        ),
        (
            "TSTTableInfoArchive.proto",
            1010,
            "93d7d29b24f2e279e5d62a900142890e99417ce0caa098cbf65d3dbb47088c3c",
        ),
        (
            "TSTPagesHiddenStateProjection.proto",
            3043,
            "a95c09076d1d35556287828365a21049f37f839b1289f7f2f591457cf649b713",
        ),
        (
            "TSTTableTitleSettingsArchive.proto",
            746,
            "66e04d6d4049bd2bdaa79da79f52e01431cd1579890c903c16ac1764e1476715",
        ),
        (
            "TSTTableSortOrderArchive.proto",
            312,
            "e80baaf95c45acca8f0cda844a2f7e730c6d20444d39f0881a70aafec6289f5a",
        ),
        (
            "TSWPStorageArchive.proto",
            587,
            "54be1aea50f7e6a211ccb2e19b4abbf9b7ab9c9748a99941dad3e68b7cfa37ba",
        ),
        (
            "TSWPFootnoteReferenceAttachmentArchive.proto",
            954,
            "6a8b19d679e9cb331764f537b9e342943f1e08860784284ad176016b4fcddde4",
        ),
        (
            "TSWPTextualAttachmentArchive.proto",
            470,
            "12cd2d1186d8c0241c6439085c5d0b911fde6ecd5dec759626a2d94dceca3c15",
        ),
        (
            "TSWPNumberAttachmentArchive.proto",
            649,
            "cea6ca5ab4ad9b47abc59dc64c2bc7e0aa269b6cc4e1b21b441c30fb0c4e4045",
        ),
    ];

    let mut actual_names = fs::read_dir(projection_directory)?
        .map(|entry| {
            let entry = entry?;
            if !entry.file_type()?.is_file() {
                return Ok(None);
            }
            let name = entry
                .file_name()
                .into_string()
                .map_err(|_| "projection filename is not UTF-8")?;
            if !name.ends_with(".proto") {
                return Err(format!("unexpected non-proto projection file {name}").into());
            }
            Ok(Some(name))
        })
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?
        .into_iter()
        .flatten()
        .collect::<Vec<_>>();
    actual_names.sort_unstable();
    let mut expected_names = EXPECTED_PROJECTIONS
        .iter()
        .map(|(name, _length, _digest)| (*name).to_owned())
        .collect::<Vec<_>>();
    expected_names.sort_unstable();
    if actual_names != expected_names {
        return Err(format!(
            "derived projection inventory drifted: found {actual_names:?}, expected {expected_names:?}"
        )
        .into());
    }

    for (name, expected_length, expected_digest) in EXPECTED_PROJECTIONS {
        let path = projection_directory.join(name);
        let source = fs::read(&path)?;
        if source.len() != *expected_length {
            return Err(format!(
                "derived projection {name} changed size to {} bytes; expected {expected_length}",
                source.len()
            )
            .into());
        }
        let digest = Sha256::digest(&source)
            .iter()
            .map(|byte| format!("{byte:02x}"))
            .collect::<String>();
        if digest != *expected_digest {
            return Err(format!(
                "derived projection {name} digest {digest} does not match reviewed digest {expected_digest}"
            )
            .into());
        }
        if source
            .split(|byte| *byte == b'\n')
            .map(|line| line.iter().copied().skip_while(u8::is_ascii_whitespace))
            .any(|line| line.collect::<Vec<_>>().starts_with(b"import "))
        {
            return Err(format!(
                "derived projection {name} introduced an unreviewed imported dependency"
            )
            .into());
        }
    }
    Ok(())
}

pub(super) fn enforce_production_ingress_ratchets() -> Result<(), Box<dyn Error>> {
    // Keep every production Buffa ingress tied to one private generated
    // module. Production codecs must not decode untrusted bytes through
    // owned messages or expose the generated views downstream.
    const CODECS: &[(&str, &str, &str)] = &[];
    // Not every focused codec needs a generated view.  Keep those raw-only
    // paths explicit as well, so adding a new `*_codec.rs` cannot silently
    // bypass the production ingress review.  Raw entries are checked below
    // for the same forbidden Prost/owned-view markers and for accidental
    // Buffa usage.
    const RAW_CODECS: &[&str] = &[];

    let mut expected_paths = CODECS
        .iter()
        .map(|(path, _generated_marker, _private_module_marker)| *path)
        .chain(RAW_CODECS.iter().copied())
        .map(str::to_owned)
        .collect::<Vec<_>>();
    expected_paths.sort_unstable();
    expected_paths.dedup();
    let mut actual_paths = fs::read_dir("src")?
        .map(|entry| entry.map(|entry| entry.path()))
        .collect::<Result<Vec<_>, _>>()?
        .into_iter()
        .filter(|path| {
            path.is_file()
                && path.extension().is_some_and(|extension| extension == "rs")
                && path
                    .file_stem()
                    .and_then(|stem| stem.to_str())
                    .is_some_and(|stem| stem.ends_with("_codec"))
        })
        .map(|path| path.to_string_lossy().replace('\\', "/"))
        .collect::<Vec<_>>();
    actual_paths.sort_unstable();
    if actual_paths != expected_paths {
        return Err(format!(
            "production codec inventory drifted: found {actual_paths:?}, expected {expected_paths:?}"
        )
        .into());
    }

    let lib = fs::read_to_string("src/lib.rs")?;
    for (path, generated_marker, private_module_marker) in CODECS {
        let source = fs::read_to_string(path)?;
        // Some codecs have cfg(test) allocation probes near their imports;
        // the shared source slicer removes every test-only item without
        // truncating production at the first such probe.
        let production = production_codec_source(&source);
        if !production.contains("decode_lazy_view")
            || !production.contains(generated_marker)
            || !has_expected_module_declaration(&lib, private_module_marker)
            || FORBIDDEN_MESSAGE_MARKERS
                .iter()
                .any(|fragment| production.contains(fragment))
            || FORBIDDEN_BUFFA_OWNERSHIP_MARKERS
                .iter()
                .any(|fragment| production.contains(fragment))
        {
            return Err(format!(
                "production Buffa ingress ratchet failed for {path}: expected private {generated_marker} lazy view decode and no Prost decode"
            )
            .into());
        }
    }

    for path in RAW_CODECS {
        let source = fs::read_to_string(path)?;
        let production = production_codec_source(&source);
        if production.contains("decode_lazy_view")
            || production.contains("buffa::")
            || production.contains("buffa_generated")
            || FORBIDDEN_MESSAGE_MARKERS
                .iter()
                .any(|fragment| production.contains(fragment))
            || FORBIDDEN_BUFFA_OWNERSHIP_MARKERS
                .iter()
                .any(|fragment| production.contains(fragment))
        {
            return Err(format!(
                "raw production codec {path} unexpectedly uses Buffa or a forbidden generated ingress marker"
            )
            .into());
        }
    }
    Ok(())
}

/// Check the visibility of each generated projection used by a schema codec.
///
/// A plain substring search is insufficient here: `pub mod foo {` contains
/// `mod foo {` and would otherwise satisfy the generated-boundary ratchet.
fn has_expected_module_declaration(source: &str, declaration: &str) -> bool {
    if let Some(module) = declaration.strip_prefix("pub ") {
        return source.matches(module).count() == 1
            && source.contains(&format!("#[doc(hidden)]\n{declaration}"));
    }
    let private_count = source
        .lines()
        .filter(|line| line.trim() == declaration)
        .count();
    let published_count = source
        .lines()
        .filter(|line| {
            let line = line.trim();
            (line.starts_with("pub ") || line.starts_with("pub(")) && line.ends_with(declaration)
        })
        .count();
    private_count == 1 && published_count == 0
}
