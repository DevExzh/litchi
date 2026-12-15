//! Output compatibility for legacy operations on saved PowerPoint files.
#![cfg(feature = "ppt")]
use litchi_core::validation::EvidenceDigest;
use litchi_ops::{NewNode, props::wire_entries};
use litchi_ppt::{Package, slide_order::Position};
use std::path::PathBuf;

fn deck(name: &str) -> Vec<u8> {
    let dir = PathBuf::from(std::env::var_os("LITCHI_PPT_CORPUS").unwrap());
    std::fs::read(dir.join(format!("{name}.ppt"))).unwrap()
}

fn check(name: &str, bytes: &[u8], digest: &str) {
    assert_eq!(EvidenceDigest::of(bytes).to_string(), digest, "{name}");
    Package::from_bytes(bytes).unwrap().presentation().unwrap();
}

// These decks contain late property tables or trailing notes headers.
// The digest covers the entire CFB, including the new drawing cluster,
// persist directory and user edit.
#[test]
#[ignore = "requires GovDocs1 presentations in LITCHI_PPT_CORPUS"]
fn inserting_a_blank_preserves_unrelated_record_layouts() {
    for (name, digest) in [
        (
            "006499",
            "4da646e538125f11142f092e5b3728d5d6aeff8f61814108069b4d753ba20ae9",
        ),
        (
            "009405",
            "c4070ed5e4133f1208980f44078a3e0b1f0c8c22c277e055d9ac9ec5ac74c958",
        ),
        (
            "010686",
            "12c674719469a0b049bd388dfa4c563c29cea70526810477ca6b4f227b949779",
        ),
        (
            "016086",
            "7a6601b30ad8424b7061684f66cfde7bb39b2efbd4681778bd30f7c7b83e74c4",
        ),
        (
            "099265",
            "487fdc7f23ff8d26e97e5869ad5ae37d61c267c0465d727a12adc38f6d7fe770",
        ),
        (
            "099871",
            "e5c550ff093a09976292e5735e1a26e0fa98aaa8aadd428c8bb4a515289c92e4",
        ),
        (
            "267470",
            "bc17b1fb7459f3d392b5fd966541c633ecdd0a002e53dc8a011369b56f7d1462",
        ),
        (
            "321574",
            "279817f9232e4282aac4fa975172a37b8222f07b2258177cdf8c1d93522694ef",
        ),
        (
            "344040",
            "a44db8bcd784c87f228593416e62d3051f88fe46b9cc819e4289bee3e52a7e71",
        ),
        (
            "360661",
            "07eab35d26b34eed0597519ae45859df20f1e748d8dbfcff078085ad1e3b778b",
        ),
        (
            "388531",
            "2fe072f9c565ca830384e22d76ed5e4af57a337ce42a95c15c94aff631eb74f3",
        ),
        (
            "392105",
            "3c517b8105a79df8d1b6eacaccc15c0f42d23e53b6a7e966716d22fefed20669",
        ),
        (
            "405258",
            "3d79714c28f8b189dc4d64d621e632f02fcf0346023b25c17172a2f0570e1e9b",
        ),
        (
            "442584",
            "aab6264a98f3aaaa64ee5241a4e269a68f6ced0368d467cb01992a029cd1a844",
        ),
        (
            "520189",
            "8878a6df5f4df8d8721c6b3929573edc1e19d3a6cd8bae33fa178c6397246a31",
        ),
        (
            "522398",
            "14840a2f68b3ad965011585f245e2f2486cbf45cf43a9a9ba2a6c147fe8d23c2",
        ),
        (
            "529899",
            "b5abdc6f82c31e251a5eb1dc58b4f568a97292cb013e2ee1edc232be26a03a06",
        ),
        (
            "535557",
            "70de221cb8d3600064d36537fffeb33a1f2a7eab1d3698dc7315541a4571aeb7",
        ),
        (
            "687381",
            "4f5e9c5d98ec06a656450ac3a6dfe4ca8f4e83df09b59d21f5e933ff9edb16e4",
        ),
        (
            "699096",
            "97712ac46ea89040ff3c1bb5ae961b75aaa12eb198c329da8fcef559f206a3b9",
        ),
        (
            "705092",
            "cd49ce71cc89af5a4bd3152e085dd93555c6721b1a9601b263668910c88737b9",
        ),
        (
            "755998",
            "f8eb62a00f53bdd767a194cb282523b5a76373097c909cfa6d903bf42ccb3233",
        ),
        (
            "766838",
            "ca4ec8ada9be88b7effd844152ad77268098e00b26c95761c495cedcbc0ce63b",
        ),
        (
            "790859",
            "9ffa0e8c7c2ce70b178dff93a42855acd09ce5b7b53976049c190dd10dc282c6",
        ),
        (
            "804603",
            "17336f2c75498cede3617f2abaf5a642e45d7e10a681812ca3dcee491eaac82c",
        ),
        (
            "821841",
            "349bdad0ad8eac2f22f2131001d3d1a01b2ce480b97260b6b83a7c73f22da71a",
        ),
        (
            "890128",
            "1f9ddd6139eb4110daccffdfefab1700b7aa7c419e7b8ebe54d1a30768536796",
        ),
        (
            "918606",
            "dc3a7482b633082ab0412f2825e6828be0a2737d2a69628884785e424142da71",
        ),
        (
            "995150",
            "666a7b2c23c4bdb183803c263bf8adba8648e1cc128210b303cb2f83dca6e101",
        ),
        (
            "996332",
            "4f3a9e52df317157f49c7505c2a767ba6ec9b98356cb32ebf2159a875cf55a29",
        ),
    ] {
        let input = deck(name);
        let f = litchi_ops::open_bytes(input.clone()).unwrap();
        let added = f.add("/", NewNode::wire("slide")).unwrap();
        check(name, &added.file.to_bytes().unwrap(), digest);
        assert!(f.to_bytes().unwrap() == input);
    }
}

#[test]
#[ignore = "requires GovDocs1 presentations in LITCHI_PPT_CORPUS"]
fn notes_replacement_is_independent_of_drawing_and_header_order() {
    let cases: &[(&str, &[(usize, &str)])] = &[
        (
            "147104",
            &[
                (
                    8,
                    "f4e809fcae0286bfdb80b52b24572227c0cc7d2682e5dfba91ae5fa5406fd03a",
                ),
                (
                    9,
                    "050ba45889420c64ad9a26062d9a69103f59beeeb39d82c7e06dede7e3a72ea1",
                ),
                (
                    13,
                    "38122c2acf99a1fa99d0d108d6d532952dfe3e606ccd2de60f05ef9945f1c2f6",
                ),
            ],
        ),
        (
            "535557",
            &[
                (
                    15,
                    "86b83fbdf9d6031197cc34677fb5f02263d1a40048b2d5f6a99e188b05188f05",
                ),
                (
                    22,
                    "a1821172906d7a4faeb52d8daf77dab54c01338e9950e27b566de1945e770ff7",
                ),
                (
                    23,
                    "696877df5f6c618326f9af312613fd2530fd48a315faee7f019293b58f4e972d",
                ),
                (
                    24,
                    "316c3d094c4b013c1a49d582454f04392e8bab48ffcdb22b4ce8daa5229d9506",
                ),
                (
                    25,
                    "72cc068384b63d6e3d0de7c2b297876a1310a4e8939dcc64f84c3447c6f44fbc",
                ),
                (
                    26,
                    "929b0c0cc4ad2d4746097b74eabd8a3c907b1dcda79346fcb6c3cf1b1c7ad91b",
                ),
                (
                    27,
                    "48b0916d2529a6244e8173c9554b231c3b44f9617866a98501ee2339b05961bb",
                ),
                (
                    28,
                    "c05aaa8deb299a53dc3275b8200653e21bfda783523c5490b503f7d4644bb7f2",
                ),
                (
                    29,
                    "009e7ea9dfabf8b461979a73943f489497b9a224f91a96bf5a5279793535676d",
                ),
                (
                    30,
                    "0e0416180045bdd6206f2b973f985f42f12eee803cd681ffe349c49177d8924b",
                ),
                (
                    31,
                    "54f9386dbd4992bac03a20ee4b4f0381910088a1776ae8c6e2b470f30c5d35bc",
                ),
                (
                    32,
                    "bbe3ff3d71bb17225e8ee06b564468b9be61fa115b3ed618ac9f70c8ded09564",
                ),
                (
                    33,
                    "0bbe778055e54b04d08c0f3b1f490242ca6ba103cb1305c4527b626c000f1498",
                ),
                (
                    34,
                    "5224f9481d31b2b676d2eb46bc7adbc540b341de6b8ad040126915a26add0b28",
                ),
                (
                    35,
                    "2f8885f6b91afac7ead0a21ecf178cb91ad1fb163f7fd0f438b6e430e03064ff",
                ),
            ],
        ),
        (
            "742370",
            &[(
                1,
                "ad3144a30839f574e7d9e7d9d2ac04d2d140e4c18d306569881b492b3c279b88",
            )],
        ),
        (
            "790859",
            &[
                (
                    3,
                    "8913a39f0ea105aaf5a5536447ef4838a371082e7c9ee47ca2f8cc8135fdd580",
                ),
                (
                    6,
                    "dde54dc486458e192e55508979280daf505e7e19ce38e294ab7f0394abac66d0",
                ),
                (
                    8,
                    "315ba84dd8d7b528b30f2ed0ddc91a5630b74de9b074c654dd8a45327f1c568d",
                ),
                (
                    9,
                    "937f4ee528470b647b350ac6bfb118051eb53c883d4856e68806c1a65ca3f454",
                ),
                (
                    10,
                    "772a7c9e65405040ec8ec6091f700680640455525d4fe3d1d01cfec240d58a2c",
                ),
                (
                    12,
                    "1582630238e527ed01de5c21b3ef54d6b2a568b085c02400de6702aec94bf8ad",
                ),
                (
                    13,
                    "14a0089a89f044512693fd3ebdca3116580e4a5d30f839c9e4e44b42cb9378d5",
                ),
                (
                    14,
                    "c5993a7acf3dd5646f4a6d086e71afa5e5fb06601cebf527972f2c446152619c",
                ),
                (
                    16,
                    "1fa3c9cd7ba938c3b25d37d338a349dcfa61fe00187592ad8887b1754b5efbfa",
                ),
            ],
        ),
        (
            "815505",
            &[
                (
                    3,
                    "f0aa9fb71834468b2ff0a21540c75d4b5fe49d11f490898fa3fec29f82ed9444",
                ),
                (
                    4,
                    "933cd99b4f3891fa2f1213bfd45eb794822a21685ee0fd4905be869efcc8b37c",
                ),
                (
                    5,
                    "f39d79b05b9be511d0099d48c70f6af1e3e6524731a4acc18c655cafcd9c8b06",
                ),
                (
                    6,
                    "9204fbe5c03e37df3e7260c581f5a9f55f53e9b84f299742b997e8c93dd1df01",
                ),
                (
                    7,
                    "7a46dc4ae2c296eb655d205935aa1e26d07552397ce5c29c6774fea4fd67e58e",
                ),
                (
                    9,
                    "4eddfca6b8e1270b25b5f37fc3fb91379b85e60210296cd6a7144f9363781872",
                ),
                (
                    10,
                    "25b40d13870b40f4f2369e2379b1d04674333abdcb10a4db727af3a97cb8b981",
                ),
                (
                    11,
                    "6157d0d9a161e45fd9064ab819893185211db276ba7306f7435f1bfbc789fdb2",
                ),
                (
                    12,
                    "adb07846128794a6fbc6866637ade6e97f431330958380048e1fdb56940c7e95",
                ),
                (
                    13,
                    "25fbd6c0078a5b37ddd98ac7002d904a726f31648ec24b5899a854c38f02cd5d",
                ),
                (
                    14,
                    "1b53243ba6a8cf9c28d012b7754ff309403a6aaff6ec53fbf33968ac2a535a4f",
                ),
                (
                    15,
                    "be2d2ecc30a1f5e80d30923179cdf4fed1abd7c9c0ab643cf35c8831a83fb526",
                ),
                (
                    16,
                    "eee84f1a7ebcf6af42ae7f193812e63da307bdbdc230d78fc2614c76a5702049",
                ),
                (
                    17,
                    "ca4d6ee22af50465cc9751b91f6a6aa23595ece30f664d78bcf9868ed1d48841",
                ),
                (
                    18,
                    "688bf445a46f472ea804f2927c5a7395925e41e3e3d81d9b750394ecfea05109",
                ),
            ],
        ),
        (
            "995150",
            &[(
                5,
                "c062140db91c0086f9868c1d59536ec11b5983370abd6cb65c2e4a3c789ecb2f",
            )],
        ),
    ];
    for &(name, pages) in cases {
        let input = deck(name);
        let f = litchi_ops::open_bytes(input.clone()).unwrap();
        for &(page, digest) in pages {
            let path = format!("/slide[{page}]");
            let notes = format!("{path}/notes");
            for (target, property) in [
                (path.as_str(), "notes=Compatibility check"),
                (notes.as_str(), "text=Compatibility check"),
            ] {
                let edited = f.set(target, wire_entries(&[property][..])).unwrap();
                check(name, &edited.to_bytes().unwrap(), digest);
            }
        }
        assert!(f.to_bytes().unwrap() == input);
    }
}

#[test]
#[ignore = "requires GovDocs1 presentations in LITCHI_PPT_CORPUS"]
fn transfer_restores_a_removed_slide_with_its_original_drawing() {
    for (name, digest) in [
        (
            "010686",
            "5346e576f76d37b8d31473efd31a3362856bb9d06cfa1f5abe9e71d843f9dcdf",
        ),
        (
            "720104",
            "a55f73b2022363eae75192a99df20ffc60045bafbbab373873f3f1772f32722f",
        ),
        (
            "530037",
            "20a4e9698516b629d38cafa3574049b35673f170a46fe5a16b8caa60a6cb2380",
        ),
        (
            "346397",
            "13b041e71f2aa382d36fa4a13ce2cc4b10006bff9e927a9fa83ee257248e3fad",
        ),
        (
            "551481",
            "4dc32f212ab13977a73175812428199effe721c09474f1b032babe330a9379ee",
        ),
        (
            "186726",
            "2b91b159e629a03a6d5a31ac7b59e19591a95d3be1b82f80485e5db2a6d10b08",
        ),
        (
            "004607",
            "52d51599969311a9d192831a55159c5f40dab25b75133c2b7350d7bcc457097b",
        ),
        (
            "287382",
            "b41b9b150aad3a58bf2e8b564e385f8045746a5bbb7e3d318318a12be1ab8c40",
        ),
        (
            "827269",
            "e60a422bdb5b627c71052031c41587fa6331acf8b0b5fa56c50e1fb4b0000c8b",
        ),
        (
            "431883",
            "d4f6aae77b06e17aaa90185cce0d6e9c1a83d672607c81a59c57a7365bfe7bb6",
        ),
    ] {
        let source = Package::from_bytes(&deck(name)).unwrap();
        let count = source.presentation().unwrap().slide_count();
        let first = Position::new(0);
        let mut edit = source.edit().unwrap();
        edit.remove_slide(first).unwrap();
        let target = edit.commit().unwrap().into_package();
        let plan = target.plan_transfer_from(&source, first).unwrap();
        let mut edit = target.edit().unwrap();
        edit.insert_transfer(first, &plan).unwrap();
        let restored = edit.commit().unwrap();
        check(name, restored.patch().after(), digest);
        assert_eq!(
            restored.package().presentation().unwrap().slide_count(),
            count
        );
    }
}

#[test]
#[ignore = "requires GovDocs1 presentations in LITCHI_PPT_CORPUS"]
fn fresh_drawing_avoids_unrelated_conflicts_on_existing_pages() {
    use litchi_ops::Placement;
    // Foreign clusters, duplicate IDs on old pages and unresolved notes
    // references that do not point at the new slide.
    for (name, start, end) in [
        (
            "734079",
            "bc482626163a1757db9040fecf49b10cad0208fb2f514bb4a0edfcf933d7f65c",
            "ea638bb86b7013c0e944550b641650609b0dcb4c9a4ee72358478d573a0b1f9d",
        ),
        (
            "528521",
            "9dc26f5058172a9a49e5149ecb1c08e5c802366984db43f49bea88f8143ba1c1",
            "0b851e39db37f2cf8e494a8cb0d10267a7aa348fe52eac8be1d2cbd70238918e",
        ),
        (
            "866670",
            "2ddb01ada225291bc1b0f7cde0f4e458006220749fc2eb5a5ef07e7088d5f6cd",
            "8ac775079091651c3eb030f5b0f4a3eefbf237e2333a2a3b3905dbdf50f7a797",
        ),
        (
            "720104",
            "54e44ced829120358d34b00fd663915b8088919aa48ac8d99ba1c46c8320e854",
            "d72f91f0390f080e4b169ef70fa3d1e2c61fb82740d2b8b50dc38f2a99639a64",
        ),
        (
            "657135",
            "35cc4aa6417665e7d318de2533ba7f08556c5967c8a3652c68ccc88ed12cf081",
            "3c3df52af0b9168b42b3df26e64ca7ec9d9559717dac1e5162aa7dc73d33004e",
        ),
        (
            "120324",
            "ec0d227e19aaea9b7dba51151185ed7673739d86f187f455f1e02721d69ecb6e",
            "fe7272b005b10fc8a8118100abba68c1cca7bde794c35e4ff48625f77e150a63",
        ),
        (
            "300216",
            "98c8de4e7284b2d2314a40af19f94431c5fd2cd6370d5eb783920c81706fe1eb",
            "a10e1c075089bc1165ce3af2ee19f74ed65d053c46de67ecc7b6cc82226cb9dc",
        ),
        (
            "569366",
            "3e6e5f26def1035f25813bf16b6f2b9d7a139cb8151f0790a3563f2357cbf31c",
            "51b2ab2eff0437afdd70e8a8d18b32a9787decfa8a0a3ff4aa228c6df742f4a8",
        ),
    ] {
        let input = deck(name);
        let f = litchi_ops::open_bytes(input.clone()).unwrap();
        for (position, digest) in [(Placement::Start, start), (Placement::End, end)] {
            let added = f.add("/", NewNode::wire("slide").at(position)).unwrap();
            check(name, &added.file.to_bytes().unwrap(), digest);
        }
        assert!(f.to_bytes().unwrap() == input);
    }
}
