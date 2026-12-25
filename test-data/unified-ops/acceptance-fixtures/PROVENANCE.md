# Acceptance fixture provenance

These are small Litchi-created office fixtures, except where an upstream
source is named below. The synthetic fixtures come from
`crates/litchi-ops/tests/acceptance_fixtures.rs`; `modern-comments.pptx` comes
from `crates/litchi-ops/tests/support/pptx_presentation.rs`. Litchi-created
files are covered by the repository's Apache-2.0 license.

| File | What it is | Source project | Upstream path | License |
|---|---|---|---|---|
| `modern-comments.pptx` | Presentation with modern comments and replies | Litchi | Created in this repository | Apache-2.0 (repository) |
| `connectors.ppt` | Legacy presentation with connected lines | Litchi | Created in this repository | Apache-2.0 (repository) |
| `elements.ppt` | Legacy presentation with links, a comment, a table, and a chart | Litchi | Created in this repository | Apache-2.0 (repository) |
| `table.xlsb` | Binary workbook with a table | Litchi | Created in this repository | Apache-2.0 (repository) |
| `comments.odp` | Presentation with page annotations | Litchi | Created in this repository | Apache-2.0 (repository) |
| `layers.odg` | Drawing with named layers | Litchi | Created in this repository | Apache-2.0 (repository) |
| `frames.oth` | Web document with picture and text frames | Litchi | Created in this repository | Apache-2.0 (repository) |
| `marks.doc` | Legacy document with tabs and a text box | Litchi | Created in this repository | Apache-2.0 (repository) |
| `edits.doc` | Legacy document with an inline picture and tracked insertions and deletions | Litchi | Created in this repository | Apache-2.0 (repository) |
| `open-paragraph-ends.doc` | Legacy document whose paragraph tables end a run in the middle of a paragraph | Litchi | Created in this repository | Apache-2.0 (repository) |
| `frames.odm` | Master document with picture and text frames | Litchi | Created in this repository | Apache-2.0 (repository) |
| `parts.odt` | Text document with lists, fields, a table, shapes, and formulas | Litchi | Created in this repository | Apache-2.0 (repository) |
| `parts.oth` | Web document containing the ODT fixture content | Litchi | Created in this repository | Apache-2.0 (repository) |
| `parts.odm` | Master document containing the ODT fixture content | Litchi | Created in this repository | Apache-2.0 (repository) |
| `parts.odp` | Presentation with links, breaks, media, formulas, and charts | Litchi | Created in this repository | Apache-2.0 (repository) |
| `parts.rtf` | Rich-text document with sections, fields, bookmarks, and shapes | Litchi | Created in this repository | Apache-2.0 (repository) |
| `video.ppt` | Derived legacy presentation with an embedded video container | Apache POI | `test-data/slideshow/sound.ppt` | Apache-2.0 (`test-data/poi/NOTICE`) |
| `shapes.key` | Derived Keynote archive with connectors and groups | Litchi | `test-data/iwork/keynote/basic.key` | Repository license |

| File | Bytes | SHA-256 |
|---|---:|---|
| `modern-comments.pptx` | 10,725 | `2b1af0c58ef084017c981338ede7cc7931e198380df3485f952b02ad061f9bcb` |
| `connectors.ppt` | 7,168 | `03b46df0b405449a36efd353f06185fb475d18b3f27e237e36a34c3739f77b31` |
| `elements.ppt` | 11,776 | `7627b10a621d9d20334bb66f95fc6a46088f7ff9ece5c83a36aba404f02f60cc` |
| `table.xlsb` | 5,771 | `4b6688f1b959dbfb98b3579c555201c9bdf1c716c9af9789aa9973a456103664` |
| `comments.odp` | 2,156 | `e6d0e4b0ab1dd59acabb3ad9bd927d2118a927646efc885475481677bd6ad2ac` |
| `layers.odg` | 908 | `118de79bef150787a5474aff373b4a0a8ab3980a3837192e25eaf458e8761d04` |
| `frames.oth` | 1,639 | `3ba59ef90e5fab2ef93596e443302eaff52b6cf5e668c08fc9ad700fb3b0b665` |
| `marks.doc` | 15,360 | `aae80b0b2eadff4096429074d240c15e83301032a70efea3fcd366ac6c4ede3a` |
| `frames.odm` | 1,218 | `eb3c61eafbec73e700a464706f151ac939b5eb1389a77c724dd98f5fdb430504` |
| `parts.odt` | 3,212 | `bef3e97a356fb8b1f4b1956d9bb42b0cee290baed5e27a1bf577d0cb208b3220` |
| `parts.oth` | 3,219 | `a264abeefbdbda1d164e8261568e00c58d73c9a8e5df814e8a3816cec1b38725` |
| `parts.odm` | 3,223 | `ae577d28afe0b74b0befb67f0076b14b9662b5974120555e51ca0dd08f2d7cdd` |
| `parts.odp` | 3,196 | `7cb7864322129dec6fb58ec7ed712544264c01260e7e54ce8bcb0b435714278c` |
| `parts.rtf` | 1,028 | `ce02b25cade06b8b67d67008ed848cb61e92bcdaed45a247294a7d300b851738` |
| `video.ppt` | 43,520 | `f32f0614958a177a5195cd7537cdfd2efef52c57de4decc13cf65eadc66cdb8a` |
| `shapes.key` | 456,779 | `72f0ff952c4f9838db8eac3ffd75d93cb8a7e66dfa778bb9b69bb44dddd016cb` |
| `open-paragraph-ends.doc` | 29,696 | `61a7bf6be3b3ef9617ba04e6d9882f5405901b7aad8e0bba643b33a32db5e7c2` |
