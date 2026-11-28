# OOXML crypto fixture provenance

| Fixture | Source | License |
| --- | --- | --- |
| `component-standard-aes192-sha1.docx`, `component-standard-aes256-sha1.docx` | `clear.docx` encrypted locally by `generate_standard.py` (`msoffcrypto-tool` 6.0.0, `cryptography` 50.0.1) | MPL-2.0 (LibreOffice core `COPYING.MPL`; content of `clear.docx`) |
| `component-agile-aes128-wrap-aes256-data-sha512.docx` | `clear.docx` encrypted locally by `generate_agile_mixed.py` | MPL-2.0 (LibreOffice core `COPYING.MPL`; content of `clear.docx`) |
| `msoffcrypto-agile-aes256-sha512.docx` | Written by `msoffcrypto-tool` 6.0.0 from `clear.docx` | MPL-2.0 (LibreOffice core `COPYING.MPL`; content of `clear.docx`) |
| `msoffcrypto-agile-aes256-sha512-valid-graph.docx` | The file above with the zero `EncryptionBlockSize` set to 16 | MPL-2.0 (LibreOffice core `COPYING.MPL`; content of `clear.docx`) |
| `rust-standard-aes192.docx`, `rust-standard-aes256.docx`, `rust-agile-aes256-sha512.docx` | `clear.docx` encrypted by `litchi-crypto` | MPL-2.0 (LibreOffice core `COPYING.MPL`; content of `clear.docx`) |
| `clear.docx` | Unchanged copy of LibreOffice core `sw/qa/extras/ooxmlexport/data/strict.docx` (also at that path under `test-data/libreoffice-core/`); the plaintext the encrypted fixtures were made from | MPL-2.0 (LibreOffice core `COPYING.MPL`) |

The `*-manifest.json` files record each fixture's SHA-256. Test passwords:
`Litchi synthetic crypto fixture 2026` (generated and `msoffcrypto` files) and
`Litchi rust interop output 2026` (files written by `litchi-crypto`).
