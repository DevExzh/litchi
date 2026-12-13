# litchi-drawingml fuzz seed provenance

The `poi-*.seed` files in `corpus/parse_theme/` are theme parts extracted unchanged from Apache POI test documents.

- Source project: Apache POI (<https://github.com/apache/poi>)
- Upstream paths, copied to `test-data/poi/test-data/`:
  - `poi-saut-page-theme.seed`: `word/theme/theme1.xml` of `test-data/document/saut_page.docx`
  - `poi-66365-theme.seed`: `xl/theme/theme1.xml` of `test-data/spreadsheet/66365.xlsx`
  - `poi-structured-refs-override.seed`: `xl/theme/themeOverride1.xml` of `test-data/spreadsheet/StructuredRefs-lots-with-lookups.xlsx`
- License: Apache-2.0
