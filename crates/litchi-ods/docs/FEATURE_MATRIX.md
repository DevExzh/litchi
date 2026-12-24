# ODS/OTS and Flat ODS Feature Matrix

✅ Supported · 🟡 Partial · ❌ Unsupported · N/A Not applicable

## Package and shared ODF features

| Feature | Status | Read | Write |
|---|---|---|---|
| Open, create, and save ODS/OTS packages | ✅ | ✅ | ✅ |
| Flat single-XML ODS (`.fods`) | ✅ | ✅ | N/A |
| Flat ODS cell edits | ✅ | N/A | ✅ |
| Flat ODS edits other than cells | 🟡 | N/A | 🟡 |
| ZIP package, manifest, and MIME validation | ✅ | ✅ | ✅ |
| Unified package transactions and durable patches | ✅ | ✅ | ✅ |
| `content.xml` access | ✅ | ✅ | ✅ |
| `styles.xml` access (preserved; no style-graph editor) | 🟡 | ✅ | 🟡 |
| `meta.xml` and `settings.xml` | 🟡 | ✅ | 🟡 |
| Settings editing | ❌ | N/A | ❌ |
| ODF metadata and document statistics (extended fields read-only) | 🟡 | ✅ | 🟡 |
| Common styles and data styles | 🟡 | 🟡 | 🟡 |
| Page, master, and layout style authoring | ❌ | N/A | ❌ |
| Table templates and banding (`table:table-template`) | ✅ | ✅ | ✅ |
| Applying table templates | ❌ | ❌ | N/A |
| Images and package media inventory | 🟡 | ✅ | 🟡 |
| Embedded objects and OLE-like payload inventory (inert) | 🟡 | ✅ | 🟡 |
| Embedded charts | ✅ | ✅ | ✅ |
| Add and remove worksheet charts | ✅ | N/A | ✅ |
| Flat ODS inline charts | 🟡 | ✅ | 🟡 |
| Annotations/comments | ✅ | ✅ | ✅ |
| Hyperlinks and external references | 🟡 | 🟡 | 🟡 |
| Forms and controls | 🟡 | 🟡 | 🟡 |
| Grid controls and producer control extensions | ❌ | ❌ | ❌ |
| Scripts, events, and macros (inert) | 🟡 | 🟡 | 🟡 |
| RDF metadata graphs | ✅ | ✅ | ✅ |
| ODF encryption | 🟡 | ✅ | 🟡 |
| Editing encrypted packages | ❌ | N/A | ❌ |
| ODF digital signatures | 🟡 | 🟡 | 🟡 |
| Signing | ❌ | N/A | ❌ |
| Dropping signatures on changed saves (on request) | ✅ | N/A | ✅ |
| Unknown package-part preservation (preserved, not interpreted) | 🟡 | ✅ | 🟡 |

## Spreadsheet data model

| Feature | Status | Read | Write |
|---|---|---|---|
| Sheets, rows, columns, and cells | ✅ | ✅ | ✅ |
| Repeated-run splitting and nested row and column groups | ✅ | ✅ | ✅ |
| Print title rows and columns | ✅ | ✅ | ✅ |
| Positional existing-cell publication (ordinary scalar cells) | 🟡 | ✅ | 🟡 |
| Cross-document worksheet transfer (plain scalar sheets without dependencies) | 🟡 | ✅ | ✅ |
| Cell scalar types | ✅ | ✅ | ✅ |
| Rich cell text, spans, whitespace, and hyperlinks | 🟡 | 🟡 | 🟡 |
| Editing fields and foreign inline markup in cells | ❌ | N/A | ❌ |
| Formula strings and references | ✅ | ✅ | ✅ |
| OpenFormula expression syntax | ✅ | ✅ | N/A |
| Formula evaluation (function subset) | 🟡 | 🟡 | N/A |
| Dependency recalculation | ❌ | ❌ | N/A |
| Ordinary formula text functions (OpenFormula §6.20) | 🟡 | N/A | N/A |
| Byte-position formula text functions, UTF-8 octets (OpenFormula §6.7) | 🟡 | N/A | N/A |
| Code-page emulation and alternate locale profiles in text functions | ❌ | N/A | N/A |
| Formula value inspection and conversion (OpenFormula §6.13 subset) | 🟡 | N/A | N/A |
| Formula reference geometry and sheet metadata (OpenFormula §6.13 subset) | 🟡 | N/A | N/A |
| Formula lookup and reference construction (OpenFormula §6.14 subset) | 🟡 | N/A | N/A |
| Formula date and time, fixed Gregorian profile (OpenFormula §6.10) | 🟡 | N/A | N/A |
| Workbook date systems in formulas | ❌ | N/A | N/A |
| Repeated rows/cells and merged/covered cells | ✅ | ✅ | ✅ |
| Named ranges and named expressions | ✅ | ✅ | ✅ |
| Cell and sheet styles | 🟡 | 🟡 | 🟡 |
| Conditional cell styles (`style:map`) | 🟡 | 🟡 | 🟡 |
| Sheet conditional formatting | 🟡 | 🟡 | 🟡 |
| Conditional rule evaluation | ❌ | ❌ | N/A |
| Sparklines | 🟡 | 🟡 | 🟡 |
| Sparkline calculation and rendering | ❌ | ❌ | N/A |
| Content validation (not enforced) | 🟡 | 🟡 | 🟡 |
| Comments attached to cells | ✅ | ✅ | ✅ |
| Database ranges, filters, sorts, and subtotals | ✅ | ✅ | ✅ |
| DataPilot/pivot tables | ✅ | ✅ | ✅ |
| Sheet/document protection | 🟡 | ✅ | 🟡 |
| Print ranges and page settings | 🟡 | 🟡 | 🟡 |
| Calculation settings and iteration | ✅ | ✅ | ✅ |
| Consolidations, label ranges, scenarios, and detective metadata (metadata only) | 🟡 | 🟡 | 🟡 |
| DDE sources and cached tables | 🟡 | ✅ | 🟡 |
| External linked tables/ranges | 🟡 | 🟡 | 🟡 |
| Cell-level external range source (`table:cell-range-source`) | ✅ | ✅ | ✅ |
| DDE, external link, and range-source refresh | ❌ | ❌ | ❌ |
| In-table shapes and images | 🟡 | 🟡 | 🟡 |
| Arbitrary SVG paths in shapes | ❌ | ❌ | ❌ |
| Tracked spreadsheet changes | ✅ | ✅ | ✅ |
| CSV export | ❌ | ❌ | ❌ |

## Explicit gaps

| Feature | Status | Read | Write |
|---|---|---|---|
| Full public worksheet authoring | 🟡 | ✅ | ✅ |
| Full OpenFormula semantics | 🟡 | 🟡 | ❌ |
| XLSX slicers and timelines | ❌ | ❌ | ❌ |
| XLSX PivotTable/data-model extensions | ❌ | ❌ | ❌ |
| XLSX external data and code services | ❌ | ❌ | ❌ |
| XLSX threaded comments and rich values | ❌ | ❌ | ❌ |
| Rendering, pagination, and recalculation | ❌ | ❌ | ❌ |
| Security policy enforcement | 🟡 | ✅ | 🟡 |
| Signing or re-encrypting encrypted sources | ❌ | N/A | ❌ |
| Script, macro, and embedded-payload execution | ❌ | N/A | N/A |
