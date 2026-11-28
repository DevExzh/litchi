# ODT/OTT Feature Matrix

✅ Supported · 🟡 Partial · ❌ Unsupported · N/A Not applicable

## Package, document lifecycle, and variants

| Feature | Status | Read | Write |
|---|---|---|---|
| Open, validate, and save ODT bytes or paths | ✅ | ✅ | ✅ |
| OTT template packages | ✅ | ✅ | ✅ |
| Package MIME and template classification | ✅ | ✅ | ✅ |
| ZIP package, `mimetype`, and manifest | ✅ | ✅ | ✅ |
| Core XML parts | ✅ | ✅ | ✅ |
| Immutable package transactions | ✅ | ✅ | ✅ |
| Durable patches for paragraphs, runs, hyperlinks, and resources | ✅ | ✅ | ✅ |
| Durable patches for other content | ❌ | N/A | ❌ |
| Joined edits and three-way planning | ✅ | N/A | ✅ |
| Bounded transaction history | ✅ | ✅ | ✅ |
| Signed and encrypted transaction policy | ✅ | ✅ | ✅ |
| Changes to signed or encrypted packages | ❌ | N/A | ❌ |
| Deterministic new-document metadata | ✅ | N/A | ✅ |
| Unknown and auxiliary package entries (preserved, not interpreted) | 🟡 | ✅ | ✅ |
| Embedded media inventory | ✅ | ✅ | ✅ |
| Media decoding | ❌ | ❌ | N/A |
| Flat OpenDocument Text XML (`.fodt`) | ✅ | ✅ | ✅ |
| Flat text templates (`.fott`) | ✅ | ✅ | ✅ |
| Package-only parts on FODT | N/A | N/A | N/A |
| Other ODF families through the generic package wrapper (package validation only) | 🟡 | ✅ | 🟡 |

## Text structure and navigation

| Feature | Status | Read | Write |
|---|---|---|---|
| Paragraphs and rich text spans | ✅ | ✅ | ✅ |
| Headings and outline levels | ✅ | ✅ | ✅ |
| Numbered paragraphs | ✅ | ✅ | ✅ |
| Text blocks and ordering | ✅ | ✅ | ✅ |
| Lists and list items | ✅ | ✅ | ✅ |
| Outline styles and label alignment | ✅ | ✅ | ✅ |
| List label computation | ❌ | ❌ | N/A |
| Hyperlinks | ✅ | ✅ | ✅ |
| Bookmarks | ✅ | ✅ | ✅ |
| Reference marks | ✅ | ✅ | ✅ |
| Ruby annotations | 🟡 | ✅ | 🟡 |
| Ruby layout | ❌ | ❌ | N/A |
| Frames and text boxes in text flow | 🟡 | ✅ | ✅ |
| Nested frame content | 🟡 | 🟡 | 🟡 |
| Header and footer text | ✅ | ✅ | ✅ |
| Page breaks and inline structural markers | ✅ | ✅ | ✅ |
| Plain-text extraction (no pagination or line wrapping) | 🟡 | ✅ | N/A |

## Styles, page layout, and master pages

| Feature | Status | Read | Write |
|---|---|---|---|
| Text and character styles | ✅ | ✅ | ✅ |
| Paragraph styles | ✅ | ✅ | ✅ |
| Table, row, column, and cell styles | ✅ | ✅ | ✅ |
| List and numbering styles | ✅ | ✅ | ✅ |
| Page layouts | ✅ | ✅ | ✅ |
| Page-layout columns | ✅ | ✅ | ✅ |
| Line-numbering configuration | ✅ | ✅ | ✅ |
| Line-number generation | ❌ | ❌ | N/A |
| Master pages | ✅ | ✅ | ✅ |
| Explicit `text:page-sequence` | ✅ | ✅ | ✅ |
| Headers, footers, and their properties | ✅ | ✅ | ✅ |
| Font-face declarations | ✅ | ✅ | ✅ |
| Font loading | ❌ | ❌ | N/A |
| Data and number styles | ✅ | ✅ | ✅ |
| Value formatting with data styles | ❌ | ❌ | N/A |
| Drawing style resources | ✅ | ✅ | ✅ |
| Style registry and inheritance | 🟡 | ✅ | 🟡 |
| Complete style cascade resolution | ❌ | ❌ | N/A |
| Pagination, line layout, and visual rendering | ❌ | ❌ | ❌ |

## Sections, fields, variables, and generated content

| Feature | Status | Read | Write |
|---|---|---|---|
| Text sections | ✅ | ✅ | ✅ |
| Section properties and backgrounds | ✅ | ✅ | ✅ |
| Section protection settings (not enforced) | 🟡 | ✅ | ✅ |
| Inline field vocabulary | ✅ | ✅ | ✅ |
| Dynamic field CRUD | ✅ | ✅ | ✅ |
| Field cached values and instructions | ✅ | ✅ | ✅ |
| Database fields and sources (inert) | 🟡 | ✅ | ✅ |
| DDE connections (inert) | 🟡 | ✅ | ✅ |
| Field evaluation and refresh | ❌ | ❌ | ❌ |
| Variable declarations and user fields | ✅ | ✅ | ✅ |
| Content validation rules (not enforced) | 🟡 | ✅ | ✅ |
| Tables of contents and indexes | 🟡 | ✅ | ✅ |
| Index marks | ✅ | ✅ | ✅ |
| Bibliography configuration and records | 🟡 | ✅ | ✅ |
| Concordance/auto-mark metadata | 🟡 | ✅ | ✅ |
| Index, table of contents, and bibliography generation or refresh | ❌ | ❌ | ❌ |

## Tables and tabular behavior

| Feature | Status | Read | Write |
|---|---|---|---|
| Tables, rows, columns, and cells | ✅ | ✅ | ✅ |
| Merged cells | ✅ | ✅ | ✅ |
| Repeated rows and columns | 🟡 | ✅ | ✅ |
| Cell values | ✅ | ✅ | ✅ |
| Table, row, column, and cell properties | ✅ | ✅ | ✅ |
| Table formulas and cached results | 🟡 | ✅ | 🟡 |
| Table formula evaluation | ❌ | ❌ | ❌ |
| Database ranges and external table sources | 🟡 | ✅ | ✅ |
| External table source query or refresh | ❌ | ❌ | ❌ |
| Automatic table layout and pagination | ❌ | ❌ | ❌ |

## Notes, annotations, and tracked changes

| Feature | Status | Read | Write |
|---|---|---|---|
| Footnotes and endnotes | 🟡 | ✅ | ✅ |
| Note configuration | ✅ | ✅ | ✅ |
| Footnote separators | ✅ | ✅ | ✅ |
| Standard ODF annotations/comments | ✅ | ✅ | ✅ |
| Rich annotation bodies | 🟡 | ✅ | ✅ |
| Threaded comments, replies, reactions, and people graphs | ❌ | ❌ | ❌ |
| Tracked-change declarations | ✅ | ✅ | ✅ |
| Tracked-change marking and XML CRUD | ✅ | ✅ | ✅ |
| Accept/reject and revision merge engine | ❌ | ❌ | ❌ |

## Forms, controls, and events

| Feature | Status | Read | Write |
|---|---|---|---|
| ODF `office:forms` containers | ✅ | ✅ | ✅ |
| ODF XForms model declarations | ✅ | ✅ | ✅ |
| XForms processing | ❌ | ❌ | ❌ |
| Text, textarea, button, checkbox, radio, list, and combo controls | ✅ | ✅ | ✅ |
| Number, date, time, password/file, image-frame, and generic controls | ✅ | ✅ | ✅ |
| Value-range, typed-value, selection, and grid controls | ✅ | ✅ | ✅ |
| Form property values | ✅ | ✅ | ✅ |
| Form events, bindings, and external data sources (inert) | 🟡 | ✅ | ✅ |
| Form validation and UI behavior | ❌ | ❌ | ❌ |
| OOXML content controls and ActiveX controls (opaque payload preserved) | ❌ | 🟡 | ❌ |

## Drawings, images, charts, and embedded objects

| Feature | Status | Read | Write |
|---|---|---|---|
| ODF image frames (PNG, JPEG, and GIF authoring) | ✅ | ✅ | ✅ |
| Image replacement and removal | ✅ | ✅ | ✅ |
| Linked and missing images | 🟡 | ✅ | ✅ |
| Linked image fetching or repair | ❌ | ❌ | ❌ |
| Client-side image maps | 🟡 | ✅ | N/A |
| Text boxes and frame anchors | ✅ | ✅ | ✅ |
| ODF geometric shapes and connectors | 🟡 | 🟡 | 🟡 |
| Drawing resources | ✅ | ✅ | ✅ |
| Embedded ODF charts | ✅ | ✅ | ✅ |
| Chart calculation and visual rendering | ❌ | ❌ | ❌ |
| Embedded objects and subdocuments | 🟡 | ✅ | ✅ |
| Embedded MathML (as embedded content) | 🟡 | ✅ | 🟡 |
| Embedded object activation or conversion | ❌ | ❌ | ❌ |
| External drawing/object links (inert) | 🟡 | ✅ | ✅ |

## Metadata, settings, and package graphs

| Feature | Status | Read | Write |
|---|---|---|---|
| Dublin Core and ODF document metadata | ✅ | ✅ | ✅ |
| User-defined metadata | ✅ | ✅ | ✅ |
| Document statistics (not recomputed) | 🟡 | ✅ | ✅ |
| Template, auto-reload, and hyperlink-behavior metadata (not applied) | 🟡 | ✅ | ✅ |
| In-content RDFa and `text:meta` (inert) | 🟡 | ✅ | ✅ |
| RDF metadata graphs | ✅ | ✅ | ✅ |
| Settings tree | ✅ | ✅ | ✅ |
| Settings-driven application behavior | ❌ | 🟡 | ❌ |
| Document protection settings (not enforced) | 🟡 | ✅ | ✅ |
| Protection and visibility settings (not enforced) | 🟡 | ✅ | ✅ |
| Package graph mutation and signature invalidation | ✅ | ✅ | ✅ |

## Scripts, macros, and external behavior

| Feature | Status | Read | Write |
|---|---|---|---|
| Document script declarations (inert) | 🟡 | ✅ | ✅ |
| Script package resources (inert) | 🟡 | ✅ | ✅ |
| Macro and event execution | ❌ | ❌ | ❌ |
| Mail merge and database execution | ❌ | 🟡 | ❌ |
| External link refresh | ❌ | 🟡 | ❌ |
| VBA/OVBA projects and ActiveX | ❌ | 🟡 | ❌ |

## Encryption and digital signatures

| Feature | Status | Read | Write |
|---|---|---|---|
| ODF per-entry password encryption | ✅ | ✅ | ✅ |
| ODF encryption profiles | ✅ | ✅ | ✅ |
| Encrypted package mutation | 🟡 | ✅ | 🟡 |
| ODF document signatures | ✅ | ✅ | ✅ |
| Macro-signature metadata | 🟡 | ✅ | 🟡 |
| Certificate trust, revocation, and identity policy | ❌ | 🟡 | ❌ |
| Flat-document encryption and signatures | N/A | N/A | N/A |

## Microsoft-format structures

| Feature | Status | Read | Write |
|---|---|---|---|
| Compound File Binary storage and streams (opaque bytes only) | ❌ | 🟡 | 🟡 |
| OLE1/OLE2 embedded and linked objects (opaque bytes only) | ❌ | 🟡 | 🟡 |
| OLE property sets | ❌ | ❌ | ❌ |
| Microsoft Office encryption and data spaces | ❌ | ❌ | ❌ |
| Microsoft Office binary signatures | ❌ | ❌ | ❌ |
| VBA project streams and modules (opaque bytes only) | ❌ | 🟡 | ❌ |
| OfficeArt shapes and records (opaque bytes only) | ❌ | 🟡 | ❌ |
| OOXML DrawingML and extensions (opaque bytes only) | ❌ | 🟡 | ❌ |
| Excel binary chart/graphics structures (opaque bytes only) | ❌ | 🟡 | ❌ |
| EMF, EMF+, and WMF metafiles (opaque bytes only) | ❌ | 🟡 | 🟡 |
| OOXML-specific controls, modern comments, custom XML, and alternate content (opaque bytes only) | ❌ | 🟡 | ❌ |

## Validation and rendering

| Feature | Status | Read | Write |
|---|---|---|---|
| ODF version/conformance validation (not a schema validator) | 🟡 | 🟡 | 🟡 |
| Office-style rendering fidelity | ❌ | ❌ | ❌ |
| Recalculation of generated content | ❌ | ❌ | ❌ |
