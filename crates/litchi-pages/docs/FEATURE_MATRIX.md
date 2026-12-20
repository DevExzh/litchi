# Pages (`.pages`) Feature Matrix

✅ Supported · 🟡 Partial · ❌ Unsupported · N/A Not applicable

## Package and semantic reader

| Feature | Status | Read | Write |
|---|---|---|---|
| Pages package input and application detection | 🟡 | ✅ | 🟡 |
| Exact package no-op and source preservation | 🟡 | ✅ | ✅ |
| General package editing | ❌ | N/A | ❌ |
| Archive-free semantic document | ✅ | ✅ | N/A |
| Section selection and plain-text projection | ✅ | ✅ | N/A |
| Package metadata sidecars | 🟡 | ✅ | 🟡 |
| Validation and bounded resource accounting | 🟡 | ✅ | N/A |
| Unknown fields, opaque members, and preservation-only payloads (preserved, not interpreted) | 🟡 | ✅ | 🟡 |

## Existing-package text and document formatting

| Feature | Status | Read | Write |
|---|---|---|---|
| Plain text with tables, inline text boxes, footnotes, headers and footers | 🟡 | 🟡 | N/A |
| Markdown with anchored tables and text boxes | 🟡 | 🟡 | N/A |
| Body and section text (one plain-text splice per transaction) | 🟡 | ✅ | 🟡 |
| Section settings | 🟡 | ✅ | 🟡 |
| Section name and pagination settings | 🟡 | ✅ | 🟡 |
| Document and footnote formatter settings | 🟡 | ✅ | 🟡 |
| Section backgrounds (solid fills) | 🟡 | ✅ | 🟡 |
| Page layout | 🟡 | ✅ | 🟡 |
| Header and footer text in existing slots | 🟡 | ✅ | 🟡 |
| Body footnotes | 🟡 | ✅ | 🟡 |
| Body drawable stacking order | 🟡 | ✅ | 🟡 |
| Endnote text lifecycle | 🟡 | ✅ | 🟡 |

## Body tables

| Feature | Status | Read | Write |
|---|---|---|---|
| Body-table catalog, selection, and ownership discovery | 🟡 | ✅ | N/A |
| Body-table hidden rows and columns | 🟡 | ✅ | 🟡 |
| Table appearance | 🟡 | ✅ | 🟡 |
| Table dimensions | 🟡 | ✅ | 🟡 |
| Header, footer, freeze, and repeat settings | 🟡 | ✅ | 🟡 |
| Table name | 🟡 | ✅ | 🟡 |
| Persisted table sort configuration (cell data not sorted) | 🟡 | ✅ | 🟡 |
| Table title visibility and outline | 🟡 | ✅ | 🟡 |
| Table interactive lock state | 🟡 | ✅ | 🟡 |
| Body-table merged-cell geometry | 🟡 | ✅ | 🟡 |
| Table cell values, formulas, and rich formatting | 🟡 | ✅ | 🟡 |
| Formula evaluation | ❌ | ❌ | N/A |
| Body-table deletion | 🟡 | ✅ | 🟡 |
| Table and row/column structural CRUD | 🟡 | ✅ | 🟡 |

## Rich content and application features

| Feature | Status | Read | Write |
|---|---|---|---|
| Rich-text runs, styles, lists, links, and annotations | 🟡 | 🟡 | 🟡 |
| Rich-text revisions and inline-object editing | ❌ | N/A | ❌ |
| Images, audio, movies, and media assets | 🟡 | ✅ | 🟡 |
| Drawable geometry, text boxes, and shape lifecycle | 🟡 | ✅ | 🟡 |
| Group authoring | ❌ | N/A | ❌ |
| Charts and chart data (arrangement flags writable) | 🟡 | 🟡 | 🟡 |
| Comments | 🟡 | ✅ | 🟡 |
| Collaboration, revisions, and coauthoring | ❌ | ❌ | ❌ |
| Rendering and export | ❌ | ❌ | ❌ |
| Fresh package creation and structural document authoring | 🟡 | N/A | 🟡 |

## Security, durability, and interoperability

| Feature | Status | Read | Write |
|---|---|---|---|
| Password-protected or encrypted Pages packages | ❌ | ❌ | ❌ |
| External resources, actions, macros, controls, and embedded code (inert) | 🟡 | 🟡 | 🟡 |
| Fetching or executing external resources and embedded code | ❌ | N/A | N/A |
| Cryptographic signatures and trust | ❌ | ❌ | ❌ |
| Durable patch serialization, composition, merge, and history | ❌ | N/A | ❌ |
| Durable atomic filesystem save | 🟡 | N/A | 🟡 |
