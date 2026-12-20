# Keynote Feature Matrix

✅ Supported · 🟡 Partial · ❌ Unsupported · N/A Not applicable

## Package and semantic projection

| Feature | Status | Read | Write |
|---|---|---|---|
| Existing `.key` ZIP from path or bytes | ✅ | ✅ | N/A |
| Exact retained-package streaming | ✅ | N/A | ✅ |
| Archive-free ZIP or package-directory semantic presentation | ✅ | ✅ | N/A |
| Semantic show, slide order, text, notes, media/build summaries (selected content) | 🟡 | ✅ | N/A |
| Unknown ZIP members, IWA components, and protobuf fields (preserved, not interpreted) | 🟡 | ✅ | 🟡 |
| Source-bound transactions and reversible patches (one operation per commit) | 🟡 | ✅ | 🟡 |
| Fresh `.key` package creation | 🟡 | N/A | 🟡 |
| Durable patch serialization, composition, merge, and history | ❌ | N/A | ❌ |
| Durable atomic filesystem save | 🟡 | N/A | 🟡 |
| Metadata and properties sidecar | 🟡 | ✅ | 🟡 |

## Slides, text, settings, and playback state

| Feature | Status | Read | Write |
|---|---|---|---|
| Slide selection by position or unique navigator name | ✅ | ✅ | N/A |
| Existing slide skip/include state | ✅ | ✅ | ✅ |
| Existing slide move/reorder (flat slide topology) | 🟡 | ✅ | 🟡 |
| Existing slide deletion (not the last slide) | 🟡 | ✅ | 🟡 |
| Slide insertion, duplication, or fresh slide creation | 🟡 | N/A | 🟡 |
| Grouped shape text | 🟡 | 🟡 | N/A |
| Slide table text and stored formula results | 🟡 | 🟡 | N/A |
| Markdown with slide shapes and table text | 🟡 | 🟡 | N/A |
| Existing title/body placeholder plain text | 🟡 | ✅ | 🟡 |
| Existing speaker notes text | 🟡 | ✅ | 🟡 |
| Creating absent speaker notes | 🟡 | N/A | 🟡 |
| Per-slide placeholder visibility | 🟡 | ✅ | 🟡 |
| Rich-text storage inspection and plain-text projection | 🟡 | ✅ | N/A |
| Rich-text styles, lists, and links | 🟡 | 🟡 | 🟡 |
| Rich-text revisions and inline-object editing | ❌ | N/A | ❌ |
| Show dimensions and playback settings | 🟡 | ✅ | 🟡 |
| Slide transitions | 🟡 | ✅ | 🟡 |
| Slide backgrounds (none, solid, and gradient fills) | 🟡 | ✅ | 🟡 |
| Builds and animation summaries | 🟡 | ✅ | ❌ |
| Existing build playback order | 🟡 | ✅ | 🟡 |
| Shapes, lines, transforms, and z-order editing | 🟡 | ✅ | 🟡 |
| Group authoring | ❌ | N/A | ❌ |
| Masters, templates, themes, layouts, guides, and inheritance authoring | ❌ | 🟡 | ❌ |
| Comments | 🟡 | ✅ | 🟡 |
| Collaboration and coauthoring | ❌ | ❌ | ❌ |

## Tables

| Feature | Status | Read | Write |
|---|---|---|---|
| Table selection/discovery in an existing slide | 🟡 | 🟡 | N/A |
| Table name | 🟡 | ✅ | 🟡 |
| Table title visibility/settings | 🟡 | ✅ | 🟡 |
| Table appearance and style metadata | 🟡 | ✅ | 🟡 |
| Table dimensions and sizes | 🟡 | ✅ | 🟡 |
| Header/footer/freeze/repeat settings | 🟡 | ✅ | 🟡 |
| Table lock state | 🟡 | ✅ | 🟡 |
| Persisted table sort configuration | 🟡 | ✅ | 🟡 |
| Physical table row sorting ("Sort Now") on existing tables | 🟡 | 🟡 | 🟡 |
| Existing table-cell Number display format | 🟡 | ✅ | 🟡 |
| Slide-table merged-cell geometry | 🟡 | ✅ | 🟡 |
| Cell mutations, formulas, formats, and row/column topology | 🟡 | ✅ | 🟡 |
| Formula evaluation | ❌ | ❌ | N/A |

## Charts

| Feature | Status | Read | Write |
|---|---|---|---|
| Existing slide chart catalog and visible titles | 🟡 | ✅ | 🟡 |
| Existing chart captions | 🟡 | ✅ | 🟡 |
| Existing chart axis titles | 🟡 | ✅ | 🟡 |
| Existing primary value-axis settings | 🟡 | ✅ | 🟡 |
| Existing chart Arrange interaction flags | 🟡 | ✅ | 🟡 |
| Existing chart legend visibility | 🟡 | ✅ | 🟡 |
| Chart data, series, types, legend layout/styles, and chart CRUD | 🟡 | 🟡 | 🟡 |
| Formula-backed series evaluation | ❌ | ❌ | N/A |

## Movies, images, audio, and soundtrack

| Feature | Status | Read | Write |
|---|---|---|---|
| Existing movie/audio drawable inventory and metadata | 🟡 | ✅ | N/A |
| Existing movie title and caption | 🟡 | ✅ | 🟡 |
| Existing file-backed movie geometry and transform | 🟡 | ✅ | 🟡 |
| Existing file-backed movie/audio playback settings | 🟡 | ✅ | 🟡 |
| Existing slide movie/audio content and movie poster bytes | 🟡 | ✅ | 🟡 |
| Image/movie/audio bytes and generic asset insertion/replacement/deletion | 🟡 | ✅ | 🟡 |
| Existing soundtrack playback settings | 🟡 | ✅ | 🟡 |
| Existing soundtrack media-reference order | 🟡 | ✅ | 🟡 |
| Existing soundtrack audio item lifecycle | 🟡 | ✅ | 🟡 |
| Soundtrack creation | ❌ | N/A | ❌ |

## Security, limits, and explicit non-goals

| Feature | Status | Read | Write |
|---|---|---|---|
| ZIP/IWA/wire/semantic resource ceilings | 🟡 | ✅ | 🟡 |
| Safe regular-file path input | ✅ | ✅ | N/A |
| Encrypted/password-protected packages | ❌ | ❌ | ❌ |
| Digital signatures and trust verification | ❌ | ❌ | ❌ |
| External links/resources, actions, and playback targets (inert) | 🟡 | 🟡 | ❌ |
| Macros, scripts, controls, and embedded code execution | ❌ | 🟡 | ❌ |
| Rendering, layout calculation, playback, PDF/HTML export, and automation | ❌ | ❌ | ❌ |
