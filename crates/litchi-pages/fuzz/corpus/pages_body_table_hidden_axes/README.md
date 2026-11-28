# `pages_body_table_hidden_axes` seeds

Hand-written fixture descriptors for the `pages_body_table_hidden_axes` target.
Each seed isolates one case.

Descriptor layout:

- Byte 4, modulo the mode count, selects a malformed graph or wire mode
  (table below); the earlier bytes select the command, table and axis shape.
- The low nibble of byte 8 selects the package-size limit: `0` is exactly the
  source length, `1` the source length plus one, larger values a smaller limit.

| Mode | Case |
| ---: | --- |
| 1-7 | missing root, body, attachment, drawable, model, UID map or formula owner |
| 8-10 | duplicate model, table info or formula owner |
| 11-12, 32 | duplicate active state; wrong or invalid owner UUID; wrong active UUID |
| 13-15 | UID-map length or permutation; unknown or invalid axis UUID |
| 16-20 | wrong direction; wrong message type; dangling reference; duplicate name; shared owner |
| 21-26 | duplicate field; wrong wire type; truncation; malformed field-70 group; non-canonical wire; invalid UTF-8 |
| 27-28 | missing filter owner; cross-component alias |
| 29-30 | hidden-axis bounds; row/column count overflow |
| 31-34 | all-zero UUID; wrong active UUID; UID map of type 6005; dangling formula dependency |
| 35-38 | missing or misplaced model field-46 metadata; missing table-info field-6 metadata; filter dependency metadata |

Valid seeds cover ownerless and existing owners, row/column/both-axis state,
filtered, pivot and locked tables, each command, name and index selectors,
non-identity UID maps, and the package-limit boundaries.
