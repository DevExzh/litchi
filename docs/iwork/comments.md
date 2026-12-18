# Comments, highlights and authors

A comment thread has an anchor, a storage object for its root, and
references to reply objects. The anchor determines the location in the
document. The text of a reply alone cannot reconstruct that location.

## Find an anchor

| Content | Path to the first storage |
| --- | --- |
| Drawing, including an audio or video object | Descend through its embedded drawable to tag 6. |
| Table cell | Read the [cell record](cells.md) comment key. Follow `TST.DataStore#19` to the comment list and look up that key in an entry's tag 1. Follow the same entry's tag 10. |
| Ranged text | Use `TSWP.StorageArchive#23` and its UTF-16 boundaries to locate the highlight. Follow its tag 1. Overlapping ranges have a separate representation. |

In a table, verify `TST.TableDataList#1 = 10`. Two tables may both use
key 1 for independent comments. The entry's tag 2 counts references and
can differ from the reply count. A separate `TST.CellArchive#23` slot
exists on the full cell message. The active tile layout does not require
a full cell message.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.DrawableArchive#6` | `comment` | Native | Thread root on this drawable. A movie can have a comment even when its content is audio only. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSWP.HighlightArchive#1` | `commentStorage` | Layout | Reference to the comment storage for a text range. A highlight can exist without comment text. |
| `TSWP.HighlightArchive#2` | `text_attribute_uuid_string` | Layout | String identity of the text attribute for this range. |

For a single stream of highlight boundaries, use the interval from one
start to the next start, excluding the latter. An entry with no object
clears the highlight. An interval cannot start or end inside a surrogate
pair. Preserve the overlapping table independently. Flattening two
overlapping intervals into a single active object can lose a thread.

## Read a thread

Type 3056 carries the body and thread structure. Traverse the tag 4
references in stored order. A reply is another storage with its own
author, time and UUID. Protect graph traversal against cycles and repeated
targets. A missing reply object leaves an unresolved reference.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSD.CommentStorageArchive#1` | `text` | Native | Body string for one comment. The field uses UTF-8 and can contain line breaks. |
| `TSD.CommentStorageArchive#2` | `creation_date` | Native | Creation instant for this entry, independent of its position in the thread. |
| `TSD.CommentStorageArchive#3` | `author` | Native | Reference to the annotation author, type 212. |
| `TSD.CommentStorageArchive#4` | `replies` | Native | Direct replies, each a reference to a type 3056 storage. |
| `TSD.CommentStorageArchive#5` | `storage_uuid` | Native | Storage UUID, distinct from the numeric IWA object identifier. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSP.Date#1` | `seconds` | Native | Binary64 seconds relative to 2001-01-01 00:00:00 UTC. Fractional seconds are possible. |

## Author registry

Start from the shared `TSK.DocumentArchive` embedded in the app's
document. A package can contain stale or unrelated author objects. Use
the registry owned by that document.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.DocumentArchive#7` | `annotation_author_storage` | Native | Reference to the document's annotation author registry, type 213. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.AnnotationAuthorStorageArchive#1` | `annotation_author` | Native | References to individual author objects, type 212. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSK.AnnotationAuthorArchive#1` | `name` | Native | Display name attached to the author. |
| `TSK.AnnotationAuthorArchive#2` | `color` | Native | Author color. Native RGB values include the color model, components, alpha and RGB space. |
| `TSK.AnnotationAuthorArchive#3` | `public_id` | Native | Optional single public identity string. |
| `TSK.AnnotationAuthorArchive#4` | `is_public_author` | Native | Explicit public-author flag. Its presence alone does not mean true. |
| `TSK.AnnotationAuthorArchive#5` | `public_ids` | Native | Repeated public identities. This can coexist with the single identity. |

Treat names, comment bodies and identity fields as private. Replacing the
visible name alone leaves public IDs, reply bodies and original object
identities in the file.

## Collaboration navigation

A collaboration activity can point back to a thread. Counting such events
as additional comments would duplicate the document's own thread graph.
In `TSCK.CommandActivityBehaviorArchive#2`, values 4 and 5 identify a
comment and a reply. The command can also carry a notification flag and
navigation data.

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.ActivityNavigationInfoArchive#100` | `comment_activity_navigation_info` | Layout | Comment navigation extension carried inside an activity. |

| Message and tag | Name | Basis | Meaning |
| --- | --- | --- | --- |
| `TSCK.CommentActivityNavigationInfoArchive#1` | `comment_id` | Layout | Comment identity in the activity stream. |
| `TSCK.CommentActivityNavigationInfoArchive#2` | `parent_uuid` | Layout | Parent UUID for navigation to the containing object. |
| `TSCK.CommentActivityNavigationInfoArchive#3` | `storage_uuid` | Layout | UUID of the referenced comment storage. A numeric object lookup alone cannot resolve this key. |
