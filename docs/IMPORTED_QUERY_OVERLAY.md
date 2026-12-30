# Archive-preserving edits of imported Access 2003 query SQL

The imported Access source remains a read-only archive. Besides creating
an independent native copy with a new name, select the imported query and
use the usual **Entwurfsansicht / Abfrageentwurf bearbeiten** action.
The same native SQL designer opens with the logical name and SQL
already supplied. Saving changed SQL creates the internal logical-name
SELECT overlay; closing without changes or saving unchanged rendered SQL
does not create one (including CRLF normalization in the text editor).
Further saves from the same designer update the logical query. Existing
references to the logical name use the edited native SQL; the source
archive is still inspectable alongside it. There is no separate activation
dialog. The current bounded implementation requires other open data
sheets/forms/reports to be closed before editing; this is a temporary
runtime restriction, not a claim about original Access behavior.

The bounded initial overlay supports a native compilable nonparameterized
SELECT and a successfully installed view with a readable schema.
The source is one exact UTF-8 Access SQL artifact: the same canonical
name, database hash and original SQL-byte hash are required. The initial
save and subsequent edits/revert capture the actual source revision and
expected active definition, reject stale input, and update the logical
query view catalogue under a savepoint. No action queries are run at
save. A missing, shadowed or cyclic edited view fails and rolls back.
Stale provenance cannot silently activate a native replacement.

The editable native QueryDef.SQL and query designer use the same guarded
overlay update; unknown original implicit-parameter overrides are not
invented. For unchanged SQL the already-proven original QueryDef
metadata may be read, subject to the same provenance checks as copies.
Normal Delete/Rename of an overlay is refused. Choose **Originalabfrage
wiederherstellen** on the active native query item and explicitly confirm
discarding the edited SQL to restore the verified original source. Normal
CopyObject of an active overlay creates an independent native SQL copy
with the overlay marker removed. Native query namespace generations
invalidate prior original/overlay QueryDef handles on activation and
restore, and dependent query views are reinstalled. Previously opened
snapshots are not retroactively rewritten.

Verification uses actual dependent SELECTs, a second project connection,
stale source/definition refusal, attempted unsupported action/missing
source, edit/restore, stored rows, usual GUI design/cancel/unchanged save/repeated save/copy/restore and the genuine
Kassa original qryMaxReNr aggregate. The exact original SQL and data stay
unchanged; no missing table or query is synthesized. Full arbitrary
Access 2003 object editing and Windows parity remain open.
