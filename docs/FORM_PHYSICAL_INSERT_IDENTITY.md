# Native form physical source and inserted row identity

Direct-table forms now read and mutate the physical main source explicitly.
Before loading and after user BeforeUpdate/Delete callbacks, a checked main-table
existence/TEMP-shadow boundary prevents mixing cached main values with another
same-name temporary source. Save checks again after evaluating field values.
An unavailable source or TEMP shadow refuses instead of writing another table.
Dirty buffers survive a refused save and can be saved after removing the shadow.

INSERT with supplied columns and DEFAULT VALUES both use RETURNING rowid, as
UPDATE already does. The form consumes exactly one non-NULL returned identity,
including the valid integer0, before completing counter synchronization. It no
longer depends on Qt's lastInsertId omission at0. DataEntry membership, selection,
snapshots and subsequent edits therefore retain that physical row. Delete uses
main qualification after the source check; its existing rollback/events remain.

This does not add writable form query sources, provider locking, drop/recreate
identity generations, exact native deletion errors or arbitrary trigger identity
rewrites. Record clipboard insertion is a separate path and is not changed here.

App/current-record/layout/delete/Currency-insert/update targets built. An initial
fixture compile used private C++ save/delete methods; it was corrected to actual
public VBA RunCommand/Dirty routes before any checks executed. One existing
five-check bundle passed5/5 in14.42s. Actual keyboard insertion of key0 in an entry
session, current selection/count, subsequent update, independent physical SQL,
shadowed save/delete refusal, unchanged main/TEMP data and retry after shadow
drop are covered alongside existing layout/form events and Currency checks.
No new CTest/catalog IDs;456/386/70 unchanged. Latest checked DEB/Originalc67cbd9e
predates these changes; no new Original/package/oracle claim in this scope.

## Unchanged original Kassa new-article route and calculated next key

The matching Access 11 handoff and original `frmArtikel` form/module bytes
are SHA-verified. Its visible `umsflArtikelneu` option-member MouseDown calls
the unchanged `ArtikelNEU_Click`, which invokes `DoCmd.GoToRecord , , acNewRec`.
The native regression verifies the actual press (before release) enters an
unsaved new-record slot; there is no dirty state or physical article-row write
from navigation alone.

The original unlinked `ufrmMaxArtNr` subform and its actual
`qryArtikelMaxArtNr` are separately source-hash checked. The latter selects
TOP 1 article number below 500000 in descending order; it is not the
unrestricted maximum. The real subform data and the parent's hidden
`=[ufrmMaxArtNr].[Form]![ArtikelNr]+1` calculated control agree with an
independent physical-table `MAX` under that same bound. The original new-record
procedure does not initialize its locked manual primary-key control: the
new draft's actual `ArtikelNr` is Null. This is a source workflow limitation,
not permission to unlock the original or insert a guessed original VBA step.

For the explicit synthetic save test only, the verified calculated key is
assigned through the form API (as original VBA can assign a locked control),
a neutral description is typed in the actual native TextBox, and the ordinary
native record-save button persists one real row on the disposable imported
project. The row's physical key, description and Boolean value are checked;
all preexisting article rows retain their exact typed digest. Then both
original helper controls are re-queried, and the aggregate and calculated
next key advance as expected. The savepoint is rolled back after closing the
form; the full original article-row digest is restored. No original data or
source is altered outside the disposable test copy. This does not claim that
unmodified original new-article UI assigns the key itself, or that its
separate legacy duplicate-PK PasteAppend workflow is resolved.

This extends the existing original layout corpus and pinned matching-source
form verification, without altering the 49 CTest targets or claiming complete
Access 2003 compatibility. References: [Access 2003 Form property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195905(v=office.11)),
[Access 2003 ControlSource](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224120(v=office.11)).

Validation: exact-handoff article-only diagnostic (including the asserted
locked Null draft key) and independent full cash-float-plus-article diagnostic
both exit zero. The article-number helper, original MouseDown new-record slot,
synthetic save, updated helper and complete article-row rollback pass. Fresh
Release production libraries/core tests and all four historical fixture hashes
pass; full Linux CI remains separate.
