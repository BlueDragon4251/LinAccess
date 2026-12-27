# Native document copies, rename and deletion

The actual project Navigator supports **Ansicht → Abfrage/Formular/Bericht
kopieren**, **Formular/Bericht umbenennen**, and **Formular/Bericht löschen**.
These are native design-catalog operations, not writes to an original MDB
or ACCDB. The copy is a separate saved definition, not an alias or a copy
of the underlying table rows. Selecting a native query and copying it also
preserves the query's saved datasheet page layout. Native form/report
definitions, including their VBA, layout, report grouping/page configuration
and native field binding, are copied as stored. No copied source is executed
by the copy operation.

The same-project subset of
[Access 2003 CopyObject](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212269(v=office.11))
is wired through actual VBA/DoCmd, the standard-module object and supported
native macros. It requires the destination database argument to be omitted
or empty, an explicit new name, source object type (acQuery, acForm or
acReport) and source name. For example, in a native project:

```vb
DoCmd.CopyObject , "Edited invoice form", acForm, "Invoice form"
DoCmd.Rename "Renamed invoice form", acForm, "Edited invoice form"
DoCmd.DeleteObject acForm, "Renamed invoice form"
```

[Access 2003 Rename](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220691(v=office.11))
and native DeleteObject now support owned form/report designs as well as
their existing table/query paths. The implementation is bounded: no
cross-database CopyObject, implicit selected-object method, imported
design rewriting, Access Name AutoCorrect, class/module copying or
original-format writeback. Other saved SQL, VBA, subform links and document
references are not silently changed. This does not claim exact Access 2003
name/error/dialog compatibility.

Every native document change uses the selected exact stored revision and
a SQLite savepoint; imported/case-insensitive conflicts are refused.
Open, hidden or embedded forms/reports must be closed before rename or
deletion. A GUI deletion requires explicit Yes; the default is No.
A configured native startup form's reference follows a rename in the same
transaction and is cleared by an explicitly confirmed deletion. If that
update cannot be completed, the entire object change rolls back. A query
copy's stored page-layout option is copied without overwriting an orphaned
destination setting. Existing source definitions and table data stay intact.

The extended actual mainwindow_documents case starts from the same
independently authored two-table project, uses the real GUI to cancel and
then create a form copy, creates a report copy through the standard-module
DoCmd interface and a query copy through actual named-argument VBA, and
uses a native macro for another report copy. It verifies exact stored
definitions, copied query page layout, external-destination refusal without
creating a file, case collisions and refusal to replace an imported name.
It verifies the startup selector follows the renamed copy, loaded-object
refusal, explicit No/Yes deletion, actual output total from a renamed
report, and existing DAO query deletion clearing the copied page layout.
All scratch objects are removed; the authored original objects and four
data rows survive. The old unsupported-type probe now uses a genuinely
still-unsupported module rename rather than a newly supported form type.

Local mainwindow_documents (27.59 s), core_tests (1.11 s) and
access_2003_layouts (23.74 s) passed after the actual runtime and desktop
were rebuilt. The complete Linux matrix and package checks remain the
exact-commit acceptance gate; the installed visible application is not
claimed merely from the offscreen tests.
