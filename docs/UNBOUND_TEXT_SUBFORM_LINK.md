# Read-only query subforms linked to unbound text controls

Access 2003 permits a link master to be a form control. Previously the native
adapter only linked a physical master field and an integer query projection,
so the original Kassa `Münzliste` could not initialize its daily totals.

The new bounded path uses one explicitly unbound TextBox master and a flat,
read-only parameter-free query child with one exposed text output. Unknown
SQLite output types are supported only with runtime verification of all returned
keys: binary `StrComp` equality in the query, followed by exact non-Null QString
matching. Null, unsupported Variant types or absent values expose no unrelated
rows. Quoted text is escaped. No dynamic master becomes a physical write key.
The ordinary physical linked master proofs and write/edit/delete policies remain
unchanged. Committed user input, programmatic assignment, record navigation
and explicit Requery synchronize the read-only child snapshots.

The pinned original Access 11 handoff's `Tagesdatum` is an unbound TextBox;
all five child queries project `Datum` as formatted text (not a Date column).
The original preceding form's OpenForm handler, child OnOpen and OnCurrent,
actual keyboard date editing and original AfterUpdate procedure were exercised.
Five actual grouped query Currency sums match the original query results at the
selected existing date, and clearing the date empties all five linked rowsets.
The actual converted coin-list VBA function, called through Eval, initializes
13 Null denomination controls while preserving two entered counts and the
original calculated total of 7. The actual original coin table is empty, so
this tests a disposable unsaved draft, not an invented stored row. Original
source bytes, existing Kassa row digests and the coin journal are unchanged.
The final cash posting/receipt/print handler is not executed or claimed complete.
