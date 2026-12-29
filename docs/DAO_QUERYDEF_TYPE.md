# Native DAO QueryDef.Type

Anonymous/native owned QueryDefs now expose read-only Type as an Integer. The
Access compiler records the source kind before backend rewriting: SELECT0,
DELETE32, UPDATE48, INSERT/append64, SELECT INTO/make-table80, CREATE/ALTER/DROP96,
and outer UNION128. Top-level token inspection excludes strings/quoted identifiers
and nested set operations. Declared PARAMETERS are consumed first. Joined UPDATE
explicitly keeps48 even though its backend uses a materialized SELECT/CTE; TOP
and make-table rewriting likewise retain the source kind. Current plan copies and
owned SQL refreshes carry this metadata with the actual compiled query.

This is native statement-kind metadata, not a complete syntax-validation engine
or original Jet QueryDef metadata reconstruction. Non-owned named/imported sources
are explicitly3251 because missing Connect/passthrough/crosstab/procedure metadata
must not be guessed from SELECT text. Empty/unclassified native sources3251;
Type assignment383. Existing QueryDef workspace/connection/thread/closed and
named-generation guards still apply. Native short DAO QueryDefTypeEnum constants
are defined, including unsupported kinds; exposing constants does not implement
passthrough, crosstab, ODBCDirect, compound or procedure execution.

The existing DAO case verifies PARAMETERS/literal/nested-UNION/outer-UNION/TOP and
joined-UPDATE classification, then actually creates, inserts, updates, selects,
makes a table, deletes, alters and drops temporary native tables through one
changing QueryDef. Result9 is independently read through a real Recordset. An
owned VBA call checks dbQSelect/Integer identity; imported metadata refusal and
read-only assignment are checked. No extra CTest target/catalog point.

Targeted core/DAO/query3/3 (2.25 s), fresh GUI-free1/1 (2.75 s), current Debian
package/build-ID/SQLite3.54.1 and four original fixture hashes passed. Last full
baseline48/48 (85.02 s), not rerun after this bounded extension. F068/F121 remain
open; fixed456/384/72 unchanged. No Windows Access2003 execution oracle.

References: [QueryDef.Type](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/querydef-type-property-dao),
[QueryDefTypeEnum](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/querydeftypeenum-enumeration-dao).

## Proven original Access 11 query metadata (30 December 2026)

The optional bridge DAO metadata sidecar now supplies Type for an imported
named QueryDef when the provenance is demonstrably intact. The query must
be a unique original source-only access-query-sql artifact, with its exact
canonical UTF-8 SQL bytes and a valid source database SHA-256. A unique
metadata-only access-dao-field-metadata sidecar must carry that same source
database hash, the expected format and records_executed=false. Its unique
matching query entry must have the exact canonical name, recognized DAO
integer type and SHA-256 of those same UTF-8 SQL bytes. The classification
is read from the recorded DAO metadata, not inferred from the backend SQL.
Duplicate entries, a missing/failed sidecar, differing database or SQL
hashes, invalid codes and metadata indicating query execution are refused.
An imported QueryDef whose temporary SQL changes cannot retain the
original Type.

A metadata-proven imported definition may expose Name, SQL and Type even if
its SQL cannot be compiled by LinAccess. The original compilation error is
retained and rethrown for execution or plan-dependent operations. This is
metadata inspection only; it does not add passthrough, crosstab or other
unsupported SQL execution. Native owned/anonymous classifications and
previous imported-without-provenance refusal remain unchanged.

Synthetic DAO tests check exact Integer SELECT and UPDATE metadata, genuine
SELECT execution, a metadata-proven crosstab refusal on OpenRecordset,
source-hash and SQL-hash mismatch, duplicate entry/sidecar, invalid type,
records_executed flag, read-only Type and temporary modified SQL refusal.
The original pinned Access 11 two-database handoff has 117 matched query
definitions in total: Keksrezepte 19 SELECT, Kassa 96 SELECT and 2 UPDATE.
The exact-handoff verifier checks both MDB/manifest and artifact hashes,
then reads every recorded Type in an independent disposable artifact-only
database. No source table is imported for this check and no original query
or VBA is executed; only safe counts are printed. Existing actual original
cash/article and report checks remain separate.

These 117 proven original metadata entries are not 117 successful query
executions. General original field/parameter metadata, source replacement
generation and complete Jet grammar remain open.

## Proven original QueryDef.Fields

The same exact database/SQL provenance now authorizes a nonempty complete
`metadata_only` Fields snapshot. Original order, names, DAO type, size and
SourceTable/SourceField come from the original DAO values, including explicit
zero sizes and empty origins for computed fields. Duplicate names, malformed
entries and partial/empty snapshots do not replace the existing supported
native field inference. A complete snapshot can expose Fields even when the
original SQL is not executable by the backend. It cannot authorize execution.
Changing/removing the evidence or changing SQL invalidates prior field
objects when the metadata contract changes; read-only field properties and
schema/rollback generation checks remain enforced.

The exact-source metadata test compares each field, independently of physical
source tables, recordsets or query execution: 553 fields from 63 Kassa queries
and four fields from one Keks query. The remaining empty snapshots are not
claimed as complete or substituted for the existing query inference. General
Parameter metadata, property collections, updateability, and complete SQL
execution remain separate requirements.
