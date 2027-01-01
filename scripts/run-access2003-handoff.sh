#!/usr/bin/env bash
# Read the user's explicitly published, pinned test handoff without copying
# the database into development history or emitting data/report contents.
set -euo pipefail
build=$(realpath "${1:-build}")
work=$(mktemp -d)
trap 'rm -rf -- "$work"' EXIT
revision=8db1a778b5c7a17d1440e3681750057f4daae2f5
prefix=handoffs/20261229T134322Z-a7479729
archive=LinAccess-Handoff-20261229T134322Z-a7479729.zip
if [[ -n ${LINACCESS_HANDOFF_ARCHIVE:-} ]]; then
    cp -- "$LINACCESS_HANDOFF_ARCHIVE" "$work/$archive"
else
    git fetch --no-tags --depth=1 https://github.com/BlueDragon4251/LinAccess.git "$revision"
    test "$(git rev-parse FETCH_HEAD)" = "$revision"
    git show "$revision:$prefix/$archive" >"$work/$archive"
fi
python3 - "$work/$archive" "$work/payload" <<'PY'
import hashlib, json, pathlib, shutil, stat, sys, zipfile
path, dest = map(pathlib.Path,sys.argv[1:])
digest=lambda data:hashlib.sha256(data).hexdigest()
assert digest(path.read_bytes())=="99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac"
with zipfile.ZipFile(path) as archive:
    entries, seen, size = {},set(),0
    for entry in archive.infolist():
        name=entry.filename.replace('\\','/')
        assert not name.startswith('/') and ':' not in name and all(p not in ('.','..','') for p in name.rstrip('/').split('/'))
        assert name.casefold() not in seen and not stat.S_ISLNK(entry.external_attr>>16)
        seen.add(name.casefold())
        if entry.is_dir() or name.endswith('/'):continue
        assert not entry.flag_bits&1
        size+=entry.file_size;assert size<100_000_000 and len(seen)<1000
        entries[name]=entry
    manifest=json.loads(archive.read(entries['SHA256SUMS.json']).decode('utf-8-sig'))
    assert len(manifest)==len(entries)-1 and set(x['path'] for x in manifest)==set(entries)-{'SHA256SUMS.json'}
    for record in manifest:
        entry=entries[record['path']]
        assert entry.file_size==record['bytes'] and digest(archive.read(entry))==record['sha256']
    h=json.loads(archive.read(entries['handoff.json']).decode('utf-8-sig'))
    assert h['format']=='linaccess-handoff-v1' and h['id']=='20261229T134322Z-a7479729'
    assert not h['external_or_credential_connection']
    k=next(x for x in h['databases'] if x['filename']=='Kassa_CSE_V2.0.mdb')
    assert k['folder']=='database-002' and k['sha256']=='d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102'
    r=next(x for x in h['databases'] if x['filename']=='Keksrezepte.mdb')
    assert r['folder']=='database-001' and r['sha256']=='04a0ce0a02ce410575aa4317f503964a35e522f24aa88bfe847b7fcbf7aeb01f'
    for name,entry in entries.items():
        if not name.startswith(('database-002/','database-001/')):continue
        target=dest.joinpath(*name.split('/'));target.parent.mkdir(parents=True,exist_ok=True)
        with archive.open(entry) as source,target.open('xb') as output:shutil.copyfileobj(source,output)
print('Pinned Access 11 handoff SHA and all member hashes verified.')
PY
if [[ ${2:-} == --verify-only ]]; then exit 0; fi
run_exact_query_inventory() {
    local querystatus=0
    QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 300 "$build/linaccess_exact_query_inventory_tests" "$work/payload/database-002/bridge" "$work/payload/database-002/Kassa_CSE_V2.0.mdb" "$work/payload/database-002/access11-inventory.json" >"$work/exact-query-inventory.log" 2>&1 || querystatus=$?
    python3 - "$work/exact-query-inventory.log" <<'PY_QUERY_INVENTORY'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    if re.fullmatch(r'Exact Kassa query class: [a-z_0-9]+=\d+',line):print(line)
    if line in ('Exact Kassa query inventory: 100 catalog entries, 98 hash-matched Bridge SQL sources, 2 MDBTools lookup sources; original unchanged.', 'Exact original TOP 1 login: one actual ranked row, twelve qualified labels and independent values verified', 'Exact original joined invoice update: 40 ambiguous source dates, 76 affected candidate target rows; independent conflict check'):print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY_QUERY_INVENTORY
    echo "Exact-source full query inventory exit status: $querystatus"
    return "$querystatus"
}
if [[ ${2:-} == --query-inventory-only ]]; then run_exact_query_inventory; exit 0; fi
run_table_defaults() {
    local folder=$1 filename=$2 tablestatus=0
    QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 240 "$build/linaccess_access_layout_tests" "$work/payload/$folder/bridge" "$work/payload/$folder/$filename" --table-defaults-only >"$work/table-defaults-$folder.log" 2>&1 || tablestatus=$?
    python3 - "$work/table-defaults-$folder.log" <<'PY_TABLE_DEFAULTS'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    line=line.strip()
    if re.fullmatch(r'Original table defaults: source=(?:Kassa|Keks); tables=[0-9]+; fields=[0-9]+; explicit=[0-9]+; empty=[0-9]+; empty-unavailable=[0-9]+; implicit-boolean=[0-9]+',line):print(line)
    if re.fullmatch(r'Original omitted-field insert: source=(?:Kassa|Keks); verified defaults=[0-9]+; rollback verified',line):print(line)
    if re.fullmatch(r'Original field constraints: source=(?:Kassa|Keks); required=[0-9]+; allow-zero-length=[0-9]+',line):print(line)
    if re.fullmatch(r'Original form snapshot field metadata: source=(?:Kassa|Keks); verified fields=[0-9]+; unsupported validation refused',line):print(line)
    if line=='Original absent text constraints: two empty strings refused, Null accepted, rollback verified':print(line)
    if re.fullmatch(r'Original field presentation: source=(?:Kassa|Keks); properties=[0-9]+; lookup-fields=[0-9]+',line):print(line)
    if line=='Original Keks lookup: stored key, displayed caption, stale choice refusal and physical update verified':print(line)
    if re.fullmatch(r'Original Kassa article lookup: rows=[0-9]+; two visible columns; stale numeric witness refused; pending key reverted',line):print(line)
    if line=='Original Kassa Value List: four choices; free text; Null distinct from empty; pending changes reverted':print(line)
    if re.fullmatch(r'Original Kassa invoice lookup: keys=[0-9]+; missing alternate source not substituted',line):print(line)
    if line=='Original Kassa numeric lookup: 15 choices; invalid text refused; open numeric key buffered and reverted':print(line)
    if re.fullmatch(r'Original Kassa DecimalPlaces: Fixed verified on [0-9]+ rows; General Number unchanged; edit/clipboard preserved',line):print(line)
    if re.fullmatch(r'Original textbox precision: source=(?:Kassa|Keks); explicit Fixed controls=[0-9]+',line):print(line)
    if re.fullmatch(r'Original EnterKeyBehavior: source=(?:Kassa|Keks); forms=[0-9]+; enabled text controls=[0-9]+',line):print(line)
    if re.fullmatch(r'Original explicit field defaults: source=(?:Kassa|Keks); typed=[0-9]+; absent=[0-9]+; implicit-boolean-refused=[01]',line):print(line)
    if line=='Original Kassa closeout: opening, five date-linked sums, cleared date, original coin normalization and total verified; rollback unchanged':print(line)
    if line=='Original Kassa coin journal report: 7 source rows, 7 PDF pages, 6 date strings and 51 detail/group amount occurrences verified; source unchanged':print(line)
    if line=='Original Kassa coin journal report: 12 exact footer bands and 32 group amounts on their expected pages; 19 detail amount occurrences verified':print(line)
    if re.fullmatch(r'Coin report footer structure: page [0-9]+, ordinal [12], captions [0-9]+, currency symbols [0-9]+, expected [0-9]+',line):print(line)
    if re.fullmatch(r'Coin report footer amount multiplicity: page [0-9]+, ordinal [12], occurrences [0-9]+, expected [0-9]+',line):print(line)
    if line=='Original Kassa saved query copy: exact SQL source, independent native edit, physical result and unchanged archive verified':print(line)
    if line=='Original Kassa copied QueryDef metadata: type, field declarations and implicit parameter verified; edited metadata invalidated':print(line)
    if line=='Original Kassa logical query overlay: edited aggregate and restored source results verified; archive unchanged':print(line)
    if line=='Original Kassa imported table copy: 27 fields, 7 rows, exact Currency edit, default/index metadata and source rollback verified':print(line)
    if line=='Original Kassa imported table rename: exact 27 field declarations, index, 7 rows and Currency preserved; old field handle invalidated; source unchanged':print(line)
    if line=='Original Kassa imported field rename: one changed field name, 27 declarations, seven rows and exact Currency preserved; source unchanged':print(line)
    if line=='Original Kassa imported counter copy: 1000 source rows, independent allocation, both source frontiers unchanged and rollback verified':print(line)
    if line=='Original Kassa imported counter rename: 1000 rows and both frontiers preserved; new allocation and old identity removal verified':print(line)
    if line=='Original Kassa counter table field rename: ordinary Long field and generated ID renamed; 1000 original rows, both frontiers and independent next ID verified':print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY_TABLE_DEFAULTS
    echo "Exact-source table defaults verification $folder exit status: $tablestatus"
    return "$tablestatus"
}
if [[ ${2:-} == --table-defaults-only ]]; then
    tableoverall=0
    run_table_defaults database-001 Keksrezepte.mdb || tableoverall=$?
    run_table_defaults database-002 Kassa_CSE_V2.0.mdb || tableoverall=$?
    exit "$tableoverall"
fi
run_original_defaults() {
    defaultstatus=0
    QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 120 "$build/linaccess_access_layout_tests" "$work/payload/database-002/bridge" "$work/payload/database-002/Kassa_CSE_V2.0.mdb" --original-defaults-only >"$work/defaults.log" 2>&1 || defaultstatus=$?
    python3 - "$work/defaults.log" <<'PY_DEFAULTS'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    line=line.strip()
    if re.fullmatch(r'Original DefaultValue metadata retained: [0-9]+; unbound literal initializations: [0-9]+; unsupported control adapters: [0-9]+',line):print(line)
    if re.fullmatch(r'Original Locked metadata retained: forms=[0-9]+; textboxes=[0-9]+; subforms=[0-9]+; other=[0-9]+',line):print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY_DEFAULTS
    echo "Exact-source original defaults verification exit status: $defaultstatus"
}
if [[ ${2:-} == --defaults-only ]]; then run_original_defaults; exit "$defaultstatus"; fi
metadataoverall=0
# Inspect actual DAO metadata for both selected databases without executing
# any stored SQL or importing data into the development checkout.
for folder in database-001 database-002; do
    filename=Keksrezepte.mdb
    if [[ $folder == database-002 ]]; then filename=Kassa_CSE_V2.0.mdb; fi
    metastatus=0
    QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 90 "$build/linaccess_access_layout_tests" "$work/payload/$folder/bridge" "$work/payload/$folder/$filename" --query-type-metadata-only >"$work/querytype-$folder.log" 2>&1 || metastatus=$?
    python3 - "$work/querytype-$folder.log" <<'PY_TYPE'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    line=line.strip()
    if re.fullmatch(r'Exact original QueryDef.Parameters: source=(?:Kassa|Keks), queries=[0-9]+, parameters=[0-9]+, bound=[0-9]+; names and types verified, unbound values refused',line):print(line)
    if re.fullmatch(r'Exact original QueryDef.Fields: source=(?:Kassa|Keks), queries=[0-9]+, fields=[0-9]+; names, types, sizes and origins verified',line):print(line)
    if re.fullmatch(r'Exact original QueryDef.Type: source=(?:Kassa|Keks), queries=[0-9]+, select=[0-9]+, update=[0-9]+; matching SQL provenance, no query executed',line):print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY_TYPE
    echo "Exact-source query type verification $folder exit status: $metastatus"
    if (( metastatus != 0 )); then metadataoverall=$metastatus; fi
done
if [[ ${2:-} == --query-type-only ]]; then exit "$metadataoverall"; fi
run_exact_query_inventory || metadataoverall=$?
# Kassa is checked inside its already-imported cash workflow below.
run_table_defaults database-001 Keksrezepte.mdb || metadataoverall=$?
recipeui=0
LINACCESS_RECIPE_MDB="$work/payload/database-001/Keksrezepte.mdb" QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 120 "$build/linaccess_real_bridge_tests" "$work/payload/database-001/bridge" 28 4 1 19 2 0 >"$work/recipe-ui.log" 2>&1 || recipeui=$?
python3 - "$work/recipe-ui.log" <<'PY_RECIPE_UI'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    if line=='Original Keks EnterKeyBehavior: 3 live control properties verified; bound source fields absent, no editing attempted':print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY_RECIPE_UI
echo "Exact-source recipe form verification exit status: $recipeui"
if (( recipeui != 0 )); then metadataoverall=$recipeui; fi
run_original_defaults
status=0
QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 240 "$build/linaccess_access_layout_tests" "$work/payload/database-002/bridge" "$work/payload/database-002/Kassa_CSE_V2.0.mdb" --receipt-metadata-only >"$work/test.log" 2>&1 || status=$?
python3 - "$work/test.log" <<'PY'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    line=line.strip()
    if re.fullmatch(r'Recovered receipt (BON|A4) (verified-groups=[35]|embedded-raster=946x396|bounds=(?:source|widget)-(?:Label|TextBox|Rectangle|Line|Image)(?:--?[0-9]+){6}|output=pdf pages=[0-9]+ bounds=A4 profile=A4-portrait-10mm|output=refused guard=(?:[A-Za-z]+) profile=A4-portrait-10mm)',line):
        print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY
echo "Exact-source report verification exit status: $status"
# Independently exercise the actual matching-source form and its synthetic
# authenticated variants; do not skip this diagnostic when the report fails.
cashstatus=0
QT_QPA_PLATFORM=offscreen LC_ALL=C.UTF-8 timeout 360 "$build/linaccess_access_layout_tests" "$work/payload/database-002/bridge" "$work/payload/database-002/Kassa_CSE_V2.0.mdb" --cash-float-only >"$work/cash-test.log" 2>&1 || cashstatus=$?
python3 - "$work/cash-test.log" <<'PY_CASH'
import pathlib,re,sys
for line in pathlib.Path(sys.argv[1]).read_text(errors='replace').splitlines():
    line=line.strip()
    if line in (
        'Original ufrmJournal control focus: 59960 rows, separate VBA caller, exact visible fields and hidden ID refusal verified',
        'Original ufrmJournal sort: 59960 actual Currency values in both orders, hidden primary-key anchor and read-only state verified',
        'Original register embedded journal: focused ActiveDatasheet, sort, FindRecord, Copy, SelectAll and read-only action refusal verified without parent changes',
        'Original register embedded journal navigation: visible control, first/next/previous/last, record 30000 and named parent refusal verified',
        'Original cash-float InputBox: actual cancellation, unchanged cash/invoice/basket rows and restored focus verified.',
        'Synthetic-authentication cash-float test: positive and negative exact Currency bookings, actual two dialogs, journal/invoice/header writes and rollback verified.',
        'Recovered cash float: exact-source original Cancel and synthetic-authentication positive/negative bookings; rollback verified.',
        'Original article search: name, EAN and supplier fields switch on MouseDown before group selection; article row digest unchanged.',
        'Original article selection: name and EAN navigate to actual selected records; supplier missing control refuses without changing record; row digest unchanged.',
        'Original article description Dirty: prior value preserved, draft undone; rows unchanged',
        'Original article VBA Text Dirty: accepted value preserved, draft undone; rows unchanged',
        'Original article typed fields Dirty and Undo: prior typed values restored; rows unchanged',
        'Original article AutoExpand: unique typed prefix completed and navigated to actual key; rows unchanged',
        'Original cash GegebenDisp GotFocus: prior unbound amount cleared; rows unchanged',
        'Original article new: original MouseDown opens an unsaved draft, synthetic assigned key and saved article, helper requery and exact rollback verified.'):
        print(line)
    if re.fullmatch(r'(?:Original InputBox cancel|Synthetic cash-float path): status=[0-9]+, error=[0-9]+, line=[0-9]+, dialogs=[0-9]+, unexpected=[01]',line):print(line)
    if re.fullmatch(r'Original table defaults: source=(?:Kassa|Keks); tables=[0-9]+; fields=[0-9]+; explicit=[0-9]+; empty=[0-9]+; empty-unavailable=[0-9]+; implicit-boolean=[0-9]+',line):print(line)
    if re.fullmatch(r'Original omitted-field insert: source=(?:Kassa|Keks); verified defaults=[0-9]+; rollback verified',line):print(line)
    if re.fullmatch(r'Original field constraints: source=(?:Kassa|Keks); required=[0-9]+; allow-zero-length=[0-9]+',line):print(line)
    if re.fullmatch(r'Original form snapshot field metadata: source=(?:Kassa|Keks); verified fields=[0-9]+; unsupported validation refused',line):print(line)
    if line=='Original absent text constraints: two empty strings refused, Null accepted, rollback verified':print(line)
    if re.fullmatch(r'Original field presentation: source=(?:Kassa|Keks); properties=[0-9]+; lookup-fields=[0-9]+',line):print(line)
    if line=='Original Keks lookup: stored key, displayed caption, stale choice refusal and physical update verified':print(line)
    if re.fullmatch(r'Original Kassa article lookup: rows=[0-9]+; two visible columns; stale numeric witness refused; pending key reverted',line):print(line)
    if line=='Original Kassa Value List: four choices; free text; Null distinct from empty; pending changes reverted':print(line)
    if re.fullmatch(r'Original Kassa invoice lookup: keys=[0-9]+; missing alternate source not substituted',line):print(line)
    if line=='Original Kassa numeric lookup: 15 choices; invalid text refused; open numeric key buffered and reverted':print(line)
    if re.fullmatch(r'Original Kassa DecimalPlaces: Fixed verified on [0-9]+ rows; General Number unchanged; edit/clipboard preserved',line):print(line)
    if re.fullmatch(r'Original textbox precision: source=(?:Kassa|Keks); explicit Fixed controls=[0-9]+',line):print(line)
    if re.fullmatch(r'Original EnterKeyBehavior: source=(?:Kassa|Keks); forms=[0-9]+; enabled text controls=[0-9]+',line):print(line)
    if re.fullmatch(r'Original explicit field defaults: source=(?:Kassa|Keks); typed=[0-9]+; absent=[0-9]+; implicit-boolean-refused=[01]',line):print(line)
    if line=='Original Kassa closeout: opening, five date-linked sums, cleared date, original coin normalization and total verified; rollback unchanged':print(line)
    if line=='Original Kassa coin journal report: 7 source rows, 7 PDF pages, 6 date strings and 51 detail/group amount occurrences verified; source unchanged':print(line)
    if line=='Original Kassa coin journal report: 12 exact footer bands and 32 group amounts on their expected pages; 19 detail amount occurrences verified':print(line)
    if re.fullmatch(r'Coin report footer structure: page [0-9]+, ordinal [12], captions [0-9]+, currency symbols [0-9]+, expected [0-9]+',line):print(line)
    if re.fullmatch(r'Coin report footer amount multiplicity: page [0-9]+, ordinal [12], occurrences [0-9]+, expected [0-9]+',line):print(line)
    if line=='Original Kassa saved query copy: exact SQL source, independent native edit, physical result and unchanged archive verified':print(line)
    if line=='Original Kassa copied QueryDef metadata: type, field declarations and implicit parameter verified; edited metadata invalidated':print(line)
    if line=='Original Kassa logical query overlay: edited aggregate and restored source results verified; archive unchanged':print(line)
    if line=='Original Kassa imported table copy: 27 fields, 7 rows, exact Currency edit, default/index metadata and source rollback verified':print(line)
    if line=='Original Kassa imported table rename: exact 27 field declarations, index, 7 rows and Currency preserved; old field handle invalidated; source unchanged':print(line)
    if line=='Original Kassa imported field rename: one changed field name, 27 declarations, seven rows and exact Currency preserved; source unchanged':print(line)
    if line=='Original Kassa imported counter copy: 1000 source rows, independent allocation, both source frontiers unchanged and rollback verified':print(line)
    if line=='Original Kassa imported counter rename: 1000 rows and both frontiers preserved; new allocation and old identity removal verified':print(line)
    if line=='Original Kassa counter table field rename: ordinary Long field and generated ID renamed; 1000 original rows, both frontiers and independent next ID verified':print(line)
    if re.fullmatch(r'Original open-item DAO form parameter: [0-9]+ actual EAN result sets, projected multiplicity and original SQL matched',line):print(line)
    if re.fullmatch(r'Original live Kassa form inputs: article=[0-9]+, button=[0-9]+, open-item=[0-9]+ actual parent/child witness sets; six saved queries and original SQL verified',line):print(line)
    if re.fullmatch(r'Original exact barcode cash sale: (?:unit|package) EAN, independent price/quantity, six journal rows, invoice and empty basket verified; rollback verified',line):print(line)
    if line=='Original exact barcode invoice: posting verified, one printer dialog cancelled, basket retained and rollback verified':print(line)
    if line=='Original invoice retry after printer cancellation: duplicate six journal rows, one detail and one open item; header rejected, one generated article retained; rollback verified':print(line)
    if line=='Original parking form: runtime currency rebind, duplicate binding sync, isolated physical write and rollback verified':print(line)
    if line=='Original parking workflow: native barcode, park, restore, and rollback verified':print(line)
    if line=='Original open-item settlement boundary: barcode and type 4 verified, new payment posted, prior receipt lost after basket clear, old invoice still open; rollback verified':print(line)
    if line=='Original make-table stored Currency, Double, Long and exact Text field size verified':print(line)
    if line=='Original imported ControlTipText: nine source values, seven actual widgets verified':print(line)
    if line=='Original basket edit boundaries: quantity and Austrian decimal price drafts verified; missing interim prevents save; rollback verified':print(line)
    if line=='Original quick-key boundary: article and total match; child Close focus error leaves price zero; rollback verified':print(line)
    if re.fullmatch(r'Original grouped DAO form parameter: [0-9]+ actual button group result sets, five fields and original SQL matched',line):print(line)
    if re.fullmatch(r'Original inherited DAO form parameter: [0-9]+ actual projected article result sets, four typed fields and original SQL matched',line):print(line)
    if re.fullmatch(r'Original direct DAO form parameter: [0-9]+ actual article result sets and GebOpt matched; original SQL unchanged',line):print(line)
    if re.fullmatch(r'Original cash focus: status=-?[0-9]+, error=-?[0-9]+, line=-?[0-9]+',line):print(line)
    if re.fullmatch(r'Original article typed Dirty: field=(?:EAN|GebEAN|EKP|VKP|Adressen_ID), kind=[0-9]+, result-kind=[0-9]+, status=-?[0-9]+, error=-?[0-9]+',line):print(line)
    if re.fullmatch(r'Original article field Undo: field=(?:EAN|GebEAN|EKP|VKP), status=-?[0-9]+, error=-?[0-9]+, line=-?[0-9]+',line):print(line)
    if re.fullmatch(r'Original article Dirty input: kind=[0-9]+, binding=[01]',line):print(line)
    if re.fullmatch(r'Original article description Dirty: status=-?[0-9]+, error=-?[0-9]+, line=-?[0-9]+',line):print(line)
    if re.fullmatch(r'Original article mouse: status=-?[0-9]+, error=-?[0-9]+, line=-?[0-9]+',line):print(line)
    if re.fullmatch(r'Original article selection: mode=(?:name|EAN|supplier), status=-?[0-9]+, error=-?[0-9]+, line=-?[0-9]+',line):print(line)
    if re.fullmatch(r'Original article number: child-kind=[0-9]+, next-kind=[0-9]+, next-error=[0-9]+',line):print(line)
    if re.fullmatch(r'Original article new: status=-?[0-9]+, error=-?[0-9]+, new=[01]',line):print(line)
    if re.fullmatch(r'Original article saved: new=[01], dirty=[01]',line):print(line)
    if re.fullmatch(r'Original article draft: locked-key=1, key-kind=[0-9]+',line):print(line)
    if re.fullmatch(r'Original frmArtikel Form_Current status=[0-9]+ error=[0-9]+ line=[0-9]+',line):print(line)
    match=re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp):([0-9]+):.*(?:Assertion|assertion|assert)\b',line)
    if match:print(f'Assertion location: tests/{match[1]}:{match[2]}')
PY_CASH
echo "Exact-source cash-float verification exit status: $cashstatus"
if [[ $metadataoverall != 0 ]]; then exit "$metadataoverall"; fi
if [[ $defaultstatus != 0 ]]; then exit "$defaultstatus"; fi
if [[ $status != 0 ]]; then exit "$status"; fi
exit "$cashstatus"
