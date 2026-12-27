#!/usr/bin/env bash
# Real packaged GUI launch with a technical native project and fresh profile.
# Invoked inside an isolated Xvfb server, not the user's desktop.
set -euo pipefail
binary=${1:-/usr/bin/linaccess}
authored=${2:-}
scratch=$(mktemp -d)
pid=
cleanup() {
    if [[ -n "$pid" ]]; then kill "$pid" 2>/dev/null || true; wait "$pid" 2>/dev/null || true; fi
    rm -rf "$scratch"
}
trap cleanup EXIT
export XDG_CONFIG_HOME="$scratch/config" XDG_DATA_HOME="$scratch/data"
export XDG_CACHE_HOME="$scratch/cache" QT_QPA_PLATFORM=xcb
mkdir -p "$XDG_CONFIG_HOME" "$XDG_DATA_HOME" "$XDG_CACHE_HOME"
project="$scratch/Project # check.linaccess"
# An independent SQLite writer creates an ordinary on-disk native project.
# A startup macro and configured native form have unmistakable write effects if run, which the
# desktop-file launch must bypass; no test corpus or personal data.
python3 - "$project" <<'PY'
import json, sqlite3, sys
with sqlite3.connect(sys.argv[1]) as db:
    db.executescript("""
        CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name));
        CREATE TABLE _la_import_log(id INTEGER PRIMARY KEY AUTOINCREMENT,source_file TEXT,kind TEXT,name TEXT,status TEXT,details TEXT);
        CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT,source_sha256 TEXT NOT NULL,source_filename TEXT NOT NULL,kind TEXT NOT NULL,name TEXT NOT NULL,status TEXT NOT NULL,format TEXT NOT NULL,detail TEXT NOT NULL,source_bytes BLOB,UNIQUE(source_sha256,kind,name,format));
        CREATE TABLE launch_probe(id INTEGER PRIMARY KEY, label TEXT);
        INSERT INTO launch_probe VALUES(1,'synthetic');
    """)
    macro = {"version":1,"actions":[{"action":"RunSQL","arguments":["INSERT INTO launch_probe VALUES(2,'unexpected startup')"]}]}
    db.execute("INSERT INTO _la_objects VALUES('macro','AutoExec',?)", (json.dumps(macro),))
    form = {"table":"","fields":[],"vba":"Private Sub Form_Load()\nCurrentDb.Execute \"INSERT INTO launch_probe VALUES(3,'unexpected startup form')\"\nEnd Sub\n"}
    db.execute("INSERT INTO _la_objects VALUES('form','Launch probe form',?)",(json.dumps(form),))
    db.execute("INSERT INTO _la_objects VALUES('project_settings','startup',?)",(json.dumps({"version":1,"form":"Launch probe form"}),))
PY
check_mapped_project() {
local project=$1 before after opened tree wid props info attempt
"$binary" --check-project "$project"
before=$(sha256sum "$project" | cut -d' ' -f1)
"$binary" "$project" >"$scratch/app.log" 2>&1 &
pid=$!
opened=false
# xwininfo's legacy WM_NAME rendering can omit UTF-8 titles in a C
# locale. Read the modern EWMH title and PID directly, then independently
# prove that the matched window is mapped. Do not match unrelated windows.
for attempt in $(seq 1 300); do
    if ! kill -0 "$pid" 2>/dev/null; then break; fi
    tree=$(LC_ALL=C xwininfo -root -tree 2>/dev/null) || tree=
    while read -r wid; do
        [[ "$wid" == 0x* ]] || continue
        props=$(LC_ALL=C.UTF-8 xprop -id "$wid" _NET_WM_PID _NET_WM_NAME 2>/dev/null) || continue
        if grep -Fxq "_NET_WM_PID(CARDINAL) = $pid" <<< "$props" &&
           grep -Fq "$(basename "$project")" <<< "$props" &&
           grep -Fq 'LinAccess' <<< "$props"; then
            info=$(LC_ALL=C xwininfo -id "$wid" 2>/dev/null) || info=
            if [[ "$info" == *"Map State: IsViewable"* ]]; then opened=true;break;fi
        fi
    done < <(awk '$1 ~ /^0x[[:xdigit:]]+$/ {print $1}' <<< "$tree")
    [[ "$opened" != true ]] || break
    sleep 0.1
done
if [[ "$opened" != true ]]; then
    echo 'Installed LinAccess did not show the requested project window.' >&2
    # Fresh isolated Xvfb and synthetic data only. Preserve enough evidence
    # to distinguish a startup dialog, title mismatch, or an unmapped window.
    LC_ALL=C xwininfo -root -tree >&2 || true
    while read -r wid; do
        LC_ALL=C.UTF-8 xprop -id "$wid" _NET_WM_PID _NET_WM_NAME >&2 || true
    done < <(LC_ALL=C xwininfo -root -tree | awk '$1 ~ /^0x[[:xdigit:]]+$/ {print $1}')
    tail -n 10 "$scratch/app.log" >&2
    exit 1
fi
# No interactive editing was performed. Stop only our isolated process.
kill "$pid";wait "$pid" 2>/dev/null || true;pid=
after=$(sha256sum "$project" | cut -d' ' -f1)
[[ "$before" == "$after" ]] || { echo 'File-manager launch modified source project.' >&2; exit 1; }
}
check_mapped_project "$project"
python3 - "$project" <<'PY'
import sqlite3, sys, urllib.parse
with sqlite3.connect("file:"+urllib.parse.quote(sys.argv[1])+"?mode=ro",uri=True) as db:
    assert db.execute("SELECT id,label FROM launch_probe").fetchall()==[(1,"synthetic")]
PY
# Optionally reopen the actual synthetic multi-object project authored by
# the desktop CTest. Independent SQLite assertions verify durable rows,
# relationships and definitions, which must also survive the mapped launch.
if [[ -n "$authored" ]]; then
    [[ -s "$authored" ]]
    composed="$scratch/Authored # application.linaccess"
    cp -- "$authored" "$composed"
    check_mapped_project "$composed"
    python3 - "$composed" <<'PYAUTHORED'
import decimal, sqlite3, sys, urllib.parse
with sqlite3.connect("file:"+urllib.parse.quote(sys.argv[1])+"?mode=ro",uri=True) as db:
    rows = db.execute("SELECT id,parent_id,amount,note FROM author_detail ORDER BY id").fetchall()
    assert [(i,p,decimal.Decimal(str(a)) if a is not None else None,n) for i,p,a,n in rows] == [
        (1,1,decimal.Decimal("0.4004"),"alpha"),
        (2,1,decimal.Decimal("0.2002"),None),
        (3,2,decimal.Decimal("0.3003"),"beta"),
        (4,2,None,"missing")]
    assert db.execute("SELECT id,label FROM author_parent ORDER BY id").fetchall()==[(1,"North"),(2,"South")]
    assert db.execute("PRAGMA foreign_key_check").fetchall()==[]
    assert any(r[2:5]==("author_parent","parent_id","id") for r in db.execute("PRAGMA foreign_key_list(author_detail)"))
    assert set(db.execute("SELECT kind,name FROM _la_objects WHERE kind IN ('form','report','query')"))=={
        ("form","Author entry"),("report","Author report"),("query","Author amounts")}
PYAUTHORED
    echo 'Packaged GUI reopened and preserved the application authored through the desktop test.'
fi
# Strict launch preflight must not create missing native filenames.
if "$binary" --check-project "$scratch/missing.linaccess"; then exit 1;fi
[[ ! -e "$scratch/missing.linaccess" ]]
printf 'Not a project' > "$scratch/invalid.linaccess"
invalid=$(sha256sum "$scratch/invalid.linaccess")
if "$binary" --check-project "$scratch/invalid.linaccess"; then exit 1;fi
[[ "$invalid" == "$(sha256sum "$scratch/invalid.linaccess")" ]]
echo 'Packaged native project GUI opened the exact existing file without running AutoExec or the configured start form.'
