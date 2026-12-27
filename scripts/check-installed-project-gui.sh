#!/usr/bin/env bash
# Real packaged GUI launch with a technical native project and fresh profile.
# Invoked inside an isolated Xvfb server, not the user's desktop.
set -euo pipefail
binary=${1:-/usr/bin/linaccess}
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
# A startup macro has an unmistakable write effect if run, which the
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
PY
"$binary" --check-project "$project"
before=$(sha256sum "$project" | cut -d' ' -f1)
"$binary" "$project" >"$scratch/app.log" 2>&1 &
pid=$!
opened=false
for attempt in $(seq 1 100); do
    if ! kill -0 "$pid" 2>/dev/null; then break; fi
    # Observe the actual mapped X11 main window and its project title.
    tree=$(LC_ALL=C xwininfo -root -tree 2>/dev/null) || tree=
    wid=$(awk '/LinAccess/ && index($0,"Project # check.linaccess") {print $1; exit}' <<< "$tree")
    if [[ "$wid" == 0x* ]]; then
        info=$(LC_ALL=C xwininfo -id "$wid" 2>/dev/null) || info=
        if [[ "$info" == *"Map State: IsViewable"* ]]; then opened=true;break;fi
    fi
    sleep 0.1
done
if [[ "$opened" != true ]]; then
    echo 'Installed LinAccess did not show the requested project window.' >&2
    tail -n 10 "$scratch/app.log" >&2
    exit 1
fi
# No interactive editing was performed. Stop only our isolated process.
kill "$pid";wait "$pid" 2>/dev/null || true;pid=
after=$(sha256sum "$project" | cut -d' ' -f1)
[[ "$before" == "$after" ]] || { echo 'File-manager launch modified source project.' >&2; exit 1; }
python3 - "$project" <<'PY'
import sqlite3, sys, urllib.parse
with sqlite3.connect("file:"+urllib.parse.quote(sys.argv[1])+"?mode=ro",uri=True) as db:
    assert db.execute("SELECT id,label FROM launch_probe").fetchall()==[(1,"synthetic")]
PY
# Strict launch preflight must not create missing native filenames.
if "$binary" --check-project "$scratch/missing.linaccess"; then exit 1;fi
[[ ! -e "$scratch/missing.linaccess" ]]
printf 'Not a project' > "$scratch/invalid.linaccess"
invalid=$(sha256sum "$scratch/invalid.linaccess")
if "$binary" --check-project "$scratch/invalid.linaccess"; then exit 1;fi
[[ "$invalid" == "$(sha256sum "$scratch/invalid.linaccess")" ]]
echo 'Packaged native project GUI opened the exact existing file without running AutoExec.'
