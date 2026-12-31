#!/usr/bin/env bash
# Keep all tests, fixtures and correctness checks. Only the three explicitly
# audited original-corpus tests may share the runner. Their SQLite copies use
# separate temporary directories; the query inventory has its own output.
set -euo pipefail
build=${1:-build}
heavy='^(kassa_query_inventory|complex_real_mdb_table_copy|real_kassa_dao_event)$'
python3 - "$build" "$heavy" <<'PY'
import json, subprocess, sys
build, heavy = sys.argv[1:]
def tests(*args):
    report = json.loads(subprocess.check_output(['ctest', '--test-dir', build, '--show-only=json-v1', *args], text=True))
    names = [entry['name'] for entry in report['tests']]
    if len(set(names)) != len(names):
        raise SystemExit('Duplicate CTest names; refusing an ambiguous partition')
    return set(names)
all_tests, parallel, serial = tests(), tests('-R', heavy), tests('-E', heavy)
expected={'kassa_query_inventory','complex_real_mdb_table_copy','real_kassa_dao_event'}
if parallel != expected or not serial or parallel & serial or parallel | serial != all_tests:
    raise SystemExit('Portable test partition is incomplete or ambiguous')
print(f'Validated full CTest partition: {len(parallel)} parallel original tests + {len(serial)} serial tests = {len(all_tests)} unique tests')
PY
if [[ ${2:-} == --check-only ]]; then exit 0; fi
# As with an ordinary CTest run, a failing test must not suppress execution of
# the other group. Both failures still fail the complete workflow.
# Do not print LastTest.log: original application fixtures may emit content
# from their records. Report only public C++ test source locations and fixed
# numeric synthetic diagnostic labels, never assertion expressions or data.
safe_failure_locations() {
    python3 - "$build/Testing/Temporary/LastTest.log" <<'PYLOC'
import pathlib, re, sys
p = pathlib.Path(sys.argv[1])
if not p.is_file():
    print("No CTest failure log available")
    raise SystemExit(0)
locations = set()
diagnostics = set()
for line in p.read_text(errors="replace").splitlines():
    m = re.search(r'(?:^|[/\\])tests[/\\]([A-Za-z0-9_]+[.]cpp|native_combo_popup_test[.]hpp):([0-9]+):.*(?:Assertion|assertion|assert)\b', line)
    if m:
        locations.add((m.group(1), int(m.group(2))))
    m = re.search(r"terminate called after throwing an instance of '([A-Za-z0-9_:]+)'", line)
    if m and m.group(1) in {"linaccess::VbaRuntimeError", "std::runtime_error", "std::logic_error", "std::bad_alloc", "std::exception"}:
        diagnostics.add("C++ exception type: " + m.group(1))
    m = re.fullmatch(r'(Caller named report refusal|OpenForm named filter error) expected=([0-9]+) actual=([0-9]+)', line.strip())
    if m:
        diagnostics.add(f"{m.group(1)} expected={m.group(2)} actual={m.group(3)}")
    m = re.fullmatch(r'Caller named PDF mismatch phase=[1-4] expected=[01]{2} actual=[01]{2} other=[01] rawfirst=[01]', line.strip())
    if m:
        diagnostics.add(m.group(0))
    m = re.fullmatch(r'Native caption model: kind=(?:ComboBox|ListBox) rows=-?[0-9]+ hidden=[01] error=-?[0-9]+', line.strip())
    if m:
        diagnostics.add(m.group(0))
    m = re.fullmatch(r'Page border count index=[0-9]+ horizontal=[0-9]+ vertical=[0-9]+ width=[0-9]+ height=[0-9]+', line.strip())
    if m:
        diagnostics.add(m.group(0))
for file, line in sorted(locations):
    print(f"Assertion location: tests/{file}:{line}")
for diagnostic in sorted(diagnostics):
    print(diagnostic)
if not locations and not diagnostics:
    print("CTest failure had no allowlisted diagnostic")
PYLOC
}
status=0
ctest --test-dir "$build" -R "$heavy" --parallel 2 --timeout 120 --no-tests=error || { status=1; safe_failure_locations; }
ctest --test-dir "$build" -E "$heavy" --parallel 1 --timeout 120 --no-tests=error || { status=1; safe_failure_locations; }
exit "$status"
