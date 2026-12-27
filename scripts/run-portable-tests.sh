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
status=0
ctest --test-dir "$build" -R "$heavy" --parallel 2 --timeout 120 --no-tests=error || status=1
ctest --test-dir "$build" -E "$heavy" --parallel 1 --timeout 120 --no-tests=error || status=1
exit "$status"
