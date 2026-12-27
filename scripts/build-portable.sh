#!/usr/bin/env bash
# Keep the existing standard runners and every target; size only compiler
# concurrency from CPU affinity/quota and available memory. No extra runners.
set -euo pipefail
build=${1:-build}
jobs=$(python3 - <<'PY'
import os
from pathlib import Path
import sys

GIB = 1024**3

def read(path):
    try:
        return Path(path).read_text().strip()
    except OSError:
        return ""

def integer(path):
    try:
        return int(read(path))
    except ValueError:
        return None

def choose(cpu, available):
    # Local four-way builds have already passed on a ~10 GiB environment.
    # Reserve 1 GiB and conservatively budget 2.5 GiB per compiler worker.
    memory_jobs = 2 if available is None else max(1, (available - GIB) // (5 * GIB // 2))
    return max(1, min(4, cpu, memory_jobs))

assert choose(4, 16*GIB) == 4
assert choose(2, 8*GIB) == 2
assert choose(4, 6*GIB) == 2
assert choose(1, 16*GIB) == 1
assert choose(4, None) == 2

try:
    cpu = len(os.sched_getaffinity(0))
except (AttributeError, OSError):
    cpu = os.cpu_count() or 2
cpu_max = read("/sys/fs/cgroup/cpu.max").split()
if len(cpu_max) == 2 and cpu_max[0] != "max":
    try:
        cpu = min(cpu, max(1, int(cpu_max[0]) // int(cpu_max[1])))
    except (ValueError, ZeroDivisionError):
        cpu = min(cpu, 2)
for base in ("/sys/fs/cgroup/cpu", "/sys/fs/cgroup/cpu,cpuacct"):
    quota, period = integer(base+"/cpu.cfs_quota_us"), integer(base+"/cpu.cfs_period_us")
    if quota is not None and period and quota > 0 and period > 0:
        cpu = min(cpu, max(1, quota // period))

available = None
for line in read("/proc/meminfo").splitlines():
    if line.startswith("MemAvailable:"):
        try:
            available = int(line.split()[1]) * 1024
        except (ValueError, IndexError):
            pass
        break
for limit_path, usage_path in (
    ("/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory.current"),
    ("/sys/fs/cgroup/memory/memory.limit_in_bytes", "/sys/fs/cgroup/memory/memory.usage_in_bytes"),
):
    limit, usage = integer(limit_path), integer(usage_path)
    if limit is not None and usage is not None and 0 < limit < 2**60 and usage >= 0:
        remaining = max(0, limit - usage)
        available = remaining if available is None else min(available, remaining)

jobs = choose(cpu, available)
print(f"Compiler parallelism: CPU budget {cpu}; memory budget " +
      (f"{available/GIB:.2f} GiB" if available is not None else "unknown") +
      f"; using {jobs} jobs (cap 4, reserve 1 GiB, 2.5 GiB per job).", file=sys.stderr)
print(jobs)
PY
)
if [[ ${2:-} == --check-only ]]; then exit 0; fi
cmake --build "$build" --parallel "$jobs"
