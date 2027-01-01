# Access 2003 / Jet 4 finish line

**Scope decision (27 December 2026):** The target is a native Linux replacement
for Microsoft Access 2003, including its Jet 4 `.mdb` data, objects and runtime.
Do not expand the project to Access 2007–365 or new ACE/ACCDB-only features.
Existing implemented support and regression tests remain intact. The working
target is 3 January 2027, not a promise of complete compatibility by that date.

## What counts as finished

- Users can create new projects, define tables, field properties, indexes and
  relations; import original Jet 4 data and source objects without altering the
  original file; create and run queries and edit valid result sets.
- Users can create, edit, save and reopen actual forms, linked subforms,
  reports, macros, and VBA modules; their supported operations act on the real
  project data, not a mock. Access/DAO behavior, errors, transactions, event
  order and output have evidence for their claimed scope.
- The original Kassa and Keksrezepte applications run their full available
  workflows using genuine source definitions and rows. Missing tables,
  queries, exported metadata, and the known Kassa source mismatch must not be
  invented or bypassed merely to obtain a green test. Any required exact Access
  11.0 source/reference or hardware verification is listed as an acceptance
  dependency, not silently counted as implemented.
- Native packages on all three supported Linux releases pass the original
  regression fixtures and independently verified native project checks. The
  actual user-facing GUI and output are exercised, with any remaining reference
  comparison or original-source limitations explicit.

A separate [test-copy readiness note](ACCESS_2003_TEST_PREVIEW.md) keeps
verified working paths and known original-application failure boundaries
distinct for a later preview handoff. It is not a release authorization.

## Fixed catalogue scope and work order

`FIXED_WORK_CATALOG.md` remains the immutable set of 456 requirement IDs. Its
386 checked entries are confirmed scoped implementations, not a percentage of
Access compatibility. There were 70 broad open entries at the scope decision.
F017 (ACE/ACCDB-only coverage) is deliberately deferred, not completed. F016
retains Jet 4 OLE binary work; its newer ACE attachment portion is deferred.
F092 retains genuine Access 11.0 Bridge verification, not Access 365 parity.
The other open entries are reviewed against Access 2003 as work proceeds;
mixed requirements are not checked off based on their deferred subset.

Work in coherent, independently testable groups, not isolated single-line
changes or repetitive full builds for every individual adjustment:

1. **Jet 4 data and native authoring:** F014, F015, F016, F130, F171, F080.
   Exact field/storage/default/index/relationship behavior and original import.
2. **SQL and DAO execution:** F067, F068, F071, F075, F175, F178, F190,
   F053, F054, F055, F121, F160, F373. Actual query results, updateability,
   recordsets, metadata, transactions and native design/edit workflows.
3. **VBA and macros:** F040, F041, F042, F043, F045, F051, F052, F088,
   F105, F118, F122, F157, F164. Actual application execution and error paths.
4. **Forms, controls and interaction:** F050, F056, F057, F058, F059, F079,
   F081, F083, F104, F111, F114, F115, F135, F140, F144, F148, F149,
   F155, F162, F166, F168, F173, F181, F184, F188, F340, F368.
   Native authoring, real interaction, event/data behavior, focus/navigation.
5. **Reports and original applications:** F085, F087, F098, F107, F129.
   Actual original workflows and independently checked report output.
6. **Reference, integration and delivery:** F013, F091, F092, F095, F096.
   Resolve historical failures, Access 11.0 reference comparisons, native Linux
   desktop/package acceptance and review. No automatic main-branch merge or
   public release just because a development test passed.

These groups cover all 69 remaining potentially Access-2003-relevant broad
entries, with F017 intentionally outside the current goal. They are an order
of work, not an estimate that every item is equally difficult or complete.
Continue independent groups when an original fixture or oracle is unavailable.

## Speed and verification

Use the existing public-repository runners and local disposable build/test
copies, without paid resources or credits. Use measured compiler-cache and
parallel-test improvements only where inputs/outputs are independent and every
original test remains executed. Group related behavior into one verified
commit and one full Linux matrix. Run targeted local tests for the changed
behavior; preserve full CI, exact fixture hashes, independent authored project
inspection, failure diagnostics and truthful limitations. A failed or
interrupted test is not a pass. Never replace an original source object or
change a test's expected data merely to accelerate completion.

### Measured original-corpus overlap

On the existing disposable Linux build on 27 December, the complete original
Kassa database copy, query inventory and DAO/layout corpus passed with two
parallel processes: 152.81 s, 105.84 s and 272.24 s individually, versus
272.24 s elapsed for the group. Their individual elapsed sum was 530.89 s;
the measured overlap saves 258.65 s relative to that sum. This is not a
separate controlled serial-run comparison, nor a prediction of GitHub runner
speed. Each uses an independent temporary SQLite project; only the query
inventory writes its unique build output. The portable runner checks that the
three exact parallel tests and the remaining serial tests partition the full
CTest catalogue without overlap or omissions. GitHub matrix timings and
original fixture integrity remain the acceptance check.

The existing pinned technical fixture generator now also makes real Jet 4
binary and OLE Package fixtures for the normal CI runs, so the existing
import, native round-trip and GUI extraction checks are exercised rather than
left optional. This adds verification of Access 2003-relevant behavior, without
adding Java to the installed application or extending the project to new ACE
features.

### Adaptive compile concurrency

The existing standard public GitHub Linux runners are specified as four CPU
cores and 16 GB RAM. Both Linux build lanes now size CMake compiler
parallelism using available CPU affinity/quota and memory/cgroup headroom,
capped at four workers with a 1 GiB reserve and a conservative 2.5 GiB per
worker budget, falling back to two workers when memory is unknown. The
workflow logs the observed resource budget and selected worker count. This
changes neither runner class nor build/test targets, compiler cache policy,
fixtures, package checks or the CTest partition. It is an acceleration
candidate; actual CI wall-time comparisons remain necessary before claiming
a measured saving. See [standard public runner specifications](https://docs.github.com/en/actions/reference/runners/github-hosted-runners).

In the subsequent full Linux matrix run 52183808080, all three runners
logged four available CPU cores, at least 14.10 GiB of memory headroom,
and four compiler workers. Build steps took 298 s (Ubuntu), 357 s
(Debian 12), and 322 s (Debian 13), versus 526/457/373 s in the preceding
matrix. These are observed build-step reductions of approximately
43%/22%/14%, not a controlled single-variable comparison; source changes,
runner conditions and cache hits differ. The complete 3-test and 46-test
partitions, native package and installed-backend checks passed on all
three runners. [Verified matrix](https://github.com/BlueDragon4251/LinAccess/actions/runs/52183808080).

### Bounded compiler cache refresh

The three existing per-distro 300 MB compiler caches use a new stable v2
key with a corresponding v1 restore fallback. Only a successful push on
the development branch seeds the new key after the complete tests, package
and installed checks. There is no per-commit archive or additional CI job.
Measure the hit rate and wall time in the subsequent regular build before
claiming an improvement.

The v2 seed run 52279472814 restored v1, with 62/204 cache hits in
each Linux lane. The next two complete regular runs 52284189936 and
52285484525 restored the exact v2 key in all three lanes, with
80/204 and 79/204 hits respectively. Build times differed by source and
runner (325/436/345 s and 296/381/331 s in Ubuntu/Debian 12/Debian 13
order); cache reuse improved, but wall-clock speed is not an isolated
single-variable comparison. All 49 tests and installed-package checks
passed on all three distributions in those measured runs.

### Independent clean-install milestone

A development-branch commit whose message contains `[clean-install]` also runs
three independent package-install checks after the ordinary four CI jobs have
passed. Each check starts in a fresh matching Ubuntu 24.04, Debian 12 or
Debian 13 container and downloads only its native DEB from that exact workflow
run. It records the package SHA-256, installs it with APT and
`--no-install-recommends`, verifies the package status and dynamic libraries, and
runs the installed backend checks before installing any test tools. The
separate Xvfb check then opens a real native project with a clean profile and
checks that the file and synthetic rows remain unchanged. No compiler, Qt
headers, build artifacts, original fixtures or private user files are required
in this environment. No extra package upload or publication is performed.

This is a deliberately opt-in milestone, not an additional build matrix on
every commit. A successful result confirms the declared runtime dependencies
and a mapped installed GUI in these clean containers, not a physical Linux
desktop, original Access 2003 output parity, or a release authorization. The
ordinary authored-project GUI, original-data and package-content checks remain
mandatory and unchanged.

The first milestone [run 53183369014](https://github.com/BlueDragon4251/LinAccess/actions/runs/53183369014)
for commit `f5aee283f3b9ac8a39c8fd9bf46dea2cadf8243e` passed all four ordinary
jobs and all three clean-install jobs. The matching independently downloaded
runtime packages installed with only declared dependencies and passed both
backend verification and the mapped GUI/source-integrity checks. This is a
verified milestone for that exact commit, not a claim about a newer development
build or a public release. A later preview candidate can repeat the opt-in check.
