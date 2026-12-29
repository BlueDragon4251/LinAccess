# Exact-source Access 2003 report recovery

The user-provided verified handoff dated 2026-12-29 is pinned to Git commit
`8db1a778b5c7a17d1440e3681750057f4daae2f5` on
`fixtures/access2003-handoff`, archive SHA-256
`99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac`.
The actual MDB now matches the Access 11.0 Bridge source SHA exactly;
all 190 shared original object bytes match the existing reference Bridge,
including all nine reports. The sidecar has three active BON groups and
five active A4 groups with captured GroupOn 0, GroupInterval 1, KeepTogether 0.
The existing older test fixture and missing-metadata refusal regressions
remain unchanged. The new test imports six actual tables and the exact
matching report/query/VBA/metadata artifacts into a disposable project,
verifies the actual original selection and independent row counts and
Currency totals, and checks production group recovery before attempting
the original report's PDF output. No system printer is invoked. The explicit
Linux test page profile (A4 portrait, 10 mm margins) is *not* a claim about
the original BON paper or Access printer settings. If output succeeds,
pdfinfo confirms page bounds and page count. If another output guard
refuses, the test records its classification, not a successful print.
No fixture record contents or PDF files are printed or uploaded.
The synthetic Windows Access reference crashed and remains unavailable.

The Ubuntu CI runs the new exact-source diagnostic in addition to the
entire existing suite. To run locally with a previously verified archive:

```bash
LINACCESS_HANDOFF_ARCHIVE=/path/to/LinAccess-Handoff.zip scripts/run-access2003-handoff.sh build
```

This initial candidate is not yet a verified PDF result or printer parity;
the existing report rendering and Access reference limitations still apply.

The original Access 11 reports omit the level number on one header and one footer. The matched sidecar flags, together with the other explicitly numbered bands, uniquely prove the remaining level. Recovery does not guess when more than one level remains, and conflicts preserve the original incomplete layout. Printing guards remain independent.

Both recovered original band mappings passed actual-source CI. The next BON guard was a horizontal line at the exact bottom of a section, inflated by the interactive minimum widget size. Report controls now use bounded TWIP endpoints and a contained horizontal line at the lower edge uses the final pixels. The synthetic PDF test independently checks a colored line and refusal of a true out-of-bounds line. Original A4 has an embedded EMF image, while both reports have an actual PageBreak control (previously unrecognized). Such page breaks now explicitly prevent full output rather than being silently lost. This does not claim successful original report printing.
