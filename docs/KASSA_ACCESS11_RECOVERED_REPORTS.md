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

The original A4 embedded image has a bounded classic EMF single-frame bitmap representation. A new conservative reader captures only the embedded PictureData hex block, validates the EMF envelope and sole full-frame SRCCOPY 24-bit DIB (no vector commands or external link), treats the documented public alternate WMF comment as an unexecuted fallback, and paints the decoded image on the actual report. The synthetic four-color image tests byte order, bottom-up row orientation, PDF raster output and malformed/linked refusals. The exact original A4 image diagnostic checks the independently computed RGB pixel SHA-256 and actual preview widget size, without sharing the image. Existing non-edge report geometry is retained to avoid altering established output. Source references: [Microsoft EMF structure](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-emf/daaf9447-0c47-446e-b72e-ac6bd7a2e8f1), [EMRSTRETCHDIBITS](https://learn.microsoft.com/en-us/windows/desktop/api/wingdi/ns-wingdi-emrstretchdibits), [alternate WMF comment](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-emf/0dbabbd2-c61d-4534-b526-b9431c494da8). This does not implement arbitrary EMF, linked images, or non-stretch SizeMode settings.

The stage 272 synthetic image decoded correctly but the Qt PDF engine's default lossy JPEG encoding blended the tiny four-color image. An independent QPicture/QPrinter reproduction confirmed the corruption and `LosslessImageRendering` preserved all four exact colors. The report renderer now requests lossless recording and replay when an embedded raster is present; the exact four-color assertion remains. A genuine BON label begins 15 twips before the page edge; a one-pixel left overlap for a label retains its negative origin and is clipped by the report canvas, rather than shifting the design. Other out-of-bounds shapes remain refused.

Both original PageBreak controls are at the exact end of the outer group footer (BON 3242 twips, A4 3003). The bounded implementation preserves the marker source and uses an effective after-section break only when that static footer mapping is proved, no overlapping controls or dynamic marker references are present, and no existing conflicting ForceNewPage setting applies. The section object's original ForceNewPage value stays unchanged. Synthetic PDF tests compare two groups and totals on two pages, and reject an interior break. [Access 2003 PageBreak object](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223129(v=office.11)), [ForceNewPage](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195895(v=office.11)). A separate actual source issue remains: both detail ComboBoxes bind ArtikelNr but select tblReKopf.ReNr; the exact Access11 inventory and physical MDB catalog contain no tblReKopf table or query. No replacement source was invented.

Bound report ComboBoxes now have a bounded static print-lookup contract, based on the [Access 2003 BoundColumn reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223987(v=office.11)) and [ColumnWidths reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224077(v=office.11)). A direct main-table projection (including a simple saved QueryDef) is resolved once per render. The bound key stays untouched; only the first visible column's caption is drawn without an interactive editor. Exact integer/text storage, unambiguous keys, explicit hidden versus omitted columns, source/field checks, bounded size and no computed/parameterized/ambiguous lookup are required. No coercion, orphan-key fallback, all-hidden, ordinal binding, or subpixel-zero guess. The synthetic PDF checks actual differing key and caption, numeric zero and Null, hidden column and omitted width, and atomic refusal preserving earlier output when rows are ambiguous/missing. The original reports still explicitly refuse `tblReKopf` as missing; no reconstruction of the original source or inference from a similarly named table. Original full print parity remains unverified.
