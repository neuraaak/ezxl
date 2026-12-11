# TODO

## EzXl audit follow-up

Findings from the review of commit `9e3354c`. Track progress in the linked issues.

### Blocking

- [ ] Bind WorkbookProxy to the original workbook instance · 01-ARCH-001 · [#26](https://github.com/neuraaak/ezxl/issues/26)
- [ ] Enforce COM thread affinity in the ExcelApp context manager · 01-ARCH-002 · [#27](https://github.com/neuraaak/ezxl/issues/27)

### Major

- [ ] Preserve COM session-loss errors during workbook lookup · 01-ARCH-003 · [#28](https://github.com/neuraaak/ezxl/issues/28)
- [ ] Raise WorkbookNotFoundError when Excel has no active workbook · 01-ARCH-004 · [#29](https://github.com/neuraaak/ezxl/issues/29)
- [ ] Use a unique temporary file for each ExcelFormatter save · 01-QUAL-001 · [#30](https://github.com/neuraaak/ezxl/issues/30)
- [ ] Preserve existing alignment when formatting only selected properties · 01-QUAL-002 · [#31](https://github.com/neuraaak/ezxl/issues/31)
- [ ] Define the contract for reading multiple Excel worksheets · 01-QUAL-003 · [#32](https://github.com/neuraaak/ezxl/issues/32)
- [ ] Avoid enumerating every worksheet for a named lookup · 01-PERF-001 · [#33](https://github.com/neuraaak/ezxl/issues/33)
- [ ] Verify that the PyPI release build matches the version tag · 01-CONF-001 · [#35](https://github.com/neuraaak/ezxl/issues/35)
- [ ] Align the documented Python minimum with package metadata · 01-CONF-002 · [#36](https://github.com/neuraaak/ezxl/issues/36)
- [ ] Audit Windows-only dependencies in CI · 01-CONF-003 · [#37](https://github.com/neuraaak/ezxl/issues/37)

### Minor

- [ ] Iterate large formatting ranges row by row · 01-PERF-002 · [#34](https://github.com/neuraaak/ezxl/issues/34)

### Python standards follow-up

- [ ] Use PEP 639 SPDX license metadata in distributions · [#40](https://github.com/neuraaak/ezxl/issues/40)
- [ ] Restore PyPI publish attestations (PEP 740) · [#39](https://github.com/neuraaak/ezxl/issues/39)
- [ ] Add Python 3.15 to the Windows and Linux test matrix · [#38](https://github.com/neuraaak/ezxl/issues/38)
