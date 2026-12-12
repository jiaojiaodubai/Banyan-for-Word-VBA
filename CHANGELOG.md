# Changelog

## 1.3.1 (2026-12-12)

### Fixes

- Rebuild `Banyan.dotm` so every ribbon action compiles again: declare and
  forward the per-request receive timeout in the WinHTTP helpers. The previous
  build left `timeoutMs` undeclared (`Option Explicit`), so any action that
  reached `modHttp` stopped with a hidden-module compile error.
- Remove the residual "文档条目检查" button and its module. Repairing
  inaccessible items belongs to the Zotero plugin; the refresh status bar now
  reports that cached item data was used instead.

### Tests

- Add `test/Verify-Release.ps1`: a real whole-project VBE compile (with a
  negative control), committed dotm/source/ribbon consistency, all VBA test
  suites and a feature coverage matrix.
- `test/Run-Tests.ps1` now also imports the settings form, which the previous
  hardcoded module list skipped.
