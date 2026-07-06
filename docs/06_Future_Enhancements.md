# 06 — Future Enhancements

> **Status:** placeholder — finalised at project close. Initial candidate list below.

Beyond the POC, candidate improvements include:

- **3D model coverage:** extend the reader to `CATPart` / `CATProduct` annotations
  (PMI, captions, GD&T text) using the same pipeline.
- **Grammar checking:** use Word's grammar engine in addition to spelling.
- **Multi-language detection:** auto-detect language per annotation; per-sheet language.
- **Custom dictionary management UI:** add/remove company terms from inside the form.
- **Batch mode:** scan a folder of `CATDrawing` files headless and emit one combined report.
- **Inline highlighting:** colour-flag offending views/annotations directly in CATIA.
- **Severity/whitelist rules:** distinguish "likely typo" from "unknown technical term".
- **Configurable export targets:** CSV / PDF in addition to Excel.
- **Undo log:** record every replacement to allow a guided rollback.
- **Performance telemetry:** report words checked, cache hit-rate, and elapsed time.
