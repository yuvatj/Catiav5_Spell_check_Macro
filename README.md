# CATIA Drawing Spell Checker

An in-CATIA spell checker for **CATIA V5 R24** drawing annotations, written entirely in
**CATIA VBA**. It extracts text from a `CATDrawing`, checks spelling using Microsoft Word's
built-in engine through COM automation, and presents the results in a professional UserForm.

> **Proof of Concept.** The priority is stability, readability, and ease of demonstration —
> not advanced features. The application **never modifies the drawing automatically**; it only
> identifies misspellings and proposes corrections, and replaces text **only when the user
> explicitly confirms it**.

---

## Key characteristics

| Aspect                | Decision                                                                 |
|-----------------------|--------------------------------------------------------------------------|
| Target CAD            | CATIA V5 R24                                                              |
| Language              | CATIA VBA (Office 2016 VBA7 host)                                         |
| Spell engine          | Microsoft Word, invisible, via late/early COM binding                    |
| Report output         | Microsoft Excel worksheet (auto-formatted)                               |
| Dependencies          | None beyond Office + CATIA. No Python, no .NET, no external DLLs, no OCR, no AI, no internet |
| Operation             | 100% offline                                                             |
| Safety                | Read-only by default; replacement requires explicit confirmation         |

---

## Repository layout

```
Catia_V5_Spell_Check/
├── README.md                     ← you are here
├── docs/                         ← all documentation
│   ├── 01_Architecture.md        ← module map, data flow, data model, build order
│   ├── 02_Installation.md        ← how to import the project into CATIA VBA
│   ├── 03_References_Setup.md     ← CATIA / Word / Excel COM reference settings
│   ├── 04_User_Manual.md          ← end-user guide
│   ├── 05_Developer_Guide.md      ← internals, conventions, extension points
│   └── 06_Future_Enhancements.md  ← roadmap beyond the POC
├── src/
│   ├── modules/                  ← standard modules (.bas)
│   ├── classes/                  ← class modules (.cls)
│   └── forms/                    ← UserForm (.frm/.frx) + design spec
├── samples/
│   └── CompanyDictionary.txt     ← sample custom dictionary
└── build/                        ← (optional) packaged exports for distribution
```

## Build status

This project is built **incrementally**. See
[docs/01_Architecture.md](docs/01_Architecture.md) for the module map and the planned
build order. Each module is delivered one at a time and integrates cleanly with the
modules that precede it.

| # | Component            | File                                  | Status      |
|---|---------------------|---------------------------------------|-------------|
| 0 | Architecture & docs | `docs/`                               | ✅ Complete |
| 1 | Configuration       | `src/modules/modConfig.bas`           | ✅ Complete |
| 2 | Data model          | `src/classes/clsAnnotation.cls`, `clsSpellError.cls` | ✅ Complete |
| 3 | Utilities           | `src/modules/modUtilities.bas`        | ✅ Complete |
| 4 | Error handler       | `src/modules/modErrorHandler.bas`     | ✅ Complete |
| 5 | Tokenizer / filter  | `src/modules/modTokenizer.bas`        | ✅ Complete |
| 6 | Word spell engine   | `src/modules/modWordEngine.bas`       | ✅ Complete |
| 7 | Drawing reader      | `src/modules/modDrawingReader.bas`    | ✅ Complete |
| 8 | Navigation          | `src/modules/modNavigation.bas`       | ✅ Complete |
| 9 | Replace engine      | `src/modules/modReplaceEngine.bas`    | ✅ Complete |
| 10| Excel export        | `src/modules/modExcelExport.bas`      | ✅ Complete |
| 11| UI controller       | `src/modules/modController.bas`       | ✅ Complete |
| 12| UserForm            | `src/forms/frmSpellChecker.frm.txt` + design spec | ✅ Complete |
| 13| Entry point         | `src/modules/modMain.bas`             | ✅ Complete |

## Quick start (after the project is built and imported)

1. Open your `CATDrawing` in CATIA V5 R24.
2. In CATIA: **Tools → Macro → Macros…**, select `StartSpellChecker`, click **Run**.
3. Click **Scan Drawing**, review the errors, and optionally **Export Report**.

Full setup instructions live in [docs/02_Installation.md](docs/02_Installation.md).
