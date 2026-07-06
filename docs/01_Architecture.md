# 01 — Architecture

This document defines the complete architecture of the **CATIA Drawing Spell Checker**:
the module map, responsibilities, dependency graph, data model, runtime data flow, naming
conventions, and the incremental build order. Every later module is written to match this
contract so that the pieces integrate cleanly.

---

## 1. Design principles

1. **Read-only by default.** The drawing is never altered during scanning. The only write
   path is the Replace engine, which always asks for explicit confirmation first.
2. **One responsibility per module.** Each module owns a single concern (reading, spelling,
   navigation, export, …). No module reaches into another module's internals.
3. **Thin view, fat controller.** The UserForm (`frmSpellChecker`) only renders state and
   forwards events. All workflow logic lives in `modController`. This keeps the form's
   code-behind small and testable by substitution.
4. **Fail safe, never crash.** Every public entry point is wrapped by structured error
   handling routed through `modErrorHandler`. Inaccessible CATIA objects are skipped, not
   fatal.
5. **Deterministic COM lifecycle.** Word and Excel are created on demand, reused within a
   run, and always quit + released — including on error paths — to prevent orphan
   `WINWORD.EXE` / `EXCEL.EXE` processes.
6. **No magic numbers / no duplication.** All tunables and literals live in `modConfig`.

---

## 2. Layered view

```
┌──────────────────────────────────────────────────────────────────────┐
│  PRESENTATION                                                          │
│  frmSpellChecker (view)  ───────────────►  modController (workflow)    │
└──────────────────────────────────────────────────────────────────────┘
                 │                                   │
                 ▼                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│  DOMAIN SERVICES                                                       │
│  modDrawingReader   modWordEngine   modNavigation                     │
│  modReplaceEngine   modExcelExport  modTokenizer                      │
└──────────────────────────────────────────────────────────────────────┘
                 │                                   │
                 ▼                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│  FOUNDATION                                                           │
│  modConfig    modUtilities    modErrorHandler                        │
│  clsAnnotation (data)         clsSpellError (data)                    │
└──────────────────────────────────────────────────────────────────────┘
```

A higher layer may call a lower layer. A lower layer **never** calls upward. The two data
classes are passed between layers but contain no business logic beyond simple accessors.

---

## 3. Module catalogue

### Standard modules (`.bas`)

| Module              | Maps to brief's…      | Responsibility (single)                                                                 |
|---------------------|-----------------------|----------------------------------------------------------------------------------------|
| `modMain`           | Main                  | Public macro entry point `StartSpellChecker`; validates environment; shows the form.   |
| `modConfig`         | Configuration         | All constants, ignored words, ignored patterns, language, case-sensitivity, file paths.|
| `modController`     | UI Controller         | Holds session state; runs the scan pipeline; drives navigation, ignore, replace, export.|
| `modDrawingReader`  | CATIA Drawing Reader  | Walks sheets → views → annotations; emits a `Collection` of `clsAnnotation`.            |
| `modWordEngine`     | Word Spell Engine     | Word COM lifecycle; `IsCorrect`/`Suggest`; per-run word cache.                          |
| `modNavigation`     | Drawing Navigation    | Activates the correct sheet/view; attempts to select the annotation in CATIA.           |
| `modReplaceEngine`  | Replace Engine        | Replaces one / all occurrences after confirmation; updates the live CATIA object.       |
| `modExcelExport`    | Excel Export          | Builds and auto-formats the Excel report; manages Excel COM lifecycle.                  |
| `modTokenizer`      | Utilities (text)      | Splits text into words; classifies/filters tokens (numbers, M8, Ø20, DIN/ISO, …).      |
| `modUtilities`      | Utilities (general)   | String/file/COM helpers; safe object release; small reusable functions.                 |
| `modErrorHandler`   | Error Handler         | Central error reporting, optional log file, user-friendly message mapping.              |

### Class modules (`.cls`)

| Class           | Responsibility                                                                                  |
|-----------------|-------------------------------------------------------------------------------------------------|
| `clsAnnotation` | One piece of extracted text + its location metadata + a live reference to the CATIA object.      |
| `clsSpellError` | One misspelling: original word, suggestion, status; holds a back-reference to its `clsAnnotation`.|

### Form (`.frm` / `.frx`)

| Form              | Responsibility                                                              |
|-------------------|-----------------------------------------------------------------------------|
| `frmSpellChecker` | The UI. Declares controls, forwards button events to `modController`, renders state. |

> **Why `modTokenizer` is split from `modUtilities`:** token classification (deciding that
> `M8`, `Ø20`, `12mm`, `45°`, `DIN 933` must be ignored while `Mounting` must be checked) is
> the single most rules-heavy part of the app and benefits from living alone with its own
> tests and configuration hooks.

---

## 4. Dependency graph

```
modMain
  └─► modController
        ├─► modDrawingReader ──► clsAnnotation, modUtilities, modErrorHandler
        ├─► modTokenizer ──────► modConfig, modUtilities
        ├─► modWordEngine ─────► modConfig, modErrorHandler
        ├─► modNavigation ─────► clsAnnotation, modErrorHandler
        ├─► modReplaceEngine ──► clsSpellError, clsAnnotation, modErrorHandler
        ├─► modExcelExport ────► clsSpellError, modConfig, modErrorHandler
        └─► (produces/consumes) clsSpellError

frmSpellChecker ──► modController          (view → controller only)
All modules ──────► modErrorHandler        (cross-cutting)
All modules ──────► modConfig              (cross-cutting, read-only)
```

There are **no cycles**. `modConfig`, `modUtilities`, and `modErrorHandler` are leaves that
everything may depend on.

---

## 5. Data model

### `clsAnnotation`
Represents one extractable text item discovered in the drawing.

| Member            | Type        | Notes                                                              |
|-------------------|-------------|--------------------------------------------------------------------|
| `SheetName`       | `String`    | Owning sheet's name.                                               |
| `SheetIndex`      | `Long`      | 1-based index into `Sheets` for re-activation.                     |
| `ViewName`        | `String`    | Owning view's name (or `"<Background>"`).                          |
| `ViewIndex`       | `Long`      | 1-based index into the sheet's `Views`.                            |
| `ObjectType`      | `String`    | `"DrawingText"`, `"Note"`, `"Balloon"`, `"TableCell"`, `"DimText"`, … |
| `OriginalText`    | `String`    | The full, unmodified text of the item.                            |
| `CatiaObject`     | `Object`    | Live late-bound reference (e.g. `DrawingText`, `DrawingTable`).    |
| `RowIndex`        | `Long`      | For table cells only (else 0).                                     |
| `ColumnIndex`     | `Long`      | For table cells only (else 0).                                     |

`clsAnnotation` exposes a read-only `LocationDescription` property that formats a
human-readable location string for the status display.

### `clsSpellError`
Represents one misspelled word found inside a `clsAnnotation`.

| Member            | Type            | Notes                                                          |
|-------------------|-----------------|----------------------------------------------------------------|
| `OriginalWord`    | `String`        | The exact token flagged as misspelled.                         |
| `Suggestion`      | `String`        | Word's top suggestion (may be empty if none).                  |
| `Status`          | `String`        | `"Pending"`, `"Ignored"`, `"Replaced"`.                        |
| `Annotation`      | `clsAnnotation` | Back-reference for location + the CATIA object to navigate/replace. |

Convenience read-only pass-throughs (`SheetName`, `ViewName`, `ObjectType`, `OriginalText`)
delegate to `Annotation` so the UI and exporter never have to reach through the reference.

---

## 6. Runtime data flow (the scan pipeline)

```
User clicks "Scan Drawing"
        │
        ▼
modController.RunScan
        │  1. Validate active document is a CATDrawing      → modMain/modErrorHandler
        │  2. Read annotations                              → modDrawingReader  ⇒ Collection<clsAnnotation>
        │  3. Start Word once (invisible)                   → modWordEngine
        │  4. For each annotation:
        │        a. Tokenize OriginalText                   → modTokenizer ⇒ candidate words
        │        b. Filter out numbers/codes/units/symbols  → modTokenizer
        │        c. For each candidate word:
        │              - cache hit?  use cached verdict      → modWordEngine cache
        │              - else IsCorrect? / Suggest()         → modWordEngine (Word COM)
        │              - if wrong: build clsSpellError       ⇒ add to results
        │  5. Quit + release Word                           → modWordEngine (always)
        │  6. Hand results to the form                      → frmSpellChecker.PopulateResults
        ▼
User reviews → Next/Prev/Ignore/Replace/Export             → modController + services
```

**Performance contract:** Word is started exactly once per scan. Every distinct alphabetic
word is checked at most once; repeats are served from the cache (`Scripting.Dictionary`),
so a word that appears 200 times costs one Word round-trip.

---

## 7. Public interface contracts (high level)

These are the signatures later modules must honour. Full signatures are finalised when each
module is written, but the names and intent are fixed here so integration is predictable.

```vba
' modMain
Public Sub StartSpellChecker()                      ' macro entry point

' modController  (session state lives here)
Public Sub RunScan()
Public Sub GotoNextError()
Public Sub GotoPreviousError()
Public Sub IgnoreCurrent()
Public Sub IgnoreAll()
Public Sub ReplaceCurrent()
Public Sub ReplaceAllMatching()
Public Sub RefreshView()
Public Sub ExportReport()
Public Property Get Errors() As Collection          ' Collection of clsSpellError

' modDrawingReader
Public Function ReadAnnotations(ByVal drawingDoc As Object) As Collection   ' of clsAnnotation

' modTokenizer
Public Function ExtractCandidateWords(ByVal text As String) As Collection   ' of String
Public Function IsIgnorableToken(ByVal token As String) As Boolean

' modWordEngine
Public Sub StartEngine()
Public Function IsCorrect(ByVal word As String) As Boolean
Public Function Suggest(ByVal word As String) As String
Public Sub StopEngine()

' modNavigation
Public Sub NavigateTo(ByVal err As clsSpellError)

' modReplaceEngine
Public Function ReplaceOne(ByVal err As clsSpellError, ByVal newWord As String) As Boolean
Public Function ReplaceAll(ByVal errs As Collection, ByVal oldWord As String, ByVal newWord As String) As Long

' modExcelExport
Public Sub ExportToExcel(ByVal errs As Collection, ByVal drawingName As String)

' modErrorHandler
Public Sub HandleError(ByVal source As String, ByVal num As Long, ByVal desc As String)
Public Sub Log(ByVal message As String)
```

---

## 8. Naming & style conventions

| Element                  | Convention                         | Example                          |
|--------------------------|------------------------------------|----------------------------------|
| Standard module          | `mod` + PascalCase                 | `modDrawingReader`               |
| Class module             | `cls` + PascalCase                 | `clsSpellError`                  |
| UserForm                 | `frm` + PascalCase                 | `frmSpellChecker`                |
| Public procedure         | PascalCase, verb-first             | `ReadAnnotations`                |
| Private procedure        | PascalCase                         | `BuildResultRow`                 |
| Module-level variable    | `m_` + camelCase                   | `m_wordApp`, `m_errors`          |
| Local variable           | camelCase                          | `candidateWord`                  |
| Constant                 | `UPPER_SNAKE_CASE`                 | `DEFAULT_LANGUAGE_ID`            |
| Boolean                  | `Is/Has/Can` prefix                | `IsCorrect`, `HasSuggestion`     |
| Control (form)           | type prefix + PascalCase           | `btnScan`, `lstErrors`, `lblStatus` |

Additional rules: `Option Explicit` in every module; one job per procedure; every procedure
carries a header comment (purpose, params, returns); all COM objects released via
`modUtilities.ReleaseObject`; no procedure longer than ~60 lines without justification.

---

## 9. Error-handling strategy

- Every **public** entry point uses `On Error GoTo` and routes failures to
  `modErrorHandler.HandleError`, which logs and shows a friendly message, then returns
  control safely.
- The CATIA reader treats individual inaccessible objects with **inline** `On Error Resume
  Next` around the single property access, then restores normal handling — one bad object
  never aborts the scan.
- COM lifecycle routines (`modWordEngine.StopEngine`, `modExcelExport`) run their cleanup in
  an error-tolerant block so release always happens.
- Specific conditions explicitly handled: no active document, wrong document type (not a
  `CATDrawing`), no drawing open, Word not installed/launchable, protected/read-only
  drawing, empty annotations, generic COM failure, unexpected API error.

---

## 10. Incremental build order

The project is delivered bottom-up so each module compiles and integrates against already-
delivered code:

1. **`modConfig`** — no dependencies; establishes all constants and config surface.
2. **`clsAnnotation`, `clsSpellError`** — the data model used everywhere.
3. **`modUtilities`** — string/file/COM helpers (incl. `ReleaseObject`).
4. **`modErrorHandler`** — central error + logging (used by all later modules).
5. **`modTokenizer`** — word extraction + ignore rules (uses `modConfig`, `modUtilities`).
6. **`modWordEngine`** — Word COM engine + cache.
7. **`modDrawingReader`** — CATIA annotation extraction.
8. **`modNavigation`** — sheet/view activation + selection.
9. **`modReplaceEngine`** — confirmed replacement.
10. **`modExcelExport`** — formatted report.
11. **`modController`** — wires the services into the scan/review workflow.
12. **`frmSpellChecker`** — the UserForm (design spec + code-behind).
13. **`modMain`** — entry point that launches the form.

After step 13: integration checklist, then the user manual / developer guide are finalised
and future enhancements are catalogued.

---

## 11. Constraints honoured

- Offline only; no internet, no AI, no OCR.
- No Python, no .NET, no external DLLs.
- Office 2016 / VBA7; CATIA V5 R24 Automation API only.
- Drawing never modified without explicit user confirmation.
- Objects not reachable through the Automation API are skipped safely.
