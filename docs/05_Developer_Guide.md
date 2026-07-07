# 05 — Developer Guide

Internals and extension points. Read [01_Architecture.md](01_Architecture.md) first for the
layer map and dependency graph; this document covers how each module actually works and where
to change things.

---

## Module responsibilities (as built)

| Module / class       | Key public surface                                              |
|----------------------|------------------------------------------------------------------|
| `modConfig`          | constants + `LanguageId`/`CaseSensitive`/`DictionaryPath` props, `CompareMode`, `SpecialSymbolChars`, `ExtraWordLetters`, `IsIgnoredExactWord`, `ResolveDictionaryPath`, `ReloadCompanyDictionary`, `AddWordToDictionary` |
| `clsAnnotation`      | data fields only (plain data holder)                             |
| `clsSpellError`      | `OriginalWord/Suggestion/Status/Annotation` + pass-through props |
| `modUtilities`       | `ReleaseObject`, `IsLetterChar/IsDigitChar`, `ContainsDigit/ContainsAnyChar`, `WordsEqual`, `ReplaceWholeWord`, `FormatCount`, `NowTimestamp` |
| `modErrorHandler`    | `HandleError`, `ShowInfo`, `Confirm`, `Log`                      |
| `modTokenizer`       | `ExtractCandidateWords`, `IsIgnorableToken`                      |
| `modWordEngine`      | `StartEngine`, `IsCorrect`, `Suggest`, `StopEngine`              |
| `modDrawingReader`   | `ReadAnnotations`                                                |
| `modNavigation`      | `NavigateTo`, `ReframeOn` (view-only zoom/pan)                    |
| `modReplaceEngine`   | `ReplaceOne`                                                     |
| `modExcelExport`     | `ExportToExcel`                                                  |
| `modController`      | `RunScan`, `SelectError`, navigation/reframe/ignore/replace/add-to-dictionary/refresh/export, `BindForm`, `Cleanup` (session state; `GetPendingErrors` is Private) |
| `frmSpellChecker`    | view: forwards events, `SetStatus/PopulateErrors/ShowError/ClearDisplay/SuggestionText` |
| `modMain`            | `CATMain` (entry point CATIA runs), `StartSpellChecker`           |

---

## CATIA object model path used by the reader

```
DrawingDocument
  └─ Sheets        (1-based)              ── SheetIndex
       └─ Sheet.Name, Sheet.Activate
       └─ Views     (1-based)             ── ViewIndex
            └─ View.Name, View.Activate
            ├─ Texts       → DrawingText.Text            ("DrawingText")
            ├─ Tables      → DrawingTable.GetCellString  ("TableCell", row/col)
            └─ Dimensions  → DrawingDimension.GetValue.GetText(0)  ("Dimension", best-effort)
```

Every collection/property access in `modDrawingReader` is wrapped with
`On Error Resume Next` and `Is Nothing` / `LenB` checks, so an object the API cannot expose is
skipped without aborting the scan. Tables and Dimensions can be turned off via
`READ_TABLES` / `READ_DIMENSIONS` in `modConfig`.

## Word spell-check technique

`modWordEngine` creates `Word.Application` invisibly with alerts off, adds one hidden document
(context for `GetSpellingSuggestions`), and uses:

- `Application.CheckSpelling(word)` → `Boolean` (correct?), cached in `m_correctCache`.
- `Application.GetSpellingSuggestions(word).Item(1).Name` → top suggestion, cached in
  `m_suggestCache`.

**Caching** means each distinct word costs one round-trip regardless of how many times it
appears. `StopEngine` closes the doc with `WD_DO_NOT_SAVE`, quits Word, and releases every
reference — the orphan-process guard. It is called on the success path, on the `RunScan` error
path, and on form close (`modController.Cleanup`).

## Tokenizer rules

`SplitIntoTokens` keeps letters, digits and special symbols together so engineering tokens
(`Ø20`, `12mm`) survive as a unit; whitespace/punctuation break tokens. `IsIgnorableToken`
then applies, in order: min length → contains digit → contains special symbol → on ignore list
→ not all-letters. Only survivors reach Word. Tune via `modConfig` (`MIN_WORD_LENGTH`,
`IGNORE_TOKENS_CONTAINING_DIGITS`, `SpecialSymbolChars`, the ignore lists).

## Replacement & whole-word safety

`modUtilities.ReplaceWholeWord` only replaces standalone occurrences (boundaries checked with
`IsWordChar`), so fixing `the` never corrupts `theory`. `modReplaceEngine.WriteBackText`
dispatches by `ObjectType`: `DrawingText.Text =` and `DrawingTable.SetCellString`; dimensions
return `False` (manual edit). `ReplaceOne` acts within one annotation only - there is no
drawing-wide bulk replace, so each flagged occurrence is confirmed individually.

## Pending vs. full history (`GetPendingErrors`)

`modController` keeps two views over the same session:

- `m_errors` — every `clsSpellError` found this scan, any status (Pending/Ignored/Replaced).
  Never filtered; this is what `ExportReport` passes to `modExcelExport`, so the Excel report
  is always a complete record of the session.
- `GetPendingErrors()` (Private) — rebuilds a fresh `Collection` of just the `STATUS_PENDING`
  items from `m_errors`, every time it's called. `SelectError`, `TryCurrent`, and every
  `PopulateErrors` call in `RunScan`/`IgnoreCurrent`/`AddCurrentToDictionary`/`ReplaceCurrent`
  use this, not `m_errors` - that's why a resolved item disappears from the on-screen list and
  the *"Error X of Y"* count drops immediately, without touching what gets exported.

It's rebuilt several times per single user action (once each in `TryCurrent`, `PopulateErrors`,
`SelectError`) - a deliberate simplicity-over-micro-optimisation choice; at realistic
per-drawing error counts this costs microseconds, so passing one collection through by
parameter isn't worth the extra complexity.

## COM lifecycle & orphan-process checklist

- Word: `StartEngine`/`StopEngine`; `StopEngine` always reached. ✔
- Excel: created invisible, made visible on success and handed to the user (references
  released); quit if an error occurs while still invisible. ✔
- Every object reference released via `modUtilities.ReleaseObject` or `Set … = Nothing`. ✔
- Class teardowns (`clsAnnotation`, `clsSpellError`) drop their held references. ✔

## Conventions

See [01_Architecture.md](01_Architecture.md) §8–§9. Highlights: `Option Explicit` everywhere;
late-bound enum values redefined as named local constants; parameters named `spellErr` (never
`err`) to avoid shadowing the VBA `Err` object; one job per procedure.

---

## How to extend

| Goal                                   | Where to change                                                        |
|----------------------------------------|------------------------------------------------------------------------|
| Accept more company terms              | edit `CompanyDictionary.txt` (or `IGNORED_EXACT_WORDS` in `modConfig`). |
| Add an ignore pattern                  | extend `SpecialSymbolChars` / the rules in `modTokenizer.IsIgnorableToken`. |
| Change spell-check language            | set `modConfig.LanguageId` (and install Word proofing tools).          |
| Read another annotation type           | add a `ReadXxx` routine in `modDrawingReader` that emits `clsAnnotation`. |
| Support replacing a new type           | add a `Case` in `modReplaceEngine.WriteBackText`.                      |
| Add an export column                   | extend `BuildHeader` + `FillData` + `COL_COUNT` in `modExcelExport`.   |
| Change a status-bar message            | edit the `MSG_*` constants in `modConfig`.                             |

## Demo / test checklist

1. No document open → Scan → friendly "no document" message.
2. A `CATPart` active → Scan → "not a CATDrawing" message.
3. A drawing with known typos → Scan → mistakes listed; correct words and `M8`/`Ø20`/`12mm`
   ignored.
4. Select an error → correct sheet/view activates, annotation highlights. If it's not visible,
   Reframe → view zooms/pans to it (works for Dimensions too, even though they can't be
   auto-replaced).
5. Replace (confirm) → drawing text updates; the item disappears from the list; count drops.
6. Add to Dictionary (confirm) → word is appended to `CompanyDictionary.txt`; every pending
   occurrence of it disappears from the list in one go.
7. Export Report → formatted Excel sheet opens, and still lists every item from this scan
   (Pending/Ignored/Replaced), even ones no longer visible in the on-screen list.
8. Close the form mid-scan (via the window's own close box - there is no separate Close
   button) → no `WINWORD.EXE` left in Task Manager.
