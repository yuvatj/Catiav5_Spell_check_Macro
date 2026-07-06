# 02 — Installation

How to import the CATIA Drawing Spell Checker into CATIA V5 R24 and run it.

---

## A. Prepare the dictionary + log folder (recommended)

1. Create a folder, e.g. `C:\CATIA_SpellCheck\`.
2. Copy `samples/CompanyDictionary.txt` into it.
3. These two defaults in `modConfig` point there — change them if you use another path:
   - `DEFAULT_DICTIONARY_PATH = "C:\CATIA_SpellCheck\CompanyDictionary.txt"`
   - `LOG_FILE_PATH = "C:\CATIA_SpellCheck\SpellChecker.log"`

The app still runs if these are missing (the dictionary is simply skipped and logging is
silently disabled), but setting them up gives you the company-dictionary and logging features.

---

## B. Import the source into a CATIA VBA project

1. In CATIA: **Tools → Macro → Visual Basic Editor** (opens the VBA IDE).
2. **File → Import File…** and import each of these (order does not matter):

   **Standard modules** (`src/modules/`)
   - `modConfig.bas`
   - `modUtilities.bas`
   - `modErrorHandler.bas`
   - `modTokenizer.bas`
   - `modWordEngine.bas`
   - `modDrawingReader.bas`
   - `modNavigation.bas`
   - `modReplaceEngine.bas`
   - `modExcelExport.bas`
   - `modController.bas`
   - `modMain.bas`

   **Class modules** (`src/classes/`)
   - `clsAnnotation.cls`
   - `clsSpellError.cls`

3. **Build the UserForm** `frmSpellChecker` by following
   [07_FormDesign.md](07_FormDesign.md), then paste the code from
   `src/forms/frmSpellChecker.frm.txt` into its code window.

4. Confirm the module list matches [01_Architecture.md](01_Architecture.md) §3.

> The project uses **late binding** for Word, Excel and Scripting, so you normally do **not**
> need to add any references. Optional early-binding setup (for IntelliSense while developing)
> is in [03_References_Setup.md](03_References_Setup.md).

---

## C. Compile and save

1. In the VBA editor: **Debug → Compile** (fix any reported issue — there should be none if
   all modules and the form are present).
2. **File → Save** the VBA project (`.catvba`).

---

## D. Run

1. Open a `CATDrawing` in CATIA V5 R24.
2. **Tools → Macro → Macros…** — the list shows project modules, not individual
   Subs. Select **`modMain`** → click **Run** (CATIA runs that module's `CATMain`
   sub, which calls `StartSpellChecker`).
3. Click **Scan Drawing**.

---

## Troubleshooting

| Symptom                                   | Cause / fix                                                            |
|-------------------------------------------|------------------------------------------------------------------------|
| "Compile error: Sub or Function not defined" | A module or the form was not imported, or the form/control names differ from the spec. |
| "The active document is not a CATDrawing" | Activate a drawing window before scanning.                             |
| Every word reported correct               | Word's proofing tools for `LanguageId` are not installed, or the wrong `LanguageId` is set in `modConfig`. |
| "Microsoft Word could not be started"     | Word is not installed/registered, or blocked by policy.                |
| Macro will not run                        | Enable macros: **Tools → Options → General → Macros** (and Windows/Office macro security). |
| A leftover `WINWORD.EXE`                   | Should not occur — the engine always quits Word; if it does, report it (it indicates an unhandled path). |

---

## Deploying to another computer

Because the application uses **late binding** (`CreateObject`) for Word, Excel, and
Scripting, there are **no machine-specific COM references to configure** on the target PC —
the most common cause of "works here, breaks there" is avoided by design.

### Prerequisites on the target computer

| Requirement                | Why                                                        |
|----------------------------|------------------------------------------------------------|
| CATIA V5 **R24**           | VBA projects are release-sensitive; match the release.     |
| Microsoft **Office 2016**  | Word = spell engine, Excel = report export.                |
| Word **proofing tools** for the target language | The actual spell-check dictionary. If missing, Word reports everything as correct. |
| CATIA macro execution allowed | Macros must not be blocked by local/IT security policy. |

### What to hand over

This project contains a **UserForm** (`frmSpellChecker`). In CATIA, UserForms can only be
stored in a **VBA project file (`.catvba`)** — not in a single-file `.CATScript`/`.catvbs`
macro. Therefore distribution is:

1. **`CatiaSpellChecker.catvba`** — the compiled VBA project (all modules, classes, form).
2. **`CompanyDictionary.txt`** — the custom dictionary (see `samples/`).

Place both in a folder that every user can reach — a **shared network drive (UNC path)** is
ideal so all engineers share one library and one dictionary.

### Install & run steps (target computer)

1. Copy the two files above to the chosen folder.
2. CATIA → **Tools → Macro → Macros…**
3. Click **Macro libraries…** → set **Library type** to **VBA Projects** →
   **Add existing library…** → browse to `CatiaSpellChecker.catvba`.
   (If the file doesn't show up when browsing, "Library type" is almost always
   the cause — it can reset to a different value, especially after removing
   an existing library. Set it back to **VBA Projects** and browse again.)
4. Back in the **Macros** dialog, the list shows project modules — select
   **`modMain`** → **Run**.

### Portability gotchas (handled in code)

- **Dictionary path:** `modConfig` resolves `CompanyDictionary.txt` relative to a
  configurable/shared location with a safe fallback, so a hard-coded `D:\…` path never
  breaks deployment.
- **Proofing language:** `modWordEngine` sets the proofing language on its context document;
  if those proofing tools are missing, Word simply reports words as correct — set the right
  `LanguageId` and install the matching proofing tools.

> Full reference-library notes (and the optional early-binding setup for developers) live in
> [03_References_Setup.md](03_References_Setup.md).
