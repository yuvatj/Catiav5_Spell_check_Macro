# 07 — UserForm Design Specification (`frmSpellChecker`)

VBA stores a form's visual layout in a **binary `.frx`** that cannot be authored as
text. So the form is delivered as this build specification plus the ready-made code-behind
in [`src/forms/frmSpellChecker.frm.txt`](../src/forms/frmSpellChecker.frm.txt). Build the
controls once (≈10 minutes), then paste the code.

> ⚠️ **The control names below must match exactly** — the code-behind refers to them by name.

---

## Build steps

1. In the VBA editor: **Insert → UserForm**.
2. In the **Properties** window set **(Name)** = `frmSpellChecker`.
   Optionally set `Width` = 624, `Height` = 560 (the code sets the caption itself).
3. Add each control from the table below (Toolbox → draw on the form), and for each one set
   its **(Name)** and **Caption** exactly as listed. Positions/sizes are in **points** and
   are a guide — fine-tune visually afterwards.
4. For `txtOriginalText` set `MultiLine` = True and `WordWrap` = True.
5. Press **F7** to open the code window and paste the contents of
   `frmSpellChecker.frm.txt` (keep one `Option Explicit` at the top).
6. Save. Run via `StartSpellChecker` (see `modMain`).

---

## Layout sketch

```
+----------------------------------------------------------------------------+
|  CATIA Drawing Spell Checker  v1.0.0                                        |
|                                                                            |
|  [ Scan Drawing ] [ Refresh ]                       [ Export Report ] [X]  |  <- btnScan,btnRefresh,btnExport,btnClose
|  +---------------------------- Current Error ----------------------------+ |
|  | Current Word:  [____________]      Sheet:      [____________]         | |
|  | Suggested:     [____________]      View:       [____________]         | |
|  | Object Type:   [____________]      Status:     [____________]         | |
|  | Original Text: [________________________________________________]    | |
|  +----------------------------------------------------------------------+ |
|  [ < Previous ] [ Next > ] [ Ignore ] [ Ignore All ] [ Replace ] [ Repl.All ]|
|  Error 0 of 0                                                               |  <- lblPosition
|  Word      Suggestion   Sheet     View      Object Type   Status            |  <- header labels
|  +----------------------------------------------------------------------+ |
|  |                          lstErrors  (ListBox)                        | |
|  |                                                                      | |
|  +----------------------------------------------------------------------+ |
|  Ready.                                                                     |  <- lblStatus (status bar)
+----------------------------------------------------------------------------+
```

---

## Control inventory

### Command buttons

| (Name)         | Caption        | Left | Top | Width | Height |
|----------------|----------------|------|-----|-------|--------|
| `btnScan`      | Scan Drawing   | 12   | 30  | 90    | 26     |
| `btnRefresh`   | Refresh        | 108  | 30  | 70    | 26     |
| `btnExport`    | Export Report  | 430  | 30  | 100   | 26     |
| `btnClose`     | Close          | 536  | 30  | 70    | 26     |
| `btnPrev`      | < Previous     | 12   | 210 | 80    | 26     |
| `btnNext`      | Next >         | 96   | 210 | 70    | 26     |
| `btnIgnore`    | Ignore         | 186  | 210 | 70    | 26     |
| `btnIgnoreAll` | Ignore All     | 260  | 210 | 80    | 26     |
| `btnReplace`   | Replace        | 360  | 210 | 80    | 26     |
| `btnReplaceAll`| Replace All    | 444  | 210 | 90    | 26     |

### Text boxes (display + editable suggestion)

| (Name)            | Purpose                | Left | Top | Width | Height | Notes                    |
|-------------------|------------------------|------|-----|-------|--------|--------------------------|
| `txtCurrentWord`  | misspelled word        | 110  | 70  | 150   | 18     | locked (set by code)     |
| `txtSuggestion`   | suggested correction   | 110  | 94  | 150   | 18     | **editable**             |
| `txtObjectType`   | object type            | 110  | 118 | 150   | 18     | locked                   |
| `txtSheet`        | sheet name             | 360  | 70  | 150   | 18     | locked                   |
| `txtView`         | view name              | 360  | 94  | 150   | 18     | locked                   |
| `txtStatus`       | status of this error   | 360  | 118 | 150   | 18     | locked                   |
| `txtOriginalText` | full annotation text   | 110  | 142 | 400   | 40     | MultiLine + WordWrap, locked |

### Labels

| (Name)            | Caption          | Left | Top | Width | Height | Notes                         |
|-------------------|------------------|------|-----|-------|--------|-------------------------------|
| `lblCurrentWord`  | Current Word:    | 12   | 72  | 95    | 16     | static                        |
| `lblSuggestion`   | Suggested Word:  | 12   | 96  | 95    | 16     | static                        |
| `lblObjectType`   | Object Type:     | 12   | 120 | 95    | 16     | static                        |
| `lblSheet`        | Sheet:           | 300  | 72  | 55    | 16     | static                        |
| `lblView`         | View:            | 300  | 96  | 55    | 16     | static                        |
| `lblStatusField`  | Status:          | 300  | 120 | 55    | 16     | static                        |
| `lblOriginalText` | Original Text:   | 12   | 144 | 95    | 16     | static                        |
| `lblPosition`     | Error 0 of 0     | 12   | 244 | 200   | 16     | updated by code               |
| `lblColumns`      | Word   Suggestion   Sheet   View   Object Type   Status | 14 | 262 | 590 | 14 | column header hint (static) |
| `lblStatus`       | Ready.           | 12   | 504 | 594   | 18     | status bar; set `BorderStyle`=1, `SpecialEffect`=0 |

### List box

| (Name)      | Left | Top | Width | Height | Notes                                            |
|-------------|------|-----|-------|--------|--------------------------------------------------|
| `lstErrors` | 12   | 280 | 594   | 215    | `ColumnCount`/`ColumnWidths` are set in code     |

> The columns shown are **Word · Suggestion · Sheet · View · Object Type · Status**. The brief
> specified the first five; *Status* is added as a sixth column because it is genuinely useful
> while reviewing (it shows Pending / Ignored / Replaced at a glance).

---

## Why a designer-built form (not a generated one)

A fully code-generated UI would need dynamic `Controls.Add` plus `WithEvents` sink classes —
more moving parts and harder to tweak. A designer-built form keeps the code-behind
conventional (`Private Sub btnX_Click()`), matches the documented architecture (a single
`frmSpellChecker`), and lets you reposition controls visually. If you would prefer a
zero-layout generated variant, it can be added later (see
[06_Future_Enhancements.md](06_Future_Enhancements.md)).
