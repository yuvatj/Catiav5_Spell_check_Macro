# 07 — UserForm Design Specification (`frmSpellChecker`)

VBA stores a form's visual layout in a **binary `.frx`** that cannot be authored as
text. So the form is delivered as this build specification plus the ready-made code-behind
in [`src/forms/frmSpellChecker.frm.txt`](../src/forms/frmSpellChecker.frm.txt). Build the
controls once (≈10 minutes), then paste the code.

> ⚠️ **The control names below must match exactly** — the code-behind refers to them by name.

This document describes the **current (v1.1) target layout**. If you are updating an existing
v1.0 form rather than building from scratch, see the migration steps your assistant/session
gave you, or work from the diff against the v1.0 tables (below) yourself.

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
6. Save. Run via **Tools → Macro → Macros… → select `modMain` → Run** (CATIA's Macros dialog
   lists modules, not individual Subs; running a module executes its `CATMain`, which calls
   `StartSpellChecker`).

---

## Layout sketch

```
+----------------------------------------------------------------------------+
|  CATIA Drawing Spell Checker  v1.1.0                                        |  <- window title bar (Me.Caption, set in code - NOT a control)
|                                                                            |
|  [ Scan Drawing ] [ Refresh ]                       [ Export Report ]      |  <- btnScan,btnRefresh,btnExport
|  +---------------------------- Current Error ----------------------------+ |
|  | Current Word: [__________]   Suggested Word: [____________]           | |  <- two short fields share one row
|  | Original Text:                                                        | |
|  | [__________________________________________________________________]▲| |
|  | [__________________________________________________________________] | |
|  | [__________________________________________________________________]▼| |  <- txtOriginalText, full width + taller, ScrollBars=Vertical
|  +----------------------------------------------------------------------+ |
|  [ < Previous ] [ Next > ] [ Ignore ] [ Reframe ] [ Replace ] [ Add to Dict.]|
|  Error 0 of 0                                                               |  <- lblPosition
|  Word      Suggestion   Sheet     View      Object Type   Status            |  <- lstErrorsHeader (frozen, native ListBox - not a Label)
|  +----------------------------------------------------------------------+ |
|  |                          lstErrors  (ListBox)                        | |
|  |                                                                      | |
|  +----------------------------------------------------------------------+ |
|  Ready.                                                                     |  <- lblStatus (status bar)
+----------------------------------------------------------------------------+
```

Note: the window title bar already shows the app name/version — there is **no separate Label**
for it inside the form body. An earlier build accidentally added one (this sketch's title line
was ambiguous about that); if your form has a body Label duplicating the title, delete it.

**v1.1 optimized detail panel:** with Sheet/View/Status/Object Type all removed (they're list
columns), only three fields remain. The two short ones — Current Word and Suggested Word — now
share **one row** using the full form width, and `txtOriginalText` grows to **full width and
roughly triple height** to fill the space the removed fields left behind. This is the single
most-read field (the full sentence with the »misspelled« word marked), so it deserves the room.

---

## Control inventory

### Command buttons

| (Name)               | Caption            | Left | Top | Width | Height |
|-----------------------|--------------------|------|-----|-------|--------|
| `btnScan`             | Scan Drawing       | 12   | 30  | 90    | 26     |
| `btnRefresh`          | Refresh            | 108  | 30  | 70    | 26     |
| `btnExport`           | Export Report      | 430  | 30  | 100   | 26     |
| `btnPrev`             | < Previous         | 12   | 210 | 80    | 26     |
| `btnNext`             | Next >             | 96   | 210 | 70    | 26     |
| `btnIgnore`           | Ignore             | 186  | 210 | 70    | 26     |
| `btnReframe`          | Reframe            | 260  | 210 | 80    | 26     |
| `btnReplace`          | Replace            | 360  | 210 | 80    | 26     |
| `btnAddToDictionary`  | Add to Dictionary  | 444  | 210 | 130   | 26     |

> **v1.1 changes:** `btnClose` was removed (the window's native close box does the same thing -
> it already triggers `UserForm_QueryClose`, which runs the same cleanup). `btnIgnoreAll` was
> removed and its slot/control reused for the new `btnReframe`. `btnReplaceAll` was removed
> (no more drawing-wide bulk replace - every flagged word is decided individually) and its
> slot/control reused for the new `btnAddToDictionary`, widened to 130 for the longer caption.
> Reusing the two removed buttons' controls (rename + recaption) instead of deleting and
> redrawing keeps this a Properties-window edit, not a from-scratch rebuild.

### Text boxes (display + editable suggestion)

| (Name)            | Purpose                | Left | Top | Width | Height | Notes                    |
|-------------------|------------------------|------|-----|-------|--------|--------------------------|
| `txtCurrentWord`  | misspelled word        | 110  | 70  | 150   | 18     | locked                   |
| `txtSuggestion`   | suggested correction   | 400  | 70  | 150   | 18     | **editable**; moved up to share row 1 with Current Word |
| `txtOriginalText` | full annotation text   | 110  | 96  | 500   | 100    | MultiLine + WordWrap; locked; `ScrollBars` = Vertical (set in code); full width + taller |

> **v1.1 changes:** `txtSheet`, `txtView`, `txtStatus` and now `txtObjectType` were all removed -
> that data is already shown as list columns, so repeating it in the detail panel was redundant.
> With four fields gone, the panel is re-optimised: `txtCurrentWord` and `txtSuggestion` share
> **row 1**, and `txtOriginalText` expands to fill the rest (full width, ~triple height) since
> it's the field the user actually reads. Positions are a guide - fine-tune visually.

### Labels

| (Name)            | Caption          | Left | Top | Width | Height | Notes                         |
|-------------------|------------------|------|-----|-------|--------|-------------------------------|
| `lblCurrentWord`  | Current Word:    | 12   | 72  | 95    | 16     | static                        |
| `lblSuggestion`   | Suggested Word:  | 300  | 72  | 95    | 16     | static; moved up beside Current Word |
| `lblOriginalText` | Original Text:   | 12   | 96  | 95    | 16     | static                        |
| `lblPosition`     | Error 0 of 0     | 12   | 244 | 200   | 16     | updated by code               |
| `lblStatus`       | Ready.           | 12   | 504 | 594   | 18     | status bar; set `BorderStyle`=1, `SpecialEffect`=0 |

> **v1.1 changes:** `lblSheet`, `lblView`, `lblStatusField` and now `lblObjectType` were removed
> along with their textboxes (see above). `lblColumns` was removed - it was a hand-positioned
> label that inevitably drifted out of alignment with the list's real column widths (see below).

### List boxes

| (Name)            | Left | Top | Width | Height | Notes                                            |
|--------------------|------|-----|-------|--------|--------------------------------------------------|
| `lstErrorsHeader`  | 12   | 262 | 594   | 18     | frozen header row (v1.1, new). One row, no scrollbar. `ColumnCount`/`ColumnWidths`/`List`/`BorderStyle`/`SpecialEffect`/`BackColor` all set in code from `SetupHeaderRow`. |
| `lstErrors`        | 12   | 280 | 594   | 215    | `ColumnCount`/`ColumnWidths`/`BorderStyle`/`SpecialEffect` set in code. Sits directly under `lstErrorsHeader` with no gap. |

> **v1.1 changes:** `lstErrorsHeader` is new - a genuine frozen header row built from a second,
> single-row `ListBox` sharing the *exact same* `ColumnWidths` string as `lstErrors` (both are
> driven by one constant, `LIST_COLUMN_WIDTHS`, in the code-behind), so the columns are
> guaranteed to line up - not eyeballed like the old `lblColumns` label was. `lstErrors` also
> now has a soft sunken border (`SpecialEffect` = 2) instead of a harsh flat black rule.

> The columns shown are **Word · Suggestion · Sheet · View · Object Type · Status**. The brief
> specified the first five; *Status* is added as a sixth column because it is genuinely useful
> while reviewing (it shows Pending / Ignored / Replaced at a glance) - though in practice a
> resolved row now disappears from the list entirely (see `01_Architecture.md`), so every
> visible row always reads Pending.

---

## Why a designer-built form (not a generated one)

A fully code-generated UI would need dynamic `Controls.Add` plus `WithEvents` sink classes —
more moving parts and harder to tweak. A designer-built form keeps the code-behind
conventional (`Private Sub btnX_Click()`), matches the documented architecture (a single
`frmSpellChecker`), and lets you reposition controls visually. If you would prefer a
zero-layout generated variant, it can be added later (see
[06_Future_Enhancements.md](06_Future_Enhancements.md)).
