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

> **No manual colour/font work needed.** `UserForm_Initialize` applies the whole visual theme
> (colours, fonts, button grouping, accelerator keys) at runtime - see "Theme & styling (v1.1)"
> below. Draw controls with any colour/caption/position; the code sets the real values on first
> run.

---

## Theme & styling (v1.1)

Every colour and font choice lives in one place — `ApplyModernTheme` in the code-behind — so it
can be retuned without hunting through the rest of the form's code. It runs from
`UserForm_Initialize`, so it applies automatically the moment the code-behind is pasted in; no
designer work is needed for any of this.

| What                                    | How                                                        |
|------------------------------------------|-------------------------------------------------------------|
| Font                                    | Segoe UI, 9pt, on every control (MSForms' Font is per-control, not cascading, so `ApplyModernTheme` loops `Me.Controls` and sets it explicitly) |
| Form background                        | very light grey `RGB(248,249,250)`                          |
| Read-only fields (`txtCurrentWord`, `txtOriginalText`) | pale grey `RGB(240,241,243)` - visibly different from... |
| The one editable field (`txtSuggestion`) | ...white `RGB(255,255,255)`, so it's obvious at a glance which box accepts typing |
| Accent colour (`btnScan`, `btnReplace`, `lstErrorsHeader`) | reuses `modConfig.EXPORT_HEADER_FILL_RGB`/`EXPORT_HEADER_FONT_RGB` - the same steel blue/white already used for the Excel report header, so the on-screen tool and the exported report read as one product |
| Everything else                          | left at the MSForms default (flat grey button face) - deliberately, so the two accent buttons stand out as "the important ones" |

**Why this stays flat rather than "app-like":** MSForms has no support for rounded corners,
gradients, shadows, or animation — chasing a web-style look isn't achievable here, and a
`CommandButton` with a custom `BackColor` already renders flat (no 3D chisel), which happens to
be the flat, modern look anyway. Dark mode was considered and rejected — it would clash with
CATIA's own classic-grey chrome around the form.

Two more runtime-only touches, also from `UserForm_Initialize`:
- **`ArrangeActionButtons`** groups the action row into a *navigate/look* cluster (Previous,
  Next, Reframe — nothing changes the drawing) and a *decide* cluster (Ignore, Replace, Add to
  Dictionary — these change state), with a visible gap between them.
- **`SetAccelerators`** gives every button a unique Alt+letter shortcut (see the command-button
  table below) so a user working through a long error list doesn't need the mouse for every
  decision.

---

## Layout sketch

```
+----------------------------------------------------------------------------+
|  CATIA Drawing Spell Checker  v1.1.0                                        |  <- window title bar (Me.Caption, set in code - NOT a control)
|                                                                            |
|  [ Scan Drawing ] [ Re-scan ]                       [ Export Report ]      |  <- btnScan (accent),btnRefresh,btnExport
|  +---------------------------- Current Error ----------------------------+ |
|  | Current Word: [__________]   Suggested Word: [____________]           | |  <- two short fields share one row (grey/white bg)
|  | Original Text:                                                        | |
|  | [__________________________________________________________________]▲| |
|  | [__________________________________________________________________] | |
|  | [__________________________________________________________________]▼| |  <- txtOriginalText, full width + taller, ScrollBars=Vertical
|  +----------------------------------------------------------------------+ |
|  [<Previous][Next>][Reframe]      [Ignore][Replace][Add to Dictionary]      |  <- two clusters: navigate/look, then decide
|  Error 0 of 0                                                               |  <- lblPosition
|  ▓Word    Suggestion  Sheet    View            Object Type▓                |  <- lstErrorsHeader, accent-coloured (frozen, native ListBox - not a Label)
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

**v1.1 button layout, captions, colours, and Accelerator keys are all set in code** (in
`UserForm_Initialize`, via `ArrangeActionButtons`, `SetAccelerators`, and `ApplyModernTheme`) —
`Left`, `Caption`, `BackColor`, `ForeColor`, and `Font` are all ordinary runtime MSForms
properties. This means the exact position/caption/colour you draw a control with at design time
barely matters — the code overrides it at startup. The tables below show the resulting v1.1
state so you know what to expect; you do not need to manually set colours or reposition the
action-row buttons in the designer.

---

## Control inventory

### Command buttons

| (Name)               | Caption (at draw time*) | Left* | Top | Width | Height | Accel. | Colour   |
|-----------------------|--------------------------|-------|-----|-------|--------|--------|----------|
| `btnScan`             | Scan Drawing             | 12    | 30  | 90    | 26     | S      | accent (steel blue) |
| `btnRefresh`          | Refresh                  | 108   | 30  | 70    | 26     | c      | default  |
| `btnExport`           | Export Report            | 430   | 30  | 100   | 26     | X      | default  |
| `btnPrev`             | < Previous               | 12    | 210 | 80    | 26     | P      | default  |
| `btnNext`             | Next >                   | 98    | 210 | 70    | 26     | N      | default  |
| `btnReframe`          | Reframe                  | 174   | 210 | 80    | 26     | R      | default  |
| `btnIgnore`           | Ignore                   | 290   | 210 | 70    | 26     | I      | default  |
| `btnReplace`          | Replace                  | 366   | 210 | 80    | 26     | L      | accent (steel blue) |
| `btnAddToDictionary`  | Add to Dictionary        | 452   | 210 | 130   | 26     | D      | default  |

\* **Caption and Left are overridden in code** — draw the buttons anywhere sensible with any
caption, `UserForm_Initialize` sets the real caption (`btnRefresh` → "Re-scan"), the real
`Left` (grouped into a navigate/look cluster and a decide cluster with a gap between them - see
`ArrangeActionButtons`), the `Accelerator` letter (see `SetAccelerators`), and the colour (see
`ApplyModernTheme`). The Left values above are the code's actual final positions, shown so you
know what to expect - not values you need to type into the Properties window.

> **v1.1 changes:** `btnClose` was removed (the window's native close box does the same thing -
> it already triggers `UserForm_QueryClose`, which runs the same cleanup). `btnIgnoreAll` was
> removed and its slot/control reused for the new `btnReframe`. `btnReplaceAll` was removed
> (no more drawing-wide bulk replace - every flagged word is decided individually) and its
> slot/control reused for the new `btnAddToDictionary`, widened to 130 for the longer caption.
> Reusing the two removed buttons' controls (rename + recaption) instead of deleting and
> redrawing keeps this a Properties-window edit, not a from-scratch rebuild. The action row is
> now visually grouped into two clusters (navigate/look, then decide) and every button has an
> Alt+letter accelerator; "Refresh" is renamed "Re-scan" since it reloads the dictionary and
> runs a full new scan, not just a display refresh. `btnScan` and `btnReplace` get the same
> accent colour as the Excel report header, so the two feel like one product.

### Text boxes (display + editable suggestion)

| (Name)            | Purpose                | Left | Top | Width | Height | Notes                    |
|-------------------|------------------------|------|-----|-------|--------|--------------------------|
| `txtCurrentWord`  | misspelled word        | 110  | 70  | 150   | 18     | locked; pale grey background (set in code) |
| `txtSuggestion`   | suggested correction   | 400  | 70  | 150   | 18     | **editable**; white background; moved up to share row 1 with Current Word |
| `txtOriginalText` | full annotation text   | 110  | 96  | 500   | 100    | MultiLine + WordWrap; locked; pale grey background; `ScrollBars` = Vertical (all set in code); full width + taller |

> **v1.1 changes:** `txtSheet`, `txtView`, `txtStatus` and now `txtObjectType` were all removed -
> that data is already shown as list columns, so repeating it in the detail panel was redundant.
> With four fields gone, the panel is re-optimised: `txtCurrentWord` and `txtSuggestion` share
> **row 1**, and `txtOriginalText` expands to fill the rest (full width, ~triple height) since
> it's the field the user actually reads. Positions are a guide - fine-tune visually. Read-only
> fields now get a pale grey background and the one editable field (Suggestion) stays white -
> set in `ApplyModernTheme`, not something you draw - so at a glance it's obvious which box you
> can type in.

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
| `lstErrorsHeader`  | 12   | 262 | 594   | 18     | frozen header row (v1.1, new). One row, no scrollbar. `ColumnCount`/`ColumnWidths`/`List`/`BorderStyle`/`SpecialEffect` set in `SetupHeaderRow`; `BackColor`/`ForeColor` (accent colour, white text) set in `ApplyModernTheme`. |
| `lstErrors`        | 12   | 280 | 594   | 215    | `ColumnCount`/`ColumnWidths`/`BorderStyle`/`SpecialEffect` set in code. Sits directly under `lstErrorsHeader` with no gap. |

> **v1.1 changes:** `lstErrorsHeader` is new - a genuine frozen header row built from a second,
> single-row `ListBox` sharing the *exact same* `ColumnWidths` string as `lstErrors` (both are
> driven by one constant, `LIST_COLUMN_WIDTHS`, in the code-behind), so the columns are
> guaranteed to line up - not eyeballed like the old `lblColumns` label was. `lstErrors` also
> now has a soft sunken border (`SpecialEffect` = 2) instead of a harsh flat black rule. The
> header row is coloured with the same accent as the Excel report header (`ApplyModernTheme`).

> **v1.1 columns:** now **Word · Suggestion · Sheet · View · Object Type** - five, not six.
> *Status* was dropped: resolved rows disappear from the list entirely as soon as they're
> handled (see `01_Architecture.md`), so every visible row always read "Pending" anyway - the
> column carried no information. The freed width went to **View** (90→130), which was
> previously truncating longer view names like "Measuring Points.3" in testing.

---

## Why a designer-built form (not a generated one)

A fully code-generated UI would need dynamic `Controls.Add` plus `WithEvents` sink classes —
more moving parts and harder to tweak. A designer-built form keeps the code-behind
conventional (`Private Sub btnX_Click()`), matches the documented architecture (a single
`frmSpellChecker`), and lets you reposition controls visually. If you would prefer a
zero-layout generated variant, it can be added later (see
[06_Future_Enhancements.md](06_Future_Enhancements.md)).
