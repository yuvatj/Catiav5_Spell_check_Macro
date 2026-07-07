# 04 — User Manual

A short guide to using the **CATIA Drawing Spell Checker**.

---

## 1. Before you start

- Open the `CATDrawing` you want to check in **CATIA V5 R24**.
- The tool **never changes your drawing on its own** — it only finds possible spelling
  mistakes and suggests corrections. Changes happen only when you click **Replace** and
  confirm.

## 2. Launch

**Tools → Macro → Macros…** — the list shows the project's modules, not individual macros.
Select **`modMain`**, click **Run**. The window opens and stays on top while you keep working
in CATIA (there's no separate Close button - the window's own close box (X) works normally).

## 3. The window at a glance

- **Buttons (top):** Scan Drawing, Re-scan, Export Report.
- **Current Error panel:** the selected mistake — Current Word, an editable Suggested Word, and
  the full Original Text it came from with the misspelled word marked »like this« so it's easy
  to spot (scroll the box if the text is long). Read-only fields are shaded pale grey; the one
  field you can type in (Suggested Word) is white. Sheet, View, Status and Object Type aren't
  repeated here - they're already visible as list columns.
- **Action buttons:** grouped into two clusters - *Previous, Next, Reframe* (just looking around,
  nothing changes), then a gap, then *Ignore, Replace, Add to Dictionary* (these decide the
  outcome). Every button has an underlined Alt+letter shortcut (e.g. Alt+L for Replace, Alt+I
  for Ignore) so you can work through a long list without reaching for the mouse.
- **Results list:** every mistake still awaiting a decision — Word · Suggestion · Sheet · View ·
  Object Type, with a frozen, colour-highlighted header row that always stays aligned with the
  columns below it. Handled items (Ignored / Replaced / Added to Dictionary) drop out of this
  list immediately, and the *"Error X of Y"* count shrinks to match.
- **Status bar (bottom):** progress and result messages.

## 4. Scan

Click **Scan Drawing**. The status bar shows *Scanning drawing…* then *Checking spelling…*,
and finally e.g. *Completed - 15 error(s) found*. The list fills with the mistakes.

## 5. Review each mistake

- Click a row, or use **Next ▶ / ◀ Previous**, to load a mistake into the Current Error panel.
- The tool tries to **activate the correct sheet/view and highlight the annotation** in CATIA
  so you can see exactly where it is. If it's not visible in the current view (scrolled or
  zoomed elsewhere), click **Reframe** to zoom/pan straight to it - this works even for
  Dimensions, which Replace can't write to automatically, so it's a fast way to locate one to
  edit by hand.

## 6. Fix or skip

| Button         | What it does                                                                 |
|----------------|------------------------------------------------------------------------------|
| **Ignore**     | Marks the selected mistake as *Ignored* and removes it from the list (no change to the drawing). |
| **Reframe**    | Zooms/pans the CATIA view to the selected item's location. View-only - never changes the drawing. |
| **Replace**    | Replaces the word in **this annotation** with the **Suggested Word**, then removes it from the list — *after you confirm*. |
| **Add to Dictionary** | Accepts the word as correct company/technical vocabulary — saved to `CompanyDictionary.txt` so it's never flagged again. Every other pending occurrence of it in this scan is cleared and removed from the list too — *after you confirm*. |

You can **edit the Suggested Word** field before replacing if you prefer a different
correction. Replacement uses **whole-word matching**, so correcting *the* never touches
*theory*. There is no drawing-wide "replace every occurrence" — each flagged word is
reviewed and decided on its own, since the same word can be a genuine typo in one
annotation and a valid unit/term in another.

> Dimension text is shown and reported but is **not** auto-replaced (edit those manually in
> CATIA); drawing texts and table cells are replaced normally.

## 7. Re-scan

Click **Re-scan** to reload the company dictionary and run a full new scan — useful after you
add new accepted terms to `CompanyDictionary.txt`. (This button was called "Refresh" in earlier
versions - it does the same thing, renamed because it's a full re-scan, not just a display
refresh.)

## 8. Export a report

Click **Export Report**. Excel opens with a formatted worksheet (Date, Drawing Name, Sheet,
View, Object Type, Original Word, Suggested Word, Original Text, Status). Save it from Excel
wherever you like. This includes **every** mistake found this scan - Pending, Ignored, and
Replaced, with their Status - not just the ones still showing in the on-screen list, so it's a
complete record of the session even after you've worked through it.

---

## What the tool deliberately ignores

To avoid noise, these are **not** flagged:

- Pure numbers and decimals (`12`, `0.5`).
- Threads / sizes / radii with digits (`M8`, `M6`, `R0.5`).
- Dimensions with units (`12mm`), angles (`45°`), diameters (`Ø20`).
- Standards prefixes and codes (`DIN`, `ISO`, `EN`, part numbers containing digits).
- Units (`mm`, `kg`, `MPa`, …) and single letters.
- Any term you add to the **company dictionary**.

## FAQ / known limitations

- **It says everything is spelled correctly.** Word's proofing tools for the configured
  language may be missing, or the language (`LanguageId`) is wrong. See
  [03_References_Setup.md](03_References_Setup.md).
- **A note wasn't checked.** Only text reachable through the CATIA Automation API is read;
  anything the API cannot expose is skipped safely.
- **Replace didn't change a dimension.** That is by design (see above).
- **Microsoft Word never appears.** Correct — it is used invisibly purely as the spell engine
  and is closed automatically.
