# 04 — User Manual

A short guide to using the **CATIA Drawing Spell Checker**.

---

## 1. Before you start

- Open the `CATDrawing` you want to check in **CATIA V5 R24**.
- The tool **never changes your drawing on its own** — it only finds possible spelling
  mistakes and suggests corrections. Changes happen only when you click **Replace** and
  confirm.

## 2. Launch

**Tools → Macro → Macros…**, select **`StartSpellChecker`**, click **Run**.
The window opens and stays on top while you keep working in CATIA.

## 3. The window at a glance

- **Buttons (top):** Scan Drawing, Refresh, Export Report, Close.
- **Current Error panel:** the selected mistake — Current Word, Suggested Word, Object Type,
  Sheet, View, Status, and the full Original Text it came from.
- **Action buttons:** Previous, Next, Ignore, Ignore All, Replace, Replace All.
- **Results list:** every mistake found — Word · Suggestion · Sheet · View · Object Type · Status.
- **Status bar (bottom):** progress and result messages.

## 4. Scan

Click **Scan Drawing**. The status bar shows *Scanning drawing…* then *Checking spelling…*,
and finally e.g. *Completed - 15 error(s) found*. The list fills with the mistakes.

## 5. Review each mistake

- Click a row, or use **Next ▶ / ◀ Previous**, to load a mistake into the Current Error panel.
- The tool tries to **activate the correct sheet/view and highlight the annotation** in CATIA
  so you can see exactly where it is. If an item cannot be highlighted, use the Sheet / View /
  Object Type fields to locate it.

## 6. Fix or skip

| Button         | What it does                                                                 |
|----------------|------------------------------------------------------------------------------|
| **Ignore**     | Marks the selected mistake as *Ignored* (no change to the drawing).          |
| **Ignore All** | Marks every occurrence of that same word as *Ignored*.                       |
| **Replace**    | Replaces the word in **this annotation** with the **Suggested Word** — *after you confirm*. |
| **Replace All**| Replaces that word in **every annotation in the drawing** — *after you confirm*. |

You can **edit the Suggested Word** field before replacing if you prefer a different
correction. Replacement uses **whole-word matching**, so correcting *the* never touches
*theory*.

> Dimension text is shown and reported but is **not** auto-replaced (edit those manually in
> CATIA); drawing texts and table cells are replaced normally.

## 7. Refresh

Click **Refresh** to reload the company dictionary and re-scan — useful after you add new
accepted terms to `CompanyDictionary.txt`.

## 8. Export a report

Click **Export Report**. Excel opens with a formatted worksheet (Date, Drawing Name, Sheet,
View, Object Type, Original Word, Suggested Word, Original Text, Status). Save it from Excel
wherever you like.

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
