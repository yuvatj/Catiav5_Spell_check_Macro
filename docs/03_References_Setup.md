# 03 — COM Reference Settings

The application is written for **late binding** (`CreateObject`), so it runs with **no COM
references added** beyond what CATIA VBA provides by default. This is deliberate: it makes the
macro portable across machines and Office builds without per-PC reference fixing.

---

## What is used, and how it is bound

| Purpose            | Library (Office 2016)                          | Binding in this project | Created by            |
|--------------------|------------------------------------------------|-------------------------|-----------------------|
| CATIA Automation   | *Host object* — the global `CATIA` is provided inside CATIA VBA | host (implicit)         | used directly         |
| Word spell engine  | `Microsoft Word 16.0 Object Library`           | **late** (`CreateObject("Word.Application")`) | `modWordEngine`       |
| Excel export       | `Microsoft Excel 16.0 Object Library`          | **late** (`CreateObject("Excel.Application")`) | `modExcelExport`      |
| Dictionary cache   | `Microsoft Scripting Runtime` (`scrrun.dll`)   | **late** (`CreateObject("Scripting.Dictionary")`) | `modConfig`, `modWordEngine`, `modController` |

Because everything above is late-bound, **Word/Excel/Scripting enum constants are redefined
locally** in the code (e.g. `WD_DO_NOT_SAVE`, `XL_CONTINUOUS`, `COMPARE_TEXT`) instead of
relying on a referenced type library.

---

## CATIA reference settings

- No action needed. Inside a CATIA VBA project the `CATIA` application object is available
  globally, and the Drawing interfaces (`DrawingDocument`, `DrawingSheet`, `DrawingView`,
  `DrawingText`, `DrawingTable`, `DrawingDimension`) are reached through it via late binding.
- Ensure the macro runs **inside CATIA** (Tools → Macro), not from a standalone host — the
  global `CATIA` object only exists in the CATIA VBA environment.

## Word reference settings

- None required (late bound).
- The machine must have **Microsoft Word 2016** installed with the **proofing tools for the
  language** set in `modConfig.LanguageId` (e.g. `1033` English US, `1031` German).

## Excel reference settings

- None required (late bound).
- The machine must have **Microsoft Excel 2016** installed for the **Export Report** feature.
  (Scanning works without Excel; only export needs it.)

---

## Optional: early binding for development

If you want IntelliSense and compile-time checking while editing the code, you may temporarily
add references via **Tools → References…** in the VBA editor:

- ☑ `Microsoft Word 16.0 Object Library`
- ☑ `Microsoft Excel 16.0 Object Library`
- ☑ `Microsoft Scripting Runtime`

**Trade-off:** early binding ties the project to specific library versions and can break on
machines with a different Office build. **For distribution, leave the project late-bound**
(remove these references again) so it stays portable. The current code works **unchanged**
either way because it does not depend on the referenced type libraries' named constants.
