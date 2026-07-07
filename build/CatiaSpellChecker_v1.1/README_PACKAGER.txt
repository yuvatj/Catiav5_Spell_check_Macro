==============================================================================
  FOR THE PACKAGER (you) - how to finish and send this v1.1 package
==============================================================================

This folder is 90% ready. Do these 3 steps, then it is ready to share.

------------------------------------------------------------------------------
STEP 1 - apply the v1.1 changes on the test machine, then add the compiled
         project here
------------------------------------------------------------------------------
  Follow the "v1.1 test-system steps" your assistant/session gave you to
  update the existing form and code in CATIA's VBA editor. Once it compiles
  cleanly and you've confirmed it runs, copy "CatiaSpellChecker.catvba" from
  the test machine into this folder. Full details on the file itself are in
  _PUT_CatiaSpellChecker.catvba_HERE.txt. Then delete that reminder file.

------------------------------------------------------------------------------
STEP 2 - final folder contents should be
------------------------------------------------------------------------------
  CatiaSpellChecker_v1.1\
    CatiaSpellChecker.catvba      <- you add this (the whole app, v1.1)
    CompanyDictionary.txt         <- custom dictionary
    TESTING.txt                   <- instructions for the testers (v1.1)
    README_PACKAGER.txt           <- this file (you can leave it or delete it)
    source_backup\                <- source code, kept only as a developer
                                     fallback; testers do not need it. You may
                                     delete this folder before sending if you
                                     want to hand over the .catvba only.

------------------------------------------------------------------------------
STEP 3 - zip it and send
------------------------------------------------------------------------------
  In PowerShell, from inside the "build" folder, run:

    Compress-Archive -Path ".\CatiaSpellChecker_v1.1\*" `
      -DestinationPath ".\CatiaSpellChecker_v1.1.zip" -Force

  Send  CatiaSpellChecker_v1.1.zip  to the testers.
  Tell them to unzip it and follow TESTING.txt.

------------------------------------------------------------------------------
WHAT'S DIFFERENT FROM v1.0
------------------------------------------------------------------------------
  Added:
    - "Add to Dictionary" button/flow (modConfig.AddWordToDictionary,
      modController.AddCurrentToDictionary)
    - "Reframe" button (modNavigation.ReframeOn, modController.ReframeCurrent)
    - A real frozen header row on the results list (lstErrorsHeader)
    - Resolved items now drop out of the results list immediately
      (modController.GetPendingErrors); Export Report still shows everything

  Removed:
    - "Ignore All" and "Replace All" - every flagged word is now decided
      individually (modReplaceEngine.ReplaceAll deleted entirely)
    - The separate Close button (the window's native close box already did
      the same cleanup)
    - Duplicate Sheet/View/Status fields in the detail panel (already shown
      as list columns) and a duplicate app-title Label in the form body
    - A few genuinely dead code paths found in a pre-test cleanup pass
      (modController.Errors property, modWordEngine.IsReady,
      clsAnnotation.LocationDescription, modConfig.MSG_COMPLETED)

  See docs/07_FormDesign.md and docs/04_User_Manual.md in the main project
  for the full v1.1 details.

------------------------------------------------------------------------------
WHAT SHIPS vs WHAT DOES NOT
------------------------------------------------------------------------------
  Shipped in source_backup (the 12 real modules + 2 classes + form):
    modConfig, modUtilities, modErrorHandler, modTokenizer, modWordEngine,
    modDrawingReader, modNavigation, modReplaceEngine, modExcelExport,
    modFormDisplay, modController, modMain,
    clsAnnotation, clsSpellError, frmSpellChecker (code + design spec).

  Deliberately NOT included (they were one-time setup/fix tools, not part of
  the product):
    modFormInstaller, modFormFixer.

  Note: testers using the .catvba never touch source_backup at all. It exists
  only so a developer could rebuild the project from scratch if the .catvba is
  ever lost (rebuild = import these files + build the form per
  source_backup\forms\07_FormDesign.md).
==============================================================================
