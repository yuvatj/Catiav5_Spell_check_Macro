==============================================================================
  FOR THE PACKAGER (you) - how to finish and send this package
==============================================================================

This folder is 90% ready. Do these 3 steps, then it is ready to share.

------------------------------------------------------------------------------
STEP 1 - add the compiled project
------------------------------------------------------------------------------
  Copy "CatiaSpellChecker.catvba" from the working test machine into this
  folder. Full details are in  _PUT_CatiaSpellChecker.catvba_HERE.txt.
  Then delete that reminder file.

------------------------------------------------------------------------------
STEP 2 - final folder contents should be
------------------------------------------------------------------------------
  CatiaSpellChecker_v1.0\
    CatiaSpellChecker.catvba      <- you add this (the whole app)
    CompanyDictionary.txt         <- custom dictionary
    TESTING.txt                   <- instructions for the testers
    README_PACKAGER.txt           <- this file (you can leave it or delete it)
    source_backup\                <- source code, kept only as a developer
                                     fallback; testers do not need it. You may
                                     delete this folder before sending if you
                                     want to hand over the .catvba only.

------------------------------------------------------------------------------
STEP 3 - zip it and send
------------------------------------------------------------------------------
  In PowerShell, from inside the "build" folder, run:

    Compress-Archive -Path ".\CatiaSpellChecker_v1.0\*" `
      -DestinationPath ".\CatiaSpellChecker_v1.0.zip" -Force

  Send  CatiaSpellChecker_v1.0.zip  to the testers.
  Tell them to unzip it and follow TESTING.txt.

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
