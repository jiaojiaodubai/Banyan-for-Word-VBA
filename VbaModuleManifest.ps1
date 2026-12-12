# ============================================================================
# VbaModuleManifest.ps1 - Single source of truth for the shipped module set.
#
# Dot-sourced by the build and release-gate scripts so the expected module list
# is defined once:
#   $BanyanSrcModuleFiles       src/ modules the product is built from
#   $BanyanShippedTestModuleFiles test/ modules that ship inside Banyan.dotm
#   $BanyanDotmModuleFiles      everything Banyan.dotm is expected to contain
#
# Import order matters: class modules first (Dictionary.cls), then the rest in
# dependency order. The compile gate imports this exact order so a missing
# dependency surfaces as a compile error, not as a silent import success.
# ============================================================================

$BanyanSrcModuleFiles = @(
    "src\Dictionary.cls",
    "src\JsonConverter.bas",
    "src\modJson.bas",
    "src\modDict.bas",
    "src\modI10n.bas",
    "src\modDiagnostics.bas",
    "src\modShell.bas",
    "src\modHttp.bas",
    "src\modProgress.bas",
    "src\modField.bas",
    "src\modChapterBreak.bas",
    "src\modPreference.bas",
    "src\modCitation.bas",
    "src\modBibliography.bas",
    "src\modRefresh.bas",
    "src\modConvert.bas",
    "src\modFinalize.bas",
    "src\frmSettings.frm",
    "src\modBusinessLogic.bas",
    "src\modAutomation.bas",
    "src\modRibbonCallbacks.bas",
    "src\modTest.bas"
)

# Test modules that ship with the packaged template (see Import-BanyanDotm.ps1).
# They are imported after the src modules, in this order.
$BanyanShippedTestModuleFiles = @(
    "test\testI10n.bas",
    "test\testJson.bas",
    "test\testDict.bas"
)

$BanyanDotmModuleFiles = @($BanyanSrcModuleFiles) + @($BanyanShippedTestModuleFiles)

# Modules every Word document's VBA project has by default; they are allowed in
# Banyan.dotm in addition to $BanyanDotmModuleFiles but are not checked in.
$BanyanBuiltinDotmModules = @(
    "ThisDocument"
)

# Automatically discovered dev-only VBA test suites (files named test*.bas that
# expose Public Function RunTests()). testField mutates the document, so it is
# excluded from auto-discovery order and always run last.
$BanyanDevTestSuitePattern = "test\test*.bas"
$BanyanDocMutatingTestSuite = "testField"
