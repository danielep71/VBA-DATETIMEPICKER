<#
.SYNOPSIS
Build the add-in package of the checked-out commit with its Ribbon (or, with
-Demo, the demo workbook, or, with -Starter, the starter workbook), reopen it in
Excel to check it, and write an evidence folder that names the commit, the
package hash and the host.

.DESCRIPTION
For the commit checked out in this repository:
1. reads the full SHA and refuses a working tree with changes to tracked files,
   unless -AllowDirty is given (the evidence then says it is not
   release-grade);
2. creates the evidence folder outside the checkout and starts session.log;
3. finds Python 3.11 or later and runs .github/scripts/check-ribbon-resources.py
   on src/ribbon, so a missing Ribbon part or image stops the build
   (RELEASING.md section 7, step 5);
4. records Windows, Excel version and build, Office bitness, the macro setting
   and "Trust access to the VBA project object model", as found. It never
   changes any of them;
5. starts a visible Excel instance of its own, adds a new workbook and imports
   the components of one configuration of tools\vba-projects.json
   (packaged-hosts by default, which includes the regression harness, step 7;
   starter with -Starter, which is production source alone) in their listed
   order. Each component must keep its repository name;
6. writes the configuration's tracked ThisWorkbook code (document_modules in
   tools\vba-projects.json, src\addin\ThisWorkbook.cls, or
   src\starter\ThisWorkbook.cls with -Starter) into the workbook's own
   ThisWorkbook module. A document module cannot be imported as a
   component, so its code is copied in, and the file's SHA-256 is recorded;
7. compiles the project with Debug > Compile VBAProject and saves it as an
   .xlam add-in in the evidence folder. With -Demo it first builds the demo
   workbook's content with demo\M_DP_DEMO.bas DP_Demo_PrepareReleaseWorkbook
   (the demo sheet, very hidden, and a Start sheet in front), removes the new
   workbook's empty default sheets, and saves an .xlsm instead (#222). With
   -Starter it writes a short note and the documentation links on one sheet,
   "Start here", removes the other empty default sheets, and saves an .xlsm
   (#338);
8. injects src/ribbon/ into the package's customUI/ folder with
   tools\build_ribbon_package.py, which also adds the root relationship and
   verifies the result, then removes the save folder, author, sensitivity
   label, document-library and printer metadata that Excel recorded, with
   tools\sanitize_package.py (#221), and stamps the build's commit, version
   and UTC time as custom document properties with tools\stamp_package.py
   (#16). A configuration without a Ribbon, such as starter, gets no customUI/
   folder;
9. records the package's size and SHA-256, and runs
   tools\inspect_vba_package.py on it (advisory; its verdict is recorded but
   does not decide the build);
10. opens the package in a fresh Excel instance, with
    Application.AutomationSecurity set to Low for that instance only so that
    its macros run without a Security Notice (not saved; the Trust Center is
    unchanged), and checks it without asking anything (#257):
    - every Ribbon callback named in the package's customUI/customUI.xml is a
      public procedure of the package's VBA project;
    - the package's macros run: DP_Show, the procedure behind Show Picker,
      runs;
    - DP_Show loads the picker form and DP_Close unloads it, as
      M_FormBridge_GetLoadedForm reports (it never loads the form itself);
    - with -Demo: the workbook opened on its Start sheet, the demo sheet can
      be shown by name, and its Fill Table Column button runs a public
      procedure of this package;
    - with -Starter: no Ribbon callback is checked; opening the workbook alone
      started the picker, the workbook opened on its only sheet, and closing
      the workbook left nothing behind in the same Excel instance: no entry in
      the list of running copies, no right-click entry and no grid icon in the
      workbook that stays open. Whether the keyboard shortcut is free again
      cannot be read by automation (#338).
    Whether Excel renders the Ribbon icons cannot be read by automation:
    check-ribbon-resources.py (step 3) and the injection verifier (step 8)
    check the image parts and relationships, and the evidence says the
    rendering was not observed. -RibbonCheck adds the operator questions:
    the Show Picker icon, the menu icons (Insert Today, Insert Now, Reset,
    Demo), whether Show Picker opens the picker, whether Insert Today and
    Insert Now write and, with -Demo, whether the workbook opens on its Start
    sheet and whether Demo shows the demo sheet with a working Fill Table
    Column button. It cannot be combined with -Starter, which has no Ribbon.
    The check closes without saving and verifies that the package hash has not
    changed. Each Excel instance is closed with
    tools\ExcelCleanup.psm1: every close step is tried even when an earlier
    one fails, and each failure is recorded;
11. writes summary.json and build.txt, and opens the folder (not with
    -NoOpen).

Nothing reads the console unless -RibbonCheck is given. If Debug > Compile
VBAProject is still enabled after ten seconds, the build fails with that
reason instead of asking.

The exit code is 0 only when every step passed, every automated package check
passed, every answer was yes (when -RibbonCheck asked), the package hash was
unchanged after reopening, Excel accepted every close request, and the working
tree was clean. Everything else exits 1, and the evidence says why.

This automates the package build and the Ribbon check of RELEASING.md
section 7, for the add-in and, with -Demo, for the demo workbook. It does not
run the regression pack on the package: tools\Certify-Excel.cmd -Package does.
The starter workbook carries no regression pack, so the checks of step 10 are
its only package evidence; the same source runs the pack in the other packages.

.REQUIREMENTS
- Windows with desktop Excel, Git and Python 3.11 or later on the PATH
  (python, or the py launcher).
- "Trust access to the VBA project object model" already on (Excel > File >
  Options > Trust Center > Trust Center Settings > Macro Settings). The import
  needs it; this script never turns it on.
- Close other Excel work first.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-Addin.ps1

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-Addin.ps1 -PackageName DATETIMEPICKER.v1.2.3.xlam

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-Addin.ps1 -Demo -PackageName DATETIMEPICKER-demo-v1.2.3.xlsm

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-Addin.ps1 -Starter -PackageName DATETIMEPICKER-starter-v1.4.0.xlsm

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-Addin.ps1 -RibbonCheck
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$BundleDir,
    [Parameter(Mandatory = $false)]
    [string]$Configuration,
    [Parameter(Mandatory = $false)]
    [string]$PackageName,
    [Parameter(Mandatory = $false)]
    [string]$Operator = "Repository owner, local Windows workstation",
    [Parameter(Mandatory = $false)]
    [string]$RepoRoot,
    [switch]$Demo,
    [switch]$Starter,
    [switch]$AllowDirty,
    [switch]$NoOpen,
    [switch]$RibbonCheck
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
Import-Module (Join-Path $PSScriptRoot "ExcelCleanup.psm1") -Force

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
}
$RepoRoot = (Resolve-Path -LiteralPath $RepoRoot).Path
if ($Demo -and $Starter) {
    throw "-Demo and -Starter build different packages; run the script once for each."
}
if ($RibbonCheck -and $Starter) {
    throw "-RibbonCheck asks about the Ribbon, and the starter workbook has none."
}
if ([string]::IsNullOrWhiteSpace($Configuration)) {
    $Configuration = $(if ($Starter) { "starter" } else { "packaged-hosts" })
}

$compileControlId = 578
$xlOpenXMLAddIn = 55
$xlOpenXMLWorkbookMacroEnabled = 52
$xlSheetVeryHidden = 2
$xlLeft = -4131
$xlYearCode = 19
$xlMonthCode = 20
$xlDayCode = 21
$msoAutomationSecurityLow = 1
$demoSheetName = "DATE PICKER DEMO"
$startSheetName = "Start"
$fillButtonName = "Btn_FillTableColumn"
$starterSheetName = "Start here"
$contextMenuTag = "VBA_DATETIMEPICKER"
$projectUrl = "https://github.com/danielep71/VBA-DATETIMEPICKER"
$pickerFormName = "UF_DatePicker"
$kind = $(if ($Demo) { "demo" } elseif ($Starter) { "starter" } else { "addin" })
$kindTitle = $(if ($Demo) { "Demo workbook" } elseif ($Starter) { "Starter workbook" } else { "Add-in" })
$extension = $(if ($Demo -or $Starter) { ".xlsm" } else { ".xlam" })
$vbextStdModule = 1
$vbextDocument = 100
$compileWaitSeconds = 10
# The automated checks of the reopened package, in the order they run.
$expectedChecks = @("ribbon_callbacks", "macros_run", "picker_opens", "picker_closes")
if ($Demo) {
    $expectedChecks += @("opens_on_start", "demo_sheet_shown", "fill_button_macro")
}
if ($Starter) {
    $expectedChecks = @("starts_on_open", "opens_on_start", "macros_run", "picker_opens", "picker_closes", "stops_on_close")
}
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$script:sessionLog = $null
$script:cleanupFailures = New-Object System.Collections.Generic.List[string]
$windows1252 = [System.Text.Encoding]::GetEncoding(1252)

function Get-Timestamp {
    return (Get-Date).ToString("yyyy-MM-ddTHH:mm:sszzz")
}

function Write-Session {
    param([string]$Text)
    $line = "{0}  {1}" -f (Get-Date).ToString("HH:mm:ss"), $Text
    Write-Host $line
    if ($null -ne $script:sessionLog) {
        [System.IO.File]::AppendAllText($script:sessionLog, $line + "`r`n", $script:utf8NoBom)
    }
}

function Get-RegistryValue {
    param([string]$Path, [string]$Name)
    $item = Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction SilentlyContinue
    if ($null -eq $item) {
        return $null
    }
    return $item.$Name
}

function Get-SecurityValue {
    # A value set by group policy takes precedence over the user's own setting.
    param([string]$OfficeVersion, [string]$Name)
    foreach ($root in @("HKCU:\Software\Policies\Microsoft\Office", "HKCU:\Software\Microsoft\Office")) {
        $value = Get-RegistryValue -Path "$root\$OfficeVersion\Excel\Security" -Name $Name
        if ($null -ne $value) {
            return $value
        }
    }
    return $null
}

function Get-MacroPolicy {
    param([string]$OfficeVersion)
    switch (Get-SecurityValue -OfficeVersion $OfficeVersion -Name "VBAWarnings") {
        1 { return "Enable VBA macros" }
        2 { return "Disable VBA macros with notification" }
        3 { return "Disable VBA macros except digitally signed macros" }
        4 { return "Disable VBA macros without notification" }
        default { return "Disable VBA macros with notification (default; no setting found)" }
    }
}

function Get-VbaProjectAccess {
    param([string]$OfficeVersion)
    if ((Get-SecurityValue -OfficeVersion $OfficeVersion -Name "AccessVBOM") -eq 1) {
        return "On"
    }
    return "Off"
}

function Invoke-Native {
    # Runs a program and returns its exit code and output lines. Output on
    # stderr must not stop the script, so errors are not escalated here.
    # Python writes UTF-8 and the output is read as UTF-8, so a character
    # outside the console code page neither stops Python nor garbles the log.
    param([string]$Program, [string[]]$Arguments)
    $previous = $ErrorActionPreference
    $previousUtf8 = $env:PYTHONUTF8
    $previousEncoding = $null
    try {
        $previousEncoding = [Console]::OutputEncoding
        [Console]::OutputEncoding = $script:utf8NoBom
    }
    catch {
    }
    $ErrorActionPreference = "Continue"
    $env:PYTHONUTF8 = "1"
    try {
        $output = @(& $Program @Arguments 2>&1 | ForEach-Object { [string]$_ })
        $code = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previous
        $env:PYTHONUTF8 = $previousUtf8
        if ($null -ne $previousEncoding) {
            try {
                [Console]::OutputEncoding = $previousEncoding
            }
            catch {
            }
        }
    }
    return [pscustomobject]@{ Code = $code; Output = $output }
}

function Find-Python {
    # The python command, or the py launcher, at version 3.11 or later.
    foreach ($candidate in @(
            [pscustomobject]@{ Program = "python"; Prefix = @() },
            [pscustomobject]@{ Program = "py"; Prefix = @("-3") })) {
        if ($null -eq (Get-Command $candidate.Program -ErrorAction SilentlyContinue)) {
            continue
        }
        $probe = Invoke-Native -Program $candidate.Program -Arguments ($candidate.Prefix + @("--version"))
        $text = ($probe.Output -join " ")
        if ($probe.Code -eq 0 -and $text -match 'Python 3\.(\d+)\.' -and [int]$Matches[1] -ge 11) {
            return [pscustomobject]@{ Program = $candidate.Program; Prefix = $candidate.Prefix; Version = $text.Trim() }
        }
    }
    return $null
}

function Invoke-Python {
    param([object]$Python, [string[]]$Arguments)
    return Invoke-Native -Program $Python.Program -Arguments ($Python.Prefix + $Arguments)
}

function Read-YesNo {
    param([string]$Question)
    while ($true) {
        $answer = Read-Host "$Question (Y/N)"
        if ($answer -match '^\s*[yY]') {
            return $true
        }
        if ($answer -match '^\s*[nN]') {
            return $false
        }
    }
}

function Get-RibbonCallbacks {
    # The callback names of the package's own customUI part, as injected:
    # every attribute named on..., get... or loadImage.
    param([string]$Package)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $text = $null
    $archive = [System.IO.Compression.ZipFile]::OpenRead($Package)
    try {
        $entry = $archive.GetEntry("customUI/customUI.xml")
        if ($null -eq $entry) {
            throw "The package has no customUI/customUI.xml part."
        }
        $reader = New-Object System.IO.StreamReader($entry.Open())
        try {
            $text = $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $archive.Dispose()
    }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $document = New-Object System.Xml.XmlDocument
    $xmlReader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($text)), $settings)
    try {
        $document.Load($xmlReader)
    }
    finally {
        $xmlReader.Dispose()
    }
    $callbacks = @()
    foreach ($attribute in $document.SelectNodes("//@*")) {
        $name = [string]$attribute.LocalName
        if ($name.StartsWith("on") -or $name.StartsWith("get") -or $name -eq "loadImage") {
            $callbacks += [string]$attribute.Value
        }
    }
    return @($callbacks | Sort-Object -Unique)
}

function Get-PublicProcedures {
    # The Sub and Function names of the workbook's standard modules that other
    # code can run: Public ones, and those without a visibility keyword.
    param([object]$Workbook)
    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($component in $Workbook.VBProject.VBComponents) {
        if ([int]$component.Type -ne $script:vbextStdModule) {
            continue
        }
        $module = $component.CodeModule
        if ($module.CountOfLines -eq 0) {
            continue
        }
        $code = [string]$module.Lines(1, $module.CountOfLines)
        foreach ($match in [regex]::Matches($code, '(?im)^[ \t]*(?:Public[ \t]+)?(?:Static[ \t]+)?(?:Sub|Function)[ \t]+(\w+)')) {
            [void]$names.Add($match.Groups[1].Value)
        }
    }
    return , $names
}

function Get-MacroTarget {
    # Splits Shape.OnAction text ('Book.xlsm'!Module.Macro, Book.xlsm!Macro or
    # Macro) into the workbook it names, if any, and the procedure name.
    param([string]$OnAction)
    $book = ""
    $macro = $OnAction.Trim()
    $bang = $macro.LastIndexOf("!")
    if ($bang -ge 0) {
        $book = $macro.Substring(0, $bang)
        $macro = $macro.Substring($bang + 1)
        if ($book.Length -ge 2 -and $book.StartsWith("'") -and $book.EndsWith("'")) {
            $book = $book.Substring(1, $book.Length - 2).Replace("''", "'")
        }
    }
    $dot = $macro.LastIndexOf(".")
    if ($dot -ge 0) {
        $macro = $macro.Substring($dot + 1)
    }
    return [pscustomobject]@{ Workbook = $book; Macro = $macro }
}

function Get-PickerState {
    # M_FormBridge_GetLoadedForm returns the loaded picker form or Nothing,
    # and never loads the form itself. Workbook_Open asks for a hidden preload
    # (DP_Preload), which may or may not have run in an instance driven by
    # automation, so being loaded does not prove that DP_Show displayed it:
    # the form's Visible property tells the two apart. PowerShell's COM
    # adapter has no type information for a VBA UserForm reached through
    # Excel, so reading Visible through it returns $null; the property is
    # read through IDispatch instead (#335). Returns "unloaded", "hidden",
    # "visible", or "unreadable" when Visible cannot be read as a Boolean.
    # The reference is dropped here and released when Close-ExcelInstance
    # closes the instance.
    param([object]$Excel, [string]$Qualified)
    $form = $Excel.Run($Qualified + "M_FormBridge_GetLoadedForm", $script:pickerFormName)
    if ($null -eq $form) {
        return "unloaded"
    }
    try {
        $getProperty = [System.Reflection.BindingFlags]::GetProperty
        $visible = [System.__ComObject].InvokeMember("Visible", $getProperty, $null, $form, $null)
    }
    catch {
        $visible = $null
    }
    $form = $null
    if ($visible -isnot [bool]) {
        return "unreadable"
    }
    return $(if ($visible) { "visible" } else { "hidden" })
}

function Write-StarterSheet {
    # The one sheet of the starter workbook (-Starter): a short note, a date
    # cell to try the picker on, and the documentation links. It is written
    # here because the package carries no code that is not production source.
    param([object]$Sheet, [string]$Caption)
    $Sheet.Name = $script:starterSheetName
    $Sheet.Columns.Item(1).ColumnWidth = 3
    $Sheet.Columns.Item(2).ColumnWidth = 18
    $lines = @(
        @(2, "Date / Time Picker - starter workbook"),
        @(3, $Caption),
        @(5, "Try it"),
        @(6, "Select the yellow cell: the calendar icon appears beside it. A right-click on a cell or Ctrl+Shift+D also opens the picker."),
        @(9, "Build your application here"),
        @(10, "The picker is already part of this workbook and starts with it. There is nothing to install or to import."),
        @(11, "Add your own sheets and your own code. Delete this sheet when you no longer need it: the picker does not use it."),
        @(12, "The code that starts and stops the picker is in the ThisWorkbook module (Alt+F11)."),
        @(13, "This workbook can be open together with the picker add-in or with other workbooks that contain the picker, from v1.4.0 on."),
        @(15, "If nothing happens"),
        @(16, "Macros are blocked. Close the workbook, allow macros for this file as your organization's policy permits, and open it again."),
        @(18, "Documentation"))
    foreach ($line in $lines) {
        $Sheet.Cells.Item($line[0], 2).Value2 = [string]$line[1]
    }
    foreach ($row in @(2, 5, 9, 15, 18)) {
        $Sheet.Cells.Item($row, 2).Font.Bold = $true
    }
    $Sheet.Cells.Item(2, 2).Font.Size = 16
    # The letters of a date format depend on the regional settings (Italian uses
    # a and g for year and day), and "yyyy-mm-dd" is not understood everywhere.
    # Excel is asked for its letters, and the format is tried on a known date
    # before the cell is left empty. The file stores a language-neutral format.
    $dateCell = $Sheet.Cells.Item(7, 2)
    $letters = @($script:xlYearCode, $script:xlMonthCode, $script:xlDayCode |
        ForEach-Object { [string]$Sheet.Application.International($_) })
    $dateFormat = ($letters[0] * 4) + "-" + ($letters[1] * 2) + "-" + ($letters[2] * 2)
    $dateCell.NumberFormatLocal = $dateFormat
    $dateCell.Value2 = 46023
    if ([string]$dateCell.Text -ne "2026-01-01") {
        throw "The date cell of '$($script:starterSheetName)' shows '$($dateCell.Text)' for 2026-01-01 with the format '$dateFormat'"
    }
    [void]$dateCell.ClearContents()
    $dateCell.HorizontalAlignment = $script:xlLeft
    $dateCell.Interior.Color = 0xCCF2FF
    $links = @(
        @(19, "User manual", "/blob/main/docs/USER_MANUAL.md"),
        @(20, "VBA reference and integration guide", "/blob/main/README.md"),
        @(21, "Changelog", "/blob/main/CHANGELOG.md"),
        @(22, "Releases and downloads", "/releases"))
    foreach ($link in $links) {
        $url = $script:projectUrl + $link[2]
        [void]$Sheet.Hyperlinks.Add($Sheet.Cells.Item($link[0], 2), $url, "", $url, $link[1])
    }
}

function Set-PackageCheck {
    param([string]$Name, [bool]$Passed, [string]$Detail)
    $status = $(if ($Passed) { "PASS" } else { "FAIL" })
    $script:summary.package_checks.checks[$Name] = [ordered]@{ status = $status; detail = $Detail }
    Write-Session ("Package check {0}: {1} - {2}" -f $Name, $status, $Detail)
}

function Set-FirstMissingCheck {
    # Records a failure against the first of the named checks that has no
    # result yet: the step that stopped.
    param([string[]]$Names, [string]$Detail)
    foreach ($name in $Names) {
        if (-not $script:summary.package_checks.checks.Contains($name)) {
            Set-PackageCheck $name $false $Detail
            return
        }
    }
}

function Close-Excel {
    # Every step is tried and every failure kept for the verdict: Excel may
    # still be running, or still hold the package open.
    param([object]$Excel, [object[]]$Workbooks, [string]$Label)
    $logCleanup = { param([string]$Text) Write-Session $Text }
    foreach ($failure in @(Close-ExcelInstance -Excel $Excel -Workbooks $Workbooks -Label $Label -Log $logCleanup)) {
        $script:cleanupFailures.Add($failure)
    }
}

# ----------------------------------------------------------------------------
# Candidate, configuration and evidence folder
# ----------------------------------------------------------------------------
$sha = (& git -C $RepoRoot rev-parse HEAD).Trim()
if ($LASTEXITCODE -ne 0 -or $sha -notmatch '^[0-9a-f]{40}$') {
    throw "Cannot read the checked-out commit of $RepoRoot. Is Git on the PATH?"
}
$branch = (& git -C $RepoRoot rev-parse --abbrev-ref HEAD).Trim()
$changes = & git -C $RepoRoot status --porcelain --untracked-files=no
if ($LASTEXITCODE -ne 0) {
    throw "git status failed in $RepoRoot."
}
$dirty = -not [string]::IsNullOrWhiteSpace(($changes | Out-String))
if ($dirty -and -not $AllowDirty) {
    throw ("The working tree has changes to tracked files. Run on a clean checkout " +
           "(git status shows none), or pass -AllowDirty to try the tool without release-grade evidence.")
}

$manifestPath = Join-Path $RepoRoot "tools\vba-projects.json"
$manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
$configurationNode = $manifest.configurations.PSObject.Properties | Where-Object { $_.Name -eq $Configuration }
if ($null -eq $configurationNode) {
    throw "tools\vba-projects.json has no configuration named '$Configuration'."
}
$components = @()
foreach ($path in @($configurationNode.Value.modules)) {
    $components += [pscustomobject]@{
        path   = [string]$path
        module = [System.IO.Path]::GetFileNameWithoutExtension([string]$path)
        file   = Join-Path $RepoRoot (([string]$path) -replace '/', '\')
    }
}
if ($components.Count -eq 0) {
    throw "Configuration '$Configuration' lists no modules."
}
foreach ($component in $components) {
    if (-not (Test-Path -LiteralPath $component.file)) {
        throw "Configured component is missing from the checkout: $($component.path)"
    }
}
$ribbonRoot = Join-Path $RepoRoot "src\ribbon"
# A configuration that names no Ribbon part is built without a Ribbon.
$hasRibbon = ($null -ne ($configurationNode.Value.PSObject.Properties | Where-Object { $_.Name -eq "ribbon" }))
if (-not $hasRibbon) {
    $expectedChecks = @($expectedChecks | Where-Object { $_ -ne "ribbon_callbacks" })
}

# The package's ThisWorkbook code is tracked as an exported document module and
# listed under document_modules; it is copied into the workbook, not imported.
$documentModules = @()
$documentNode = $configurationNode.Value.PSObject.Properties | Where-Object { $_.Name -eq "document_modules" }
if ($null -ne $documentNode) {
    $documentModules = @($documentNode.Value)
}
$workbookSources = @($documentModules | Where-Object { [System.IO.Path]::GetFileNameWithoutExtension([string]$_) -eq "ThisWorkbook" })
if ($workbookSources.Count -ne 1) {
    throw "Configuration '$Configuration' must list exactly one ThisWorkbook file under document_modules."
}
$workbookSource = [string]$workbookSources[0]
$workbookSourceFile = Join-Path $RepoRoot ($workbookSource -replace '/', '\')
if (-not (Test-Path -LiteralPath $workbookSourceFile)) {
    throw "The ThisWorkbook source is missing from the checkout: $workbookSource"
}
# Everything after the export header (VERSION, BEGIN...END and Attribute lines)
# is the module's code.
$workbookLines = [System.IO.File]::ReadAllLines($workbookSourceFile, $windows1252)
$first = 0
while ($first -lt $workbookLines.Count -and
    $workbookLines[$first] -match '^(VERSION \d|BEGIN\s*$|END\s*$|\s+MultiUse\s*=|Attribute VB_)') {
    $first++
}
$workbookCode = ""
if ($first -lt $workbookLines.Count) {
    $workbookCode = ($workbookLines[$first..($workbookLines.Count - 1)] -join "`r`n")
}
if ($workbookCode -notmatch '(?m)^\s*Private Sub Workbook_Open\(\)') {
    throw "$workbookSource has no Workbook_Open procedure after its export header."
}
$workbookSourceHash = (Get-FileHash -Algorithm SHA256 -LiteralPath $workbookSourceFile).Hash.ToLowerInvariant()

if ([string]::IsNullOrWhiteSpace($PackageName)) {
    $PackageName = $(if ($Demo -or $Starter) { "DATETIMEPICKER-$kind-build-" } else { "DATETIMEPICKER-build-" }) + $sha.Substring(0, 12) + $extension
}
if ($PackageName -notmatch ('^[A-Za-z0-9._-]+' + [regex]::Escape($extension) + '$')) {
    throw "-PackageName must be a plain file name ending in ${extension}: $PackageName"
}
$version = (Get-Content -LiteralPath (Join-Path $RepoRoot "VERSION") -Raw).Trim()

$stamp = (Get-Date).ToString("yyyyMMdd-HHmmss")
if ([string]::IsNullOrWhiteSpace($BundleDir)) {
    $BundleDir = Join-Path (Split-Path -Parent $RepoRoot) ("DATETIMEPICKER-" + $kind + "-" + $sha.Substring(0, 12) + "-" + $stamp)
}
if (Test-Path -LiteralPath $BundleDir) {
    if (@(Get-ChildItem -LiteralPath $BundleDir -Force).Count -gt 0) {
        throw "The evidence folder is not empty: $BundleDir. Evidence is never overwritten."
    }
}
else {
    New-Item -ItemType Directory -Path $BundleDir | Out-Null
}
$BundleDir = (Resolve-Path -LiteralPath $BundleDir).Path
if ($BundleDir.StartsWith($RepoRoot + [System.IO.Path]::DirectorySeparatorChar, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "The evidence folder must be outside the checkout: $BundleDir"
}
$script:sessionLog = Join-Path $BundleDir "session.log"
$packagePath = Join-Path $BundleDir $PackageName
$startedAt = Get-Timestamp
Write-Session "$kindTitle build of $sha ($branch)"
Write-Session "Checkout $RepoRoot; evidence $BundleDir; configuration $Configuration; package $PackageName"
if ($dirty) {
    Write-Session "The working tree has changes (-AllowDirty): this build is not release-grade"
}

# ----------------------------------------------------------------------------
# Environment, as found
# ----------------------------------------------------------------------------
$osInfo = Get-CimInstance -ClassName Win32_OperatingSystem
$osName = ($osInfo.Caption -replace '^Microsoft\s+', '').Trim()
$osText = "{0} (version {1}, build {2})" -f $osName, $osInfo.Version, $osInfo.BuildNumber
$clickToRun = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
$platform = Get-RegistryValue -Path $clickToRun -Name "Platform"
$officeBitness = switch ($platform) {
    "x64" { "64-bit" }
    "x86" { "32-bit" }
    default { "unknown" }
}
$versionToReport = Get-RegistryValue -Path $clickToRun -Name "VersionToReport"
Write-Session "Windows: $osText"

$summary = [ordered]@{
    tool               = "tools/Build-Addin.ps1"
    kind               = $kind
    operator           = $Operator
    candidate_sha      = $sha
    branch             = $branch
    working_tree_clean = (-not $dirty)
    configuration      = $Configuration
    started_at         = $startedAt
    finished_at        = $null
    host               = [ordered]@{
        os                 = $osText
        excel_version      = "unknown"
        excel_build        = "unknown"
        office_bitness     = $officeBitness
        macro_policy       = "unknown"
        vba_project_access = "unknown"
        python             = "unknown"
        package_macros     = $null
    }
    ribbon_source      = [ordered]@{ status = "NOT_RUN"; output = @() }
    import             = [ordered]@{ status = "NOT_RUN"; components = @() }
    lifecycle_hooks    = [ordered]@{ status = "NOT_RUN"; module = $null; source = $workbookSource; source_sha256 = $workbookSourceHash }
    compile            = [ordered]@{ status = "NOT_RUN"; detail = "Not run" }
    demo_content       = [ordered]@{ status = $(if ($Demo) { "NOT_RUN" } else { "NOT_APPLICABLE" }); result = $null; caption = $null; removed = @(); sheets = @() }
    starter_content    = [ordered]@{ status = $(if ($Starter) { "NOT_RUN" } else { "NOT_APPLICABLE" }); caption = $null; removed = @(); sheets = @() }
    save               = [ordered]@{ status = "NOT_RUN" }
    ribbon_injection   = [ordered]@{ status = $(if ($hasRibbon) { "NOT_RUN" } else { "NOT_APPLICABLE" }); output = @() }
    metadata           = [ordered]@{ status = "NOT_RUN"; output = @() }
    stamp              = [ordered]@{ status = "NOT_RUN"; output = @() }
    package            = [ordered]@{ file = $PackageName; bytes = $null; sha256 = $null; sha256_after_reopen = $null }
    package_inspection = [ordered]@{ status = "NOT_RUN"; exit_code = $null }
    package_checks     = [ordered]@{
        status         = "NOT_RUN"
        icon_rendering = $(if (-not $hasRibbon) { "Not applicable: this package has no Ribbon" } elseif ($RibbonCheck) { "Asked of the operator (-RibbonCheck); see ribbon_check" } else {
                "Not observed. check-ribbon-resources.py and the injection verifier check the image parts and " +
                "relationships; -RibbonCheck asks the operator to look at the icons" })
        checks         = [ordered]@{}
    }
    ribbon_check       = [ordered]@{
        status            = $(if ($RibbonCheck) { "NOT_RUN" } else { "NOT_ASKED" })
        show_picker_icon  = $null
        menu_icons        = $null
        show_picker_opens = $null
        insert_writes     = $null
        opens_on_start    = $null
        demo_sheet_works  = $null
    }
    cleanup            = [ordered]@{ status = "NOT_RUN"; failures = @() }
    result             = "FAIL"
    reasons            = @()
}

$python = $null
$excel = $null
$workbook = $null
try {
    # ------------------------------------------------------------------------
    # Python and the Ribbon source
    # ------------------------------------------------------------------------
    $python = Find-Python
    if ($null -eq $python) {
        throw "Python 3.11 or later was not found (python or py -3). Install it and run again."
    }
    $summary.host.python = $python.Version
    Write-Session "Python: $($python.Version)"
    $checker = Join-Path $RepoRoot ".github\scripts\check-ribbon-resources.py"
    $check = Invoke-Python -Python $python -Arguments @($checker, "--root", $ribbonRoot)
    $summary.ribbon_source = [ordered]@{ status = $(if ($check.Code -eq 0) { "PASS" } else { "FAIL" }); output = $check.Output }
    foreach ($line in $check.Output) {
        Write-Session "  $line"
    }
    if ($check.Code -ne 0) {
        throw "The Ribbon source is incomplete; see check-ribbon-resources.py above."
    }

    # ------------------------------------------------------------------------
    # Excel and its security settings, read and never changed
    # ------------------------------------------------------------------------
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    $officeVersion = [string]$excel.Version
    $summary.host.excel_version = $officeVersion
    if ($null -ne $versionToReport) {
        $summary.host.excel_build = "Version $versionToReport (build $($excel.Build))"
    }
    else {
        $summary.host.excel_build = "Version $officeVersion (build $($excel.Build))"
    }
    $summary.host.macro_policy = Get-MacroPolicy -OfficeVersion $officeVersion
    $summary.host.vba_project_access = Get-VbaProjectAccess -OfficeVersion $officeVersion
    Write-Session "Excel: $($summary.host.excel_build), $officeBitness"
    Write-Session "Macro setting: $($summary.host.macro_policy); VBA project access: $($summary.host.vba_project_access)"
    if ($summary.host.vba_project_access -ne "On") {
        throw ("'Trust access to the VBA project object model' is off. The import needs it: " +
               "in Excel choose File > Options > Trust Center > Trust Center Settings > Macro Settings " +
               "and tick it, if your policy allows. This script never changes it.")
    }

    # ------------------------------------------------------------------------
    # Import the exact source into a new workbook
    # ------------------------------------------------------------------------
    $workbook = $excel.Workbooks.Add()
    $project = $workbook.VBProject
    $imported = @()
    foreach ($component in $components) {
        $added = $project.VBComponents.Import($component.file)
        $name = [string]$added.Name
        if ($name -ne $component.module) {
            $summary.import = [ordered]@{ status = "FAIL"; components = $imported }
            throw "The component $($component.path) was imported as $name, not $($component.module)."
        }
        $imported += $component.path
        Write-Session "Imported $($component.path) as $name"
    }
    $summary.import = [ordered]@{ status = "PASS"; components = $imported }

    # ------------------------------------------------------------------------
    # Lifecycle hooks in ThisWorkbook
    # ------------------------------------------------------------------------
    # The workbook's document module has a localized name in some Excel
    # languages, and a workbook created by code can report an empty CodeName.
    # Only the workbook's own document module exposes an IsAddin property, so
    # that identifies it; the CodeName is the fallback.
    $documents = @()
    foreach ($candidate in $project.VBComponents) {
        if ([int]$candidate.Type -eq $vbextDocument) {
            $documents += $candidate
        }
    }
    $thisWorkbook = @()
    foreach ($document in $documents) {
        try {
            $null = $document.Properties.Item("IsAddin")
            $thisWorkbook += $document
        }
        catch {
        }
    }
    if ($thisWorkbook.Count -ne 1) {
        $workbookCodeName = [string]$workbook.CodeName
        $thisWorkbook = @($documents | Where-Object {
                -not [string]::IsNullOrEmpty($workbookCodeName) -and [string]$_.Name -eq $workbookCodeName })
    }
    if ($thisWorkbook.Count -ne 1) {
        $summary.lifecycle_hooks.status = "FAIL"
        throw "The workbook's ThisWorkbook module could not be identified."
    }
    $codeModule = $thisWorkbook[0].CodeModule
    if ($codeModule.CountOfLines -gt 0) {
        $codeModule.DeleteLines(1, $codeModule.CountOfLines)
    }
    $codeModule.AddFromString($workbookCode)
    $summary.lifecycle_hooks.status = "PASS"
    $summary.lifecycle_hooks.module = [string]$thisWorkbook[0].Name
    Write-Session "Wrote $workbookSource (SHA-256 $workbookSourceHash) into $($thisWorkbook[0].Name)"

    # ------------------------------------------------------------------------
    # Compile
    # ------------------------------------------------------------------------
    # Debug > Compile VBAProject acts on the VBE's active project and is greyed
    # out once that project is compiled. The VBE window is shown so that the
    # command's state is current, and the state is read afresh.
    $vbe = $excel.VBE
    $vbe.MainWindow.Visible = $true
    try {
        $vbe.ActiveVBProject = $project
    }
    catch {
        Write-Session ("The project could not be made the active one: " + $_.Exception.Message)
    }
    $compile = $vbe.CommandBars.FindControl(1, $compileControlId)
    if ($null -eq $compile) {
        $summary.compile = [ordered]@{ status = "FAIL"; detail = "Debug > Compile VBAProject was not found in the VBE" }
        throw "Cannot find Debug > Compile VBAProject."
    }
    if ($compile.Enabled) {
        $compile.Execute()
    }
    $compiled = $false
    for ($attempt = 0; $attempt -lt (2 * $compileWaitSeconds) -and -not $compiled; $attempt++) {
        Start-Sleep -Milliseconds 500
        $compiled = -not $vbe.CommandBars.FindControl(1, $compileControlId).Enabled
    }
    $compileDetail = "Debug > Compile VBAProject completed with no error"
    if (-not $compiled) {
        # Nothing is asked (#257): a compile error, or a VBE that never greyed
        # the command out, fails the build with its reason.
        $compileDetail = ("Debug > Compile VBAProject was still enabled after $compileWaitSeconds seconds: " +
                          "the project has a compile error, or the VBE did not report the result")
        $summary.compile = [ordered]@{ status = "FAIL"; detail = $compileDetail }
        throw ("$compileDetail. Import the same source by hand and choose Debug > Compile VBAProject " +
               "to see the error.")
    }
    $summary.compile = [ordered]@{ status = "PASS"; detail = $compileDetail }
    Write-Session $compileDetail
    $vbe.MainWindow.Visible = $false

    # ------------------------------------------------------------------------
    # Demo workbook content (-Demo)
    # ------------------------------------------------------------------------
    if ($Demo) {
        # The content is defined by tracked VBA; the function returns OK or the
        # error as text, so no modal error window can stop the build.
        $caption = "Version $version, built from commit $($sha.Substring(0, 12))."
        $summary.demo_content.caption = $caption
        $workbook.Activate()
        $qualified = "'" + ([string]$workbook.Name).Replace("'", "''") + "'!"
        $result = [string]$excel.Run($qualified + "DP_Demo_PrepareReleaseWorkbook", $caption, $version, $sha)
        $summary.demo_content.result = $result
        Write-Session "DP_Demo_PrepareReleaseWorkbook: $result"
        if ($result -ne "OK") {
            $summary.demo_content.status = "FAIL"
            throw "The demo workbook content could not be built: $result"
        }
        # A new workbook has one or more empty default sheets with localized
        # names. Only empty sheets are removed; anything else stops the build.
        $remove = @()
        foreach ($sheet in $workbook.Worksheets) {
            $name = [string]$sheet.Name
            if ($name -eq $startSheetName -or $name -eq $demoSheetName) {
                continue
            }
            if ([int]$excel.WorksheetFunction.CountA($sheet.Cells) -ne 0 -or [int]$sheet.Shapes.Count -ne 0) {
                $summary.demo_content.status = "FAIL"
                throw "The new workbook has a sheet that is not empty: $name"
            }
            $remove += $sheet
        }
        foreach ($sheet in $remove) {
            $summary.demo_content.removed += [string]$sheet.Name
            [void]$sheet.Delete()
        }
        $sheets = @()
        foreach ($sheet in $workbook.Worksheets) {
            $sheets += [ordered]@{ name = [string]$sheet.Name; visible = [int]$sheet.Visible }
        }
        $summary.demo_content.sheets = $sheets
        $expected = ($sheets.Count -eq 2 -and
            $sheets[0].name -eq $startSheetName -and $sheets[0].visible -eq -1 -and
            $sheets[1].name -eq $demoSheetName -and $sheets[1].visible -eq $xlSheetVeryHidden)
        if (-not $expected) {
            $summary.demo_content.status = "FAIL"
            throw ("The demo workbook must hold a visible Start sheet and the very hidden demo sheet, in that order; found: " +
                   (($sheets | ForEach-Object { "$($_.name) ($($_.visible))" }) -join ", "))
        }
        $summary.demo_content.status = "PASS"
        Write-Session "Demo content: Start (visible), $demoSheetName (very hidden); removed $($summary.demo_content.removed -join ', ')"
    }

    # ------------------------------------------------------------------------
    # Starter workbook content (-Starter)
    # ------------------------------------------------------------------------
    if ($Starter) {
        $caption = "Version $version, built from commit $($sha.Substring(0, 12))."
        $summary.starter_content.caption = $caption
        $summary.starter_content.status = "FAIL"
        # A new workbook has one or more empty default sheets with localized
        # names: the first becomes the note, the others are removed.
        $remove = @()
        foreach ($sheet in $workbook.Worksheets) {
            if ([int]$excel.WorksheetFunction.CountA($sheet.Cells) -ne 0 -or [int]$sheet.Shapes.Count -ne 0) {
                throw "The new workbook has a sheet that is not empty: $($sheet.Name)"
            }
            if ([int]$sheet.Index -gt 1) {
                $remove += $sheet
            }
        }
        foreach ($sheet in $remove) {
            $summary.starter_content.removed += [string]$sheet.Name
            [void]$sheet.Delete()
        }
        $note = $workbook.Worksheets.Item(1)
        Write-StarterSheet -Sheet $note -Caption $caption
        $workbook.Activate()
        [void]$note.Activate()
        [void]$note.Range("A1").Select()
        $note = $null
        $sheets = @()
        foreach ($sheet in $workbook.Worksheets) {
            $sheets += [ordered]@{ name = [string]$sheet.Name; visible = [int]$sheet.Visible }
        }
        $summary.starter_content.sheets = $sheets
        if ($sheets.Count -ne 1 -or $sheets[0].name -ne $starterSheetName -or $sheets[0].visible -ne -1) {
            throw ("The starter workbook must hold one visible sheet, '$starterSheetName'; found: " +
                   (($sheets | ForEach-Object { "$($_.name) ($($_.visible))" }) -join ", "))
        }
        $summary.starter_content.status = "PASS"
        Write-Session "Starter content: $starterSheetName (visible); removed $($summary.starter_content.removed.Count) empty default sheet(s)"
    }

    # ------------------------------------------------------------------------
    # Save the package and close the build instance
    # ------------------------------------------------------------------------
    $workbook.SaveAs($packagePath, $(if ($Demo -or $Starter) { $xlOpenXMLWorkbookMacroEnabled } else { $xlOpenXMLAddIn }))
    $summary.save = [ordered]@{ status = "PASS" }
    Write-Session "Saved as $packagePath"
    # Workbook_BeforeClose would call DP_Stop on a runtime this instance never
    # started; events are off for the close.
    $excel.EnableEvents = $false
    Close-Excel -Excel $excel -Workbooks @($workbook) -Label "Build"
    $workbook = $null
    $excel = $null

    # ------------------------------------------------------------------------
    # Inject the Ribbon and identify the package
    # ------------------------------------------------------------------------
    if ($hasRibbon) {
        $injector = Join-Path $RepoRoot "tools\build_ribbon_package.py"
        $injection = Invoke-Python -Python $python -Arguments @(
            $injector, "--package", $packagePath, "--ribbon-root", $ribbonRoot,
            "--report", (Join-Path $BundleDir "ribbon-injection.json"))
        $summary.ribbon_injection = [ordered]@{ status = $(if ($injection.Code -eq 0) { "PASS" } else { "FAIL" }); output = $injection.Output }
        foreach ($line in $injection.Output) {
            Write-Session "  $line"
        }
        if ($injection.Code -ne 0) {
            throw "The Ribbon could not be injected; see build_ribbon_package.py above."
        }
    }
    else {
        Write-Session "Configuration $Configuration names no Ribbon: none was added"
    }

    # Excel records the save folder, author, sensitivity label and printer in
    # the package. Remove them before the package is reopened, tested and
    # hashed (#221).
    $sanitizer = Join-Path $RepoRoot "tools\sanitize_package.py"
    $sanitize = Invoke-Python -Python $python -Arguments @(
        $sanitizer, $packagePath, "--in-place", "--report", (Join-Path $BundleDir "package-metadata.json"))
    $summary.metadata = [ordered]@{ status = $(if ($sanitize.Code -eq 0) { "PASS" } else { "FAIL" }); output = $sanitize.Output }
    foreach ($line in $sanitize.Output) {
        Write-Session "  $line"
    }
    if ($sanitize.Code -ne 0) {
        throw "The package metadata could not be removed; see sanitize_package.py above."
    }

    # The build's identity as custom document properties: a diagnostic stamp
    # only; the release manifest's hashes bind the published bytes (#16).
    $stamper = Join-Path $RepoRoot "tools\stamp_package.py"
    $stamped = Invoke-Python -Python $python -Arguments @(
        $stamper, "--package", $packagePath, "--commit", $sha, "--version", $version,
        "--report", (Join-Path $BundleDir "package-stamp.json"))
    $summary.stamp = [ordered]@{ status = $(if ($stamped.Code -eq 0) { "PASS" } else { "FAIL" }); output = $stamped.Output }
    foreach ($line in $stamped.Output) {
        Write-Session "  $line"
    }
    if ($stamped.Code -ne 0) {
        throw "The build stamp could not be added; see stamp_package.py above."
    }
    $summary.package.bytes = (Get-Item -LiteralPath $packagePath).Length
    $summary.package.sha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $packagePath).Hash.ToLowerInvariant()
    Write-Session "Package $PackageName, $($summary.package.bytes) bytes, SHA-256 $($summary.package.sha256)"

    $inspector = Join-Path $RepoRoot "tools\inspect_vba_package.py"
    $inspection = Invoke-Python -Python $python -Arguments @(
        $inspector, "--package", $packagePath, "--source", $RepoRoot, "--source-rev", $sha,
        "--configuration", $Configuration,
        "--output", (Join-Path $BundleDir "package-inspection.json"),
        "--summary", (Join-Path $BundleDir "package-inspection.md"))
    $summary.package_inspection = [ordered]@{
        status    = $(if ($inspection.Code -eq 0) { "PASS" } else { "FINDINGS" })
        exit_code = $inspection.Code
    }
    Write-Session "Package inspection (advisory): $($summary.package_inspection.status), exit code $($inspection.Code); see package-inspection.md"

    # The callbacks are read from the package itself, before Excel opens it.
    $callbacks = @()
    if ($hasRibbon) {
        $callbacks = @(Get-RibbonCallbacks -Package $packagePath)
        Write-Session "Ribbon callbacks in customUI.xml: $($callbacks -join ', ')"
    }

    # ------------------------------------------------------------------------
    # Reopen the package and check it
    # ------------------------------------------------------------------------
    $summary.package_checks.status = "STARTED"
    if ($RibbonCheck) {
        $summary.ribbon_check.status = "STARTED"
    }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    # The package's macros must run for the Ribbon and Workbook_Open. The
    # property belongs to this instance only and is not saved.
    try {
        $excel.AutomationSecurity = $msoAutomationSecurityLow
    }
    catch {
        Write-Session ("AutomationSecurity could not be set: " + $_.Exception.Message)
    }
    $summary.host.package_macros = $(if ([int]$excel.AutomationSecurity -eq $msoAutomationSecurityLow) {
            "Enabled for files this Excel instance opens (AutomationSecurity=1)" } else {
            "AutomationSecurity=$([int]$excel.AutomationSecurity); Excel asks before running the package's macros" })
    Write-Session "Package macros: $($summary.host.package_macros)"
    # The starter is closed again while this instance runs, so another workbook
    # is open before it and stays open after it.
    $blank = $null
    if ($Starter) {
        $blank = $excel.Workbooks.Add()
    }
    $addin = $excel.Workbooks.Open($packagePath, 0, $true)
    # The sheet the workbook opened on, read before anything else runs. An
    # add-in shows no sheet.
    $openedOn = $(if ($Demo -or $Starter) { [string]$addin.ActiveSheet.Name } else { "" })
    if (-not $Demo -and -not $Starter) {
        $blank = $excel.Workbooks.Add()
    }
    try {
        $excel.WindowState = -4137
    }
    catch {
    }
    Write-Session "Reopened $PackageName read-only in a new Excel instance$(if ($null -ne $blank) { ', with a blank workbook' } else { '' })"
    $qualifiedPackage = "'" + ([string]$addin.Name).Replace("'", "''") + "'!"

    # -RibbonCheck asks first, while the package is as it opened: the
    # automated checks below show the demo sheet.
    if ($RibbonCheck) {
        Write-Host ""
        Write-Host "Switch to the new Excel window and open its Home tab."
        $summary.ribbon_check.show_picker_icon = Read-YesNo "1. The 'Date / Time Picker' group shows a large 'Show Picker' button with its calendar-grid icon?"
        $summary.ribbon_check.menu_icons = Read-YesNo "2. The arrow under 'Show Picker' opens a menu where 'Insert Today' and 'Insert Now', then a separator, then 'Reset' and 'Demo' each show their own icon?"
        $summary.ribbon_check.show_picker_opens = Read-YesNo "3. Clicking 'Show Picker' opens the Date / Time Picker? (close it again before answering)"
        $summary.ribbon_check.insert_writes = Read-YesNo "4. With an empty cell selected, 'Insert Today' writes today's date and 'Insert Now' the current date and time? (the package is closed without saving)"
        if ($Demo) {
            $summary.ribbon_check.opens_on_start = Read-YesNo "5. The workbook opened on its 'Start' sheet, with its instructions?"
            $summary.ribbon_check.demo_sheet_works = Read-YesNo "6. 'Demo' in that menu shows the demo sheet, and its 'Fill Table Column' button responds? (cancel its prompt)"
        }
        $summary.ribbon_check.status = "ANSWERED"
        Write-Session ("Ribbon check: Show Picker icon=" + $summary.ribbon_check.show_picker_icon +
                       "; menu icons=" + $summary.ribbon_check.menu_icons +
                       "; Show Picker opens the picker=" + $summary.ribbon_check.show_picker_opens +
                       "; Insert Today and Insert Now write=" + $summary.ribbon_check.insert_writes +
                       $(if ($Demo) { "; opens on Start=" + $summary.ribbon_check.opens_on_start +
                               "; demo sheet works=" + $summary.ribbon_check.demo_sheet_works } else { "" }))
    }

    if ($Starter) {
        # Nothing but the opening has run: Workbook_Open alone must have put
        # this workbook on the list of running copies, which DP_Start does only
        # when the runtime started.
        try {
            $running = [string]$excel.Run($qualifiedPackage + "M_Registry_ReadText")
            $listed = ($running -match ('\|workbook\|' + [regex]::Escape([string]$addin.Name) + '(/|$)'))
            Set-PackageCheck "starts_on_open" $listed $(if ($listed) { "Opening the workbook started the picker" } else {
                    "The picker did not start with the workbook; running copies: '$running'" })
        }
        catch {
            Set-PackageCheck "starts_on_open" $false ("Stopped: " + $_.Exception.Message)
        }
        Set-PackageCheck "opens_on_start" ($openedOn -eq $starterSheetName) "The workbook opened on the '$openedOn' sheet"
    }

    # Every Ribbon callback must be a procedure the package can run.
    $procedures = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    try {
        $procedures = Get-PublicProcedures -Workbook $addin
        $missing = @($callbacks | Where-Object { -not $procedures.Contains($_) })
        if (-not $hasRibbon) {
            Write-Session "Ribbon callbacks: not applicable, the package has no Ribbon"
        }
        elseif ($callbacks.Count -eq 0) {
            Set-PackageCheck "ribbon_callbacks" $false "customUI.xml names no callback"
        }
        elseif ($missing.Count -gt 0) {
            Set-PackageCheck "ribbon_callbacks" $false ("Not a public procedure of the package: " + ($missing -join ", "))
        }
        else {
            Set-PackageCheck "ribbon_callbacks" $true ("$($callbacks.Count) callbacks are public procedures: " + ($callbacks -join ", "))
        }
    }
    catch {
        Set-PackageCheck "ribbon_callbacks" $false ("Stopped: " + $_.Exception.Message)
    }

    # Show Picker runs DP_Show. The supported API opens the picker and closes
    # it again; the form is looked up in between without loading it, and it
    # must be visible after DP_Show, not only loaded (#301, #335).
    try {
        [void]$excel.Run($qualifiedPackage + "DP_Show")
        Set-PackageCheck "macros_run" $true "DP_Show ran in the package"
        $shownState = Get-PickerState -Excel $excel -Qualified $qualifiedPackage
        Set-PackageCheck "picker_opens" ($shownState -eq "visible") "$pickerFormName is $shownState after DP_Show"
        [void]$excel.Run($qualifiedPackage + "DP_Close")
        $closedState = Get-PickerState -Excel $excel -Qualified $qualifiedPackage
        Set-PackageCheck "picker_closes" ($closedState -eq "unloaded") "$pickerFormName is $closedState after DP_Close"
    }
    catch {
        Set-FirstMissingCheck @("macros_run", "picker_opens", "picker_closes") ("Stopped: " + $_.Exception.Message)
    }

    if ($Demo) {
        Set-PackageCheck "opens_on_start" ($openedOn -eq $startSheetName) "The workbook opened on the '$openedOn' sheet"
        # Demo on the Ribbon shows this very hidden sheet; here it is shown by
        # name, and its Fill Table Column button must run a procedure of this
        # package.
        $demoSheet = $null
        try {
            $addin.Activate()
            $demoSheet = $addin.Worksheets.Item($demoSheetName)
            $demoSheet.Visible = -1
            $demoSheet.Activate()
            $active = [string]$addin.ActiveSheet.Name
            Set-PackageCheck "demo_sheet_shown" ($active -eq $demoSheetName) "The active sheet after showing '$demoSheetName' is '$active'"
            $action = [string]$demoSheet.Shapes.Item($fillButtonName).OnAction
            $target = Get-MacroTarget -OnAction $action
            # Excel reports a macro of the same workbook with no workbook, with
            # the workbook's name, or as [0]!Macro (its own entry in the
            # workbook's link table).
            $ownBook = ([string]::IsNullOrEmpty($target.Workbook) -or $target.Workbook -eq "[0]" -or
                [string]::Equals($target.Workbook, [string]$addin.Name, [System.StringComparison]::OrdinalIgnoreCase))
            $bound = ($ownBook -and -not [string]::IsNullOrEmpty($target.Macro) -and $procedures.Contains($target.Macro))
            Set-PackageCheck "fill_button_macro" $bound $(if ($bound) { "$fillButtonName runs $action" } else {
                    "$fillButtonName runs '$action', which is not a public procedure of this package" })
        }
        catch {
            Set-FirstMissingCheck @("demo_sheet_shown", "fill_button_macro") ("Stopped: " + $_.Exception.Message)
        }
        $demoSheet = $null
    }

    if ($Starter) {
        # The other workbook is brought to the front first, as a user who moves
        # on to another file does, and the starter closes with events on, so its
        # own Workbook_BeforeClose has to clean up.
        $probe = $null
        try {
            [void]$blank.Activate()
            [void]$addin.Close($false)
            $addin = $null
            $left = @()
            if ($null -ne $excel.CommandBars.FindControl([Type]::Missing, [Type]::Missing, $contextMenuTag)) {
                $left += "a right-click entry"
            }
            if ([int]$blank.ActiveSheet.Shapes.Count -ne 0) {
                $left += "a grid icon"
            }
            # The list of running copies belongs to the Excel process and only
            # VBA can read it: the same file is opened once more with events
            # off, so that nothing starts, and asked for the text.
            $excel.EnableEvents = $false
            $probe = $excel.Workbooks.Open($packagePath, 0, $true)
            $running = [string]$excel.Run($qualifiedPackage + "M_Registry_ReadText")
            if ($running.Length -ne 0) {
                $left += "running copies '$running'"
            }
            Set-PackageCheck "stops_on_close" ($left.Count -eq 0) $(if ($left.Count -eq 0) {
                    "Closing the workbook left no running copy, no right-click entry and no grid icon" } else {
                    "Closing the workbook left " + ($left -join ", ") })
        }
        catch {
            Set-PackageCheck "stops_on_close" $false ("Stopped: " + $_.Exception.Message)
        }
        if ($null -ne $probe) {
            $addin = $probe
            $probe = $null
        }
    }

    $procedures = $null
    Close-Excel -Excel $excel -Workbooks @($blank, $addin) -Label "Check"
    $excel = $null
    $summary.package.sha256_after_reopen = (Get-FileHash -Algorithm SHA256 -LiteralPath $packagePath).Hash.ToLowerInvariant()
    Write-Session "SHA-256 after reopening: $($summary.package.sha256_after_reopen)"
}
catch {
    $summary.reasons += ("Stopped: " + $_.Exception.Message)
    Write-Session ("Stopped: " + $_.Exception.Message)
}
finally {
    if ($null -ne $excel) {
        try {
            $excel.EnableEvents = $false
        }
        catch {
        }
        $open = @()
        try {
            foreach ($book in $excel.Workbooks) {
                $open += $book
            }
        }
        catch {
        }
        Close-Excel -Excel $excel -Workbooks $open -Label "Remaining"
    }
}

# ----------------------------------------------------------------------------
# Verdict and evidence
# ----------------------------------------------------------------------------
Add-CleanupResult -Summary $summary -Failures $script:cleanupFailures.ToArray()
if ($dirty) { $summary.reasons += "The working tree had changes to tracked files" }
if ($summary.ribbon_source.status -ne "PASS") { $summary.reasons += "Ribbon source: $($summary.ribbon_source.status)" }
if ($summary.import.status -ne "PASS") { $summary.reasons += "Import: $($summary.import.status)" }
if ($summary.lifecycle_hooks.status -ne "PASS") { $summary.reasons += "ThisWorkbook code: $($summary.lifecycle_hooks.status)" }
if ($summary.compile.status -ne "PASS") { $summary.reasons += "Compile: $($summary.compile.status)" }
if ($Demo -and $summary.demo_content.status -ne "PASS") { $summary.reasons += "Demo content: $($summary.demo_content.status)" }
if ($Starter -and $summary.starter_content.status -ne "PASS") { $summary.reasons += "Starter content: $($summary.starter_content.status)" }
if ($summary.save.status -ne "PASS") { $summary.reasons += "Save as ${extension}: $($summary.save.status)" }
if ($hasRibbon -and $summary.ribbon_injection.status -ne "PASS") { $summary.reasons += "Ribbon injection: $($summary.ribbon_injection.status)" }
if ($summary.metadata.status -ne "PASS") { $summary.reasons += "Metadata removal: $($summary.metadata.status)" }
if ($summary.stamp.status -ne "PASS") { $summary.reasons += "Build stamp: $($summary.stamp.status)" }
$recorded = @($expectedChecks | Where-Object { $summary.package_checks.checks.Contains($_) })
$passed = @($recorded | Where-Object { $summary.package_checks.checks[$_].status -eq "PASS" })
$summary.package_checks.status = $(if ($passed.Count -eq $expectedChecks.Count) { "PASS" }
    elseif ($recorded.Count -eq 0) { $summary.package_checks.status } else { "FAIL" })
if ($recorded.Count -eq 0) {
    # The build stopped before the package was reopened.
    $summary.reasons += "Package checks: $($summary.package_checks.status)"
}
else {
    foreach ($name in $expectedChecks) {
        if (-not $summary.package_checks.checks.Contains($name)) {
            $summary.reasons += "Package check ${name}: NOT_RUN"
        }
        elseif ($summary.package_checks.checks[$name].status -ne "PASS") {
            $summary.reasons += "Package check ${name}: $($summary.package_checks.checks[$name].detail)"
        }
    }
}
if ($summary.ribbon_check.status -eq "NOT_ASKED") {
}
elseif ($summary.ribbon_check.status -ne "ANSWERED") {
    $summary.reasons += "Ribbon check: $($summary.ribbon_check.status)"
}
else {
    if (-not $summary.ribbon_check.show_picker_icon) { $summary.reasons += "The Show Picker icon did not render" }
    if (-not $summary.ribbon_check.menu_icons) { $summary.reasons += "A menu item icon did not render" }
    if (-not $summary.ribbon_check.show_picker_opens) { $summary.reasons += "Show Picker did not open the picker" }
    if (-not $summary.ribbon_check.insert_writes) { $summary.reasons += "Insert Today or Insert Now did not write" }
    if ($Demo -and -not $summary.ribbon_check.opens_on_start) { $summary.reasons += "The demo workbook did not open on its Start sheet" }
    if ($Demo -and -not $summary.ribbon_check.demo_sheet_works) { $summary.reasons += "Demo did not show a working demo sheet" }
}
if ($null -ne $summary.package.sha256 -and $summary.package.sha256_after_reopen -ne $summary.package.sha256) {
    $summary.reasons += "The package hash changed after reopening, or could not be read"
}
if ($summary.reasons.Count -eq 0) {
    $summary.result = "PASS"
}
$summary.finished_at = Get-Timestamp
[System.IO.File]::WriteAllText((Join-Path $BundleDir "summary.json"),
    ($summary | ConvertTo-Json -Depth 7), $utf8NoBom)

function Format-Answer {
    param([object]$Value)
    if ($null -eq $Value) { return "not asked" }
    if ($Value) { return "yes" }
    return "no"
}

$checkLines = @()
foreach ($name in $expectedChecks) {
    if ($summary.package_checks.checks.Contains($name)) {
        $check = $summary.package_checks.checks[$name]
        $checkLines += ("  {0,-20} {1} - {2}" -f $name, $check.status, $check.detail)
    }
    else {
        $checkLines += ("  {0,-20} NOT_RUN" -f $name)
    }
}

$report = @(
    "$kindTitle build and package check",
    "",
    "Result:          $($summary.result)",
    "Candidate:       $sha ($branch)",
    "Working tree:    $(if ($dirty) { 'CHANGED (not release-grade)' } else { 'clean' })",
    "Configuration:   $Configuration",
    "Excel:           $($summary.host.excel_build), $officeBitness",
    "Windows:         $osText",
    "Macro setting:   $($summary.host.macro_policy)",
    "Python:          $($summary.host.python)",
    "Ribbon source:   $($summary.ribbon_source.status)",
    "Import:          $($summary.import.status)",
    "ThisWorkbook:    $($summary.lifecycle_hooks.status) - $workbookSource into $($summary.lifecycle_hooks.module)",
    "                 source SHA-256 $workbookSourceHash",
    "Compile:         $($summary.compile.status) - $($summary.compile.detail)",
    "Demo content:    $($summary.demo_content.status)$(if ($Demo) { ' - ' + $summary.demo_content.result } else { '' })",
    "Starter content: $($summary.starter_content.status)",
    "Save as ${extension}:   $($summary.save.status)",
    "Ribbon inject:   $($summary.ribbon_injection.status)",
    "Metadata:        $($summary.metadata.status) - save folder, author, label and printer removed",
    "Build stamp:     $($summary.stamp.status) - source commit, version and build time as custom properties",
    "Excel cleanup:   $($summary.cleanup.status)",
    "",
    "Package:         $PackageName",
    "Package macros:  $($summary.host.package_macros)",
    "Size:            $($summary.package.bytes) bytes",
    "SHA-256:         $($summary.package.sha256)",
    "After reopening: $($summary.package.sha256_after_reopen)",
    "Inspection:      $($summary.package_inspection.status) (advisory, exit code $($summary.package_inspection.exit_code))",
    "",
    "Package checks, automated on the reopened package: $($summary.package_checks.status)") + $checkLines + @(
    "Icon rendering:  $($summary.package_checks.icon_rendering)",
    "",
    "Ribbon check, as the operator saw it$(if ($summary.ribbon_check.status -eq 'NOT_ASKED') { ' (not asked; -RibbonCheck asks)' } else { '' }):",
    "  Show Picker shows its icon:        $(Format-Answer $summary.ribbon_check.show_picker_icon)",
    "  Menu items show their icons:       $(Format-Answer $summary.ribbon_check.menu_icons)",
    "  Show Picker opens the picker:      $(Format-Answer $summary.ribbon_check.show_picker_opens)",
    "  Insert Today and Insert Now write: $(Format-Answer $summary.ribbon_check.insert_writes)",
    "  Opens on the Start sheet:          $(Format-Answer $summary.ribbon_check.opens_on_start)",
    "  Demo shows a working demo sheet:   $(Format-Answer $summary.ribbon_check.demo_sheet_works)",
    "",
    "Started:  $startedAt",
    "Finished: $($summary.finished_at)")
if ($summary.reasons.Count -gt 0) {
    $report += @("", "Not passing because:")
    foreach ($reason in $summary.reasons) {
        $report += "- $reason"
    }
}
[System.IO.File]::WriteAllLines((Join-Path $BundleDir "build.txt"), $report, $utf8NoBom)

Write-Host ""
foreach ($line in $report) {
    Write-Host $line
}
Write-Host ""
Write-Host "Evidence: $BundleDir"
if (-not $NoOpen) {
    try {
        Invoke-Item -LiteralPath $BundleDir
    }
    catch {
    }
}
if ($summary.result -eq "PASS") {
    exit 0
}
exit 1
