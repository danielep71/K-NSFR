<#
.SYNOPSIS
    Run the engine's operation and cleanup cases on the supported host and
    write their host evidence record.

.DESCRIPTION
    Exercises the operation and cleanup rule of docs/VBA_HOUSE_STYLE.md on
    NSFR_Host_Main.RunNSFR_Silent in Excel: success, a primary error with
    cleanup, a failed restore, and both at once.

    1. checks that the worktree is clean and takes the commit SHA;
    2. takes the SHA-256 of the files of a fixture record (the template,
       src/manifest.txt, every file it lists, .gitattributes,
       tools/build_template.py, tools/build_fixture_workbook.py and every
       file under tests/fixtures/), over the bytes stored in Git, and reads
       the Windows and Excel versions, builds and bitness;
    3. in a staging folder outside the repository:
       - build: tools/build_fixture_workbook.py writes the fixture
         tests/fixtures/prototype-demo into the template;
       - import: Excel opens it, saves it as .xlsm and imports CR LF copies
         of every component of src/manifest.txt;
       - compile: Debug > Compile VBAProject;
       - the four cases, in order. Before each, the script sets
         Calculation to semiautomatic and EnableEvents and ScreenUpdating
         to True; the run sets all three otherwise and must restore them:
         success           RunNSFR_Silent must return a clean VALID
                           REFERENCE run and restore every setting;
         failed_restore    SetRestoreFault('EnableEvents') first: the run
                           must still succeed, name EnableEvents as not
                           restored and leave it False, and restore the
                           other two;
         primary_error     the workbook name profile_id deleted: the run
                           must return the missing name as its error and
                           restore every setting;
         primary_error_failed_restore
                           the name still missing and the fault set again:
                           the error, EnableEvents named as not restored
                           and left False, the other two restored;
       - cleanup: Calculation, EnableEvents and ScreenUpdating are set back
         to automatic and True, and the workbook is closed without saving;
    4. quits Excel and checks that the worktree is still clean;
    5. writes tests/evidence/operation/<SHA>.json, validates it with
       tools/check_host_evidence.py, prints a summary and removes the
       staging folder unless -Keep is given. The script exits with 1 when a
       step or a case did not pass or the gate rejects the record.

    You need Python 3 with XlsxWriter, which writes the fixture workbook.
    Importing modules needs Excel's "Trust access to the VBA project object
    model". The script never changes that setting or any other Trust Center
    or macro setting: when the access is off, it stops and writes no record.

    This Source Code Form is subject to the terms of the Mozilla Public
    License, v. 2.0. If a copy of the MPL was not distributed with this
    file, You can obtain one at https://mozilla.org/MPL/2.0/.

.PARAMETER Hidden
    Hide the Excel window during the run.

.PARAMETER Keep
    Keep the staging folder with the fixture workbook.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tools\host\Test-NSFR-Operation.ps1
#>
[CmdletBinding()]
param(
    [switch]$Hidden,
    [switch]$Keep
)

Set-StrictMode -Version 3
$ErrorActionPreference = 'Stop'

$Schema = 'k-nsfr-operation-evidence/1'
$CompileControlId = 578     # Debug > Compile VBAProject in the Visual Basic Editor
$MacroEnabledFormat = 52    # xlOpenXMLWorkbookMacroEnabled
$Fixture = 'tests/fixtures/prototype-demo'
$RunEntry = 'NSFR_Host_Main.RunNSFR_Silent'
$FaultEntry = 'NSFR_Host_Main.SetRestoreFault'
$FaultSetting = 'EnableEvents'
$FaultSet = "OK: the next restore of $FaultSetting fails"
$MissingName = 'profile_id'
$CleanRun = '^OK: VALID \| REFERENCE \| errors 0, warnings 0 \|'
$RestoreNote = " | settings not restored: $FaultSetting"
$MissingProfile = "^FAIL: Workbook name 'profile_id' is missing: rebuild the template\. \(-?\d+\)"
$Calculation = @{}           # XlCalculation values and the names the record gives them
$Calculation[-4105] = 'automatic'
$Calculation[-4135] = 'manual'
$Calculation[2] = 'semiautomatic'
$Before = [ordered]@{ calculation = 'semiautomatic'; enable_events = $true; screen_updating = $true }
$NotRestored = [ordered]@{ calculation = 'semiautomatic'; enable_events = $false; screen_updating = $true }
# Each case: whether it sets the fault, whether the name is missing, the pattern of the
# returned text and the settings after the run.
$Cases = [ordered]@{
    success                      = @{ Fault = $false; Missing = $false; After = $Before
                                      Pattern = $CleanRun + '(?!.*settings not restored).*$' }
    failed_restore               = @{ Fault = $true; Missing = $false; After = $NotRestored
                                      Pattern = $CleanRun + '(?:(?!settings not restored).)*' +
                                                [regex]::Escape($RestoreNote) + '$' }
    primary_error                = @{ Fault = $false; Missing = $true; After = $Before
                                      Pattern = $MissingProfile + '$' }
    primary_error_failed_restore = @{ Fault = $true; Missing = $true; After = $NotRestored
                                      Pattern = $MissingProfile + [regex]::Escape($RestoreNote) + '$' }
}

function Invoke-Git {
    # Windows PowerShell 5.1 turns a native command's stderr into an error under
    # 'Stop', so the preference is relaxed here and the exit code decides.
    param([Parameter(Mandatory)][string[]]$Arguments, [switch]$AllowFailure)
    $ErrorActionPreference = 'Continue'
    $output = & git -C $script:Root @Arguments 2>$null
    if ($LASTEXITCODE -ne 0 -and -not $AllowFailure) { throw "git $($Arguments -join ' ') failed." }
    return $output
}

function Invoke-Python {
    # The output and exit code of tools/<script>, run from the repository.
    param([Parameter(Mandatory)][string[]]$Arguments)
    $ErrorActionPreference = 'Continue'
    $prefix = @()
    if ($script:Python.Name -like 'py*.exe' -and $script:Python.Name -notlike 'python*') { $prefix = @('-3') }
    Push-Location $script:Root
    try { $output = & $script:Python.Source @prefix @Arguments 2>&1 | ForEach-Object { [string]$_ } }
    finally { Pop-Location }
    return [pscustomobject]@{ Code = $LASTEXITCODE; Text = (@($output) -join ' ').Trim() }
}

function Get-RegistryValue {
    param([string]$Path, [string]$Name)
    try { return (Get-ItemProperty -Path $Path -Name $Name -ErrorAction Stop).$Name }
    catch { return $null }
}

function Get-LfBytes {
    # A text file as Git stores it: every CR LF of the checkout becomes LF.
    param([string]$Path)
    $bytes = [IO.File]::ReadAllBytes($Path)
    $result = New-Object System.Collections.Generic.List[byte] ($bytes.Length)
    for ($i = 0; $i -lt $bytes.Length; $i++) {
        if ($bytes[$i] -eq 13 -and $i + 1 -lt $bytes.Length -and $bytes[$i + 1] -eq 10) { continue }
        $result.Add($bytes[$i])
    }
    return ,$result.ToArray()
}

function Get-Sha256 {
    param([byte[]]$Bytes)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try { return (($algorithm.ComputeHash($Bytes) | ForEach-Object { $_.ToString('x2') }) -join '') }
    finally { $algorithm.Dispose() }
}

function Get-PublicText {
    # Text without the local paths, which must not be published.
    param([string]$Text)
    $text = $Text
    foreach ($path in @($script:Staging, [IO.Path]::GetTempPath().TrimEnd('\'), $env:TEMP,
                        $script:Root, $env:USERPROFILE)) {
        if ($path) { $text = $text.Replace($path, '<local path>') }
    }
    return ($text -replace '\s+', ' ').Trim()
}

function Clear-ComObject {
    param($Object)
    if ($null -ne $Object) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

function ConvertTo-CrLfCopy {
    # The Visual Basic Editor imports a module reliably only with CR LF.
    param([string]$Source, [string]$Target)
    $text = [IO.File]::ReadAllText($Source) -replace "`r`n", "`n" -replace "`n", "`r`n"
    [IO.File]::WriteAllText($Target, $text, (New-Object Text.ASCIIEncoding))
}

function Get-Settings {
    # The three settings the run changes, as the record gives them.
    param($Excel)
    $mode = [int]$Excel.Calculation
    $name = if ($Calculation.ContainsKey($mode)) { $Calculation[$mode] } else { [string]$mode }
    return [ordered]@{ calculation = $name; enable_events = [bool]$Excel.EnableEvents
                       screen_updating = [bool]$Excel.ScreenUpdating }
}

function Format-Settings {
    param($Settings)
    return (($Settings.Keys | ForEach-Object { "$_ $($Settings[$_])" }) -join ', ')
}

function Get-CaseProblems {
    # Why a case did not behave as the operation and cleanup rule requires.
    param([string]$Name, $Settings, [string]$Returned, $After)
    $case = $Cases[$Name]
    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($key in $Before.Keys) {
        if ($Settings[$key] -ne $Before[$key]) {
            $problems.Add("the settings before the run were $(Format-Settings $Settings)")
            break
        }
    }
    if ($Returned -notmatch $case.Pattern) { $problems.Add("the run returned '$Returned'") }
    foreach ($key in $case.After.Keys) {
        if ($After[$key] -ne $case.After[$key]) {
            $problems.Add("the settings after the run were $(Format-Settings $After), expected " +
                          (Format-Settings $case.After))
            break
        }
    }
    return ,$problems.ToArray()
}

$script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$script:Staging = $null
$env:PYTHONDONTWRITEBYTECODE = '1'

# 1. Candidate and worktree
$sha = ([string](Invoke-Git @('rev-parse', 'HEAD'))).Trim()
if (Invoke-Git @('status', '--porcelain')) {
    throw 'The worktree is not clean: commit, stash or discard the changes, or use a fresh clone.'
}
$published = $false
$refs = @(Invoke-Git @('for-each-ref', '--format=%(refname:short)', 'refs/remotes/origin/release/')) + @('origin/main')
foreach ($ref in $refs) {
    if (-not $ref) { continue }
    [void](Invoke-Git @('merge-base', '--is-ancestor', $sha, $ref) -AllowFailure)
    if ($LASTEXITCODE -eq 0) { $published = $true }
}
if (-not $published) {
    Write-Warning ("$sha is not on origin/main or an origin/release/* branch: the record can be " +
                   'bound only to a commit of those branches (git fetch, then check one out).')
}

# 2. Fingerprints over the bytes stored in Git, and the host
$fingerprints = [ordered]@{}
$template = Join-Path $script:Root 'templates\NSFR_Template.xlsx'
$fingerprints['templates/NSFR_Template.xlsx'] = Get-Sha256 ([IO.File]::ReadAllBytes($template))
$manifest = Join-Path $script:Root 'src\manifest.txt'
$fingerprints['src/manifest.txt'] = Get-Sha256 (Get-LfBytes $manifest)
$modules = New-Object System.Collections.Generic.List[string]
foreach ($line in [IO.File]::ReadAllLines($manifest)) {
    $fields = @($line.Trim() -split '\s+')
    if ($line.StartsWith('#') -or $fields.Count -ne 2) { continue }
    $fingerprints[$fields[1]] = Get-Sha256 (Get-LfBytes (Join-Path $script:Root $fields[1]))
    $modules.Add($fields[1])
}
$fingerprints['.gitattributes'] = Get-Sha256 (Get-LfBytes (Join-Path $script:Root '.gitattributes'))
$fixtureFiles = @(Invoke-Git @('ls-files', '--', 'tests/fixtures/') | Sort-Object)
foreach ($name in @('tools/build_template.py', 'tools/build_fixture_workbook.py') + $fixtureFiles) {
    $fingerprints[$name] = Get-Sha256 (Get-LfBytes (Join-Path $script:Root $name))
}
if ($fixtureFiles -notcontains "$Fixture/fixture.json") { throw "The fixture $Fixture is not registered." }

$currentVersion = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
$caption = ((Get-CimInstance -ClassName Win32_OperatingSystem).Caption -replace '^Microsoft\s+', '').Trim()
$os = '{0} {1}, OS build {2}.{3}' -f $caption,
    (Get-RegistryValue $currentVersion 'DisplayVersion'),
    (Get-RegistryValue $currentVersion 'CurrentBuild'),
    (Get-RegistryValue $currentVersion 'UBR')
$clickToRun = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$officeBuild = Get-RegistryValue $clickToRun 'VersionToReport'
if (-not $officeBuild) {
    throw 'No Click-to-Run Office found: the supported host is Microsoft 365 desktop Excel.'
}
$products = [string](Get-RegistryValue $clickToRun 'ProductReleaseIds')
$product = if ($products -match 'O365|M365') { 'Microsoft 365 Apps' } else { 'Office' }
$bitness = if ((Get-RegistryValue $clickToRun 'Platform') -eq 'x64') { '64-bit' } else { '32-bit' }
$build = ($officeBuild -split '\.', 3)[2]     # 16.0.18129.20158 -> 18129.20158

$script:Python = Get-Command python, py -ErrorAction SilentlyContinue | Select-Object -First 1
if ($null -eq $script:Python -or (Invoke-Python @('-c', 'import xlsxwriter')).Code -ne 0) {
    throw ('Python 3 with XlsxWriter is needed to write the fixture workbook: install it, ' +
           'for example with the lock of tools/requirements-quality-ci.txt, then run the script again.')
}

# 3. Build, import, compile, the four cases and cleanup
$script:Staging = Join-Path ([IO.Path]::GetTempPath()) "k-nsfr-operation-$($sha.Substring(0, 12))"
if (Test-Path $script:Staging) { Remove-Item -Path $script:Staging -Recurse -Force }
[void](New-Item -ItemType Directory -Path (Join-Path $script:Staging 'modules'))
$copies = foreach ($module in $modules) {
    $copy = Join-Path $script:Staging ('modules\' + [IO.Path]::GetFileName($module))
    ConvertTo-CrLfCopy (Join-Path $script:Root $module) $copy
    $copy
}

$steps = [ordered]@{ build = 'NOT_RUN'; import = 'NOT_RUN'; compile = 'NOT_RUN'; cleanup = 'NOT_RUN' }
$reasons = New-Object System.Collections.Generic.List[string]
$entries = [ordered]@{}
foreach ($name in $Cases.Keys) {
    $entries[$name] = [ordered]@{ case = $name; result = 'NOT_RUN'
                          reason = 'The workbook was not built, imported and compiled.' }
}
$excelText = $null
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excelText = '{0} ({1}), Version {2} (Build {3} Click-to-Run)' -f $product, $products, $excel.Version, $build
    $excel.Visible = -not $Hidden
    $excel.DisplayAlerts = $false
    # The access to the VBA project, checked before the workbook is built.
    $probe = $excel.Workbooks.Add()
    try {
        $null = $probe.VBProject.VBComponents.Count
    } catch {
        throw ("Excel does not allow access to the VBA project. Turn on 'Trust access to the " +
               "VBA project object model' in File > Options > Trust Center > Trust Center " +
               'Settings > Macro Settings, then run the script again.')
    } finally {
        $probe.Close($false)
        Clear-ComObject $probe
    }

    $book = Join-Path $script:Staging 'prototype-demo.xlsx'
    $built = Invoke-Python @('tools/build_fixture_workbook.py', $Fixture, $book)
    $steps['build'] = if ($built.Code -eq 0) { 'PASS' } else { 'FAIL' }
    if ($built.Code -ne 0) { $reasons.Add("build: $(Get-PublicText $built.Text)") }

    $workbook = $null
    $project = $null
    $compile = $null
    $step = 'import'
    if ($steps['build'] -eq 'PASS') {
        try {
            $workbook = $excel.Workbooks.Open($book)
            $workbook.SaveAs((Join-Path $script:Staging 'prototype-demo.xlsm'), $MacroEnabledFormat)
            $project = $workbook.VBProject
            foreach ($copy in $copies) { [void]$project.VBComponents.Import($copy) }
            $steps['import'] = 'PASS'

            $step = 'compile'
            $excel.VBE.ActiveVBProject = $project
            $compile = $excel.VBE.CommandBars.FindControl([Reflection.Missing]::Value, $CompileControlId)
            if ($compile.Enabled) { [void]$compile.Execute() }
            $steps['compile'] = if ($compile.Enabled) { 'FAIL' } else { 'PASS' }
            if ($steps['compile'] -ne 'PASS') { $reasons.Add('compile: the project does not compile.') }
        } catch {
            $steps[$step] = 'FAIL'
            $reasons.Add("${step}: $(Get-PublicText $_.Exception.Message)")
        }

        if ($steps['compile'] -eq 'PASS') {
            $prefix = "'$($workbook.Name)'!"
            $missing = $false
            foreach ($name in $Cases.Keys) {
                $case = $Cases[$name]
                $entry = [ordered]@{ case = $name }
                try {
                    if ($case.Missing -and -not $missing) {
                        $item = $workbook.Names.Item($MissingName)
                        $item.Delete()
                        Clear-ComObject $item
                        $missing = $true
                    }
                    $excel.Calculation = 2
                    $excel.EnableEvents = $true
                    $excel.ScreenUpdating = $true
                    $settings = Get-Settings $excel
                    if ($case.Fault) {
                        $set = [string]$excel.Run("$prefix$FaultEntry", $FaultSetting)
                        if ($set -ne $FaultSet) { throw "SetRestoreFault returned '$set'." }
                    }
                    $returned = Get-PublicText ([string]$excel.Run("$prefix$RunEntry"))
                    $after = Get-Settings $excel
                    $entry.before = $settings
                    $entry.returned = $returned
                    $entry.after = $after
                    $problems = Get-CaseProblems $name $settings $returned $after
                    $entry.result = if ($problems.Count -eq 0) { 'PASS' } else { 'FAIL' }
                    if ($problems.Count -gt 0) { $entry.reason = $problems -join '; ' }
                } catch {
                    $entry.result = 'NOT_RUN'
                    $entry.reason = "The case stopped: $(Get-PublicText $_.Exception.Message)"
                }
                $entries[$name] = $entry
            }
        }

        $steps['cleanup'] = 'PASS'
        try {
            $excel.Calculation = -4105
            $excel.EnableEvents = $true
            $excel.ScreenUpdating = $true
        } catch {
            $steps['cleanup'] = 'FAIL'
            $reasons.Add('cleanup: setting Calculation, EnableEvents and ScreenUpdating back failed.')
        }
        if ($null -ne $workbook) {
            try { $workbook.Close($false) } catch {
                $steps['cleanup'] = 'FAIL'
                $reasons.Add('cleanup: closing the workbook failed.')
            }
        }
        Clear-ComObject $compile
        Clear-ComObject $project
        Clear-ComObject $workbook
    }
} finally {
    if ($null -ne $excel) { try { $excel.Quit() } catch { Write-Warning 'Quitting Excel failed.' } }
    Clear-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
if ($null -eq $excelText) { throw 'Excel could not be started through COM.' }

# 4. The run must leave every byte Git stores unchanged.
$changed = @(Invoke-Git @('status', '--porcelain'))
if ($changed.Count -gt 0) {
    throw "The run changed the worktree, so no record is written: $($changed -join '; ')"
}

# 5. The record
$values = @($steps.Values) + @($entries.Values | ForEach-Object { $_.result })
$result = if (@($values | Where-Object { $_ -ne 'PASS' }).Count -eq 0) { 'PASS' }
          elseif ($values -contains 'FAIL') { 'FAIL' } else { 'NOT_RUN' }
$record = [ordered]@{
    schema         = $Schema
    candidate_sha  = $sha
    recorded_on    = (Get-Date -Format 'yyyy-MM-dd')
    worktree_clean = $true
    host           = [ordered]@{ os = $os; excel = $excelText; bitness = $bitness }
    fingerprints   = $fingerprints
    fixture        = $Fixture
    steps          = $steps
    cases          = @($entries.Values)
    result         = $result
}
if ($result -ne 'PASS') {
    $failed = @($entries.Values | Where-Object { $_.result -ne 'PASS' } | ForEach-Object { $_.case })
    $parts = @($reasons)
    if ($failed.Count -gt 0) { $parts += 'Cases that did not pass: ' + ($failed -join ', ') + '.' }
    $record.reason = if ($parts.Count -gt 0) { $parts -join ' ' } else { 'A step did not pass.' }
}
$json = (ConvertTo-Json -InputObject $record -Depth 6) -replace "`r`n", "`n"
$folder = Join-Path $script:Root 'tests\evidence\operation'
if (-not (Test-Path $folder)) { [void](New-Item -ItemType Directory -Path $folder) }
$path = Join-Path $script:Root "tests\evidence\operation\$sha.json"
[IO.File]::WriteAllText($path, $json + "`n", (New-Object Text.UTF8Encoding $false))

$rule = '-' * 70
Write-Host $rule
Write-Host 'K-NSFR operation and cleanup on the supported host'
Write-Host "Commit: $sha"
Write-Host (($steps.Keys | ForEach-Object { "$_ $($steps[$_])" }) -join ', ')
foreach ($entry in $entries.Values) {
    Write-Host ('{0,-30} {1}' -f $entry.case, $entry.result)
    if ($entry.Contains('returned')) {
        Write-Host "    returned: $($entry.returned)"
        Write-Host "    after:    $(Format-Settings $entry.after)"
    }
    if ($entry.Contains('reason')) { Write-Host "    $($entry.reason)" }
}
Write-Host "Result: $result"
if ($record.Contains('reason')) { Write-Host "Reason: $($record.reason)" }
Write-Host $rule
Write-Host "Record written to tests\evidence\operation\$sha.json"

$validation = Invoke-Python @('tools/check_host_evidence.py')
Write-Host $validation.Text
if ($result -ne 'PASS') {
    Write-Warning 'The run did not pass: do not propose the record as evidence of the rule.'
} elseif ($validation.Code -ne 0) {
    Write-Warning 'The host-evidence gate rejects the record: do not propose it until the findings above are fixed.'
} else {
    Write-Host 'Propose the record in a pull request that adds only the record.'
}

if ($Keep) {
    Write-Host "Staging folder kept: $script:Staging"
} else {
    Remove-Item -Path $script:Staging -Recurse -Force
}
if ($result -ne 'PASS' -or $validation.Code -ne 0) { exit 1 }
