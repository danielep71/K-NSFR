<#
.SYNOPSIS
    Run the registered numerical fixtures with the engine on the supported
    host and write their host evidence record.

.DESCRIPTION
    Runs every fixture of tests/fixtures/ through the engine in Excel and
    compares the result with the fixture's expected result
    (docs/validation/VALIDATION.md, running a fixture):

    1. checks that the worktree is clean and takes the commit SHA;
    2. takes the SHA-256 of the template, src/manifest.txt, every file it
       lists, .gitattributes, tools/build_template.py,
       tools/build_fixture_workbook.py and every file under tests/fixtures/,
       over the bytes stored in Git, and reads the Windows and Excel
       versions, builds and bitness;
    3. for each fixture, in a staging folder outside the repository:
       - build: tools/build_fixture_workbook.py writes the fixture into the
         template;
       - import: Excel opens it, saves it as .xlsm and imports CR LF copies
         of every component of src/manifest.txt;
       - compile: Debug > Compile VBAProject;
       - run: NSFR_Host_Main.RunNSFR_Silent, then the values it wrote on
         Results: available and required stable funding with eight
         decimals, the ratio with six, and the positions accepted, rejected
         and derivative rows not booked;
       - compare: the run must be VALID and REFERENCE with no error or
         warning, accept every position, and give the expected totals and
         ratio as the fixture writes them;
       - cleanup: the workbook is closed without saving;
    4. quits Excel and checks that the worktree is still clean;
    5. writes tests/evidence/fixtures/<SHA>.json, validates it with
       tools/check_host_evidence.py, prints a summary and removes the
       staging folder unless -Keep is given. The script exits with 1 when a
       fixture did not pass or the gate rejects the record.

    Excel writes each total to a worksheet cell, which holds 15 significant
    digits: a total with more cannot be compared exactly and fails.

    You need Python 3 with XlsxWriter, which writes the fixture workbooks.
    Importing modules needs Excel's "Trust access to the VBA project object
    model". The script never changes that setting or any other Trust Center
    or macro setting: when the access is off, it stops before the first
    fixture and writes no record.

    This Source Code Form is subject to the terms of the Mozilla Public
    License, v. 2.0. If a copy of the MPL was not distributed with this
    file, You can obtain one at https://mozilla.org/MPL/2.0/.

.PARAMETER Hidden
    Hide the Excel window during the run.

.PARAMETER Keep
    Keep the staging folder with the fixture workbooks.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tools\host\Test-NSFR-Fixtures.ps1
#>
[CmdletBinding()]
param(
    [switch]$Hidden,
    [switch]$Keep
)

Set-StrictMode -Version 3
$ErrorActionPreference = 'Stop'

$Schema = 'k-nsfr-fixture-evidence/1'
$CompileControlId = 578     # Debug > Compile VBAProject in the Visual Basic Editor
$MacroEnabledFormat = 52    # xlOpenXMLWorkbookMacroEnabled
$RunEntry = 'NSFR_Host_Main.RunNSFR_Silent'
$CleanRun = '^OK: VALID \| REFERENCE \| errors 0, warnings 0 \|'
$Invariant = [Globalization.CultureInfo]::InvariantCulture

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

function Format-Fixed {
    # A worksheet number with the given decimals, as the fixture writes it; text stays text.
    param($Value, [int]$Places)
    if ($Value -is [double]) { return ([decimal]$Value).ToString("F$Places", $script:Invariant) }
    return [string]$Value
}

function Get-ComparisonProblems {
    # Why the observed values differ from the fixture's expected result.
    param($Observed, $Fixture, [int]$Positions)
    $expected = $Fixture.expected
    if ($expected.status -ne 'ok' -or @($expected.diagnostics).Count -gt 0) {
        return ,@('only a fixture expected ok without diagnostics can be compared')
    }
    $problems = New-Object System.Collections.Generic.List[string]
    if ($Observed.outcome -notmatch $CleanRun) { $problems.Add("the run reported '$($Observed.outcome)'") }
    foreach ($key in 'available_stable_funding', 'required_stable_funding', 'ratio') {
        if ($Observed[$key] -cne [string]$expected.$key) {
            $problems.Add("$key $($Observed[$key]), expected $($expected.$key)")
        }
    }
    if ($Observed.accepted -ne $Positions -or $Observed.rejected -ne 0 -or $Observed.unbooked -ne 0) {
        $problems.Add(("accepted, rejected, not booked {0}, {1}, {2}, expected {3}, 0, 0" -f
                       $Observed.accepted, $Observed.rejected, $Observed.unbooked, $Positions))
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
$folders = @($fixtureFiles | Where-Object { $_ -like 'tests/fixtures/*/fixture.json' } |
             ForEach-Object { $_.Substring(0, $_.Length - '/fixture.json'.Length) })
if ($folders.Count -eq 0) { throw 'No fixture is registered under tests/fixtures/.' }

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
    throw ('Python 3 with XlsxWriter is needed to write the fixture workbooks: install it, ' +
           'for example with the lock of tools/requirements-quality-ci.txt, then run the script again.')
}

# 3. Each fixture: build, import, compile, run, compare and cleanup
$script:Staging = Join-Path ([IO.Path]::GetTempPath()) "k-nsfr-fixtures-$($sha.Substring(0, 12))"
if (Test-Path $script:Staging) { Remove-Item -Path $script:Staging -Recurse -Force }
[void](New-Item -ItemType Directory -Path (Join-Path $script:Staging 'modules'))
$copies = foreach ($module in $modules) {
    $copy = Join-Path $script:Staging ('modules\' + [IO.Path]::GetFileName($module))
    ConvertTo-CrLfCopy (Join-Path $script:Root $module) $copy
    $copy
}

$entries = New-Object System.Collections.Generic.List[object]
$excelText = $null
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excelText = '{0} ({1}), Version {2} (Build {3} Click-to-Run)' -f $product, $products, $excel.Version, $build
    $excel.Visible = -not $Hidden
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    # The access to the VBA project, checked once before any fixture.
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

    foreach ($folder in $folders) {
        $fixture = Get-Content -Raw -Path (Join-Path $script:Root "$folder\fixture.json") | ConvertFrom-Json
        $positions = @(Import-Csv -Path (Join-Path $script:Root "$folder\$($fixture.inputs.positions)")).Count
        $steps = [ordered]@{ build = 'NOT_RUN'; import = 'NOT_RUN'; compile = 'NOT_RUN';
                             run = 'NOT_RUN'; compare = 'NOT_RUN'; cleanup = 'NOT_RUN' }
        $reasons = New-Object System.Collections.Generic.List[string]
        $observed = $null
        $name = Split-Path $folder -Leaf
        $book = Join-Path $script:Staging "$name.xlsx"
        $built = Invoke-Python @('tools/build_fixture_workbook.py', $folder, $book)
        $steps['build'] = if ($built.Code -eq 0) { 'PASS' } else { 'FAIL' }
        if ($built.Code -ne 0) { $reasons.Add("build: $(Get-PublicText $built.Text)") }

        $workbook = $null
        $project = $null
        $compile = $null
        $step = 'import'
        if ($steps['build'] -eq 'PASS') {
            try {
                $workbook = $excel.Workbooks.Open($book)
                $workbook.SaveAs((Join-Path $script:Staging "$name.xlsm"), $MacroEnabledFormat)
                $project = $workbook.VBProject
                foreach ($copy in $copies) { [void]$project.VBComponents.Import($copy) }
                $steps['import'] = 'PASS'

                $step = 'compile'
                $excel.VBE.ActiveVBProject = $project
                $compile = $excel.VBE.CommandBars.FindControl([Reflection.Missing]::Value, $CompileControlId)
                if ($compile.Enabled) { [void]$compile.Execute() }
                $steps['compile'] = if ($compile.Enabled) { 'FAIL' } else { 'PASS' }
                if ($steps['compile'] -ne 'PASS') { $reasons.Add('compile: the project does not compile.') }

                if ($steps['compile'] -eq 'PASS') {
                    $step = 'run'
                    $outcome = [string]$excel.Run("'$($workbook.Name)'!$RunEntry")
                    if ($outcome.StartsWith('OK:')) {
                        $cells = $workbook.Names.Item('resValues').RefersToRange
                        $observed = [ordered]@{
                            outcome                  = Get-PublicText $outcome
                            available_stable_funding = Format-Fixed $cells.Item(5, 1).Value2 8
                            required_stable_funding  = Format-Fixed $cells.Item(6, 1).Value2 8
                            ratio                    = Format-Fixed $cells.Item(7, 1).Value2 6
                            accepted                 = [int]$cells.Item(8, 1).Value2
                            rejected                 = [int]$cells.Item(9, 1).Value2
                            unbooked                 = [int]$cells.Item(10, 1).Value2
                        }
                        Clear-ComObject $cells
                        $steps['run'] = 'PASS'
                        $step = 'compare'
                        $problems = Get-ComparisonProblems $observed $fixture $positions
                        $steps['compare'] = if ($problems.Count -eq 0) { 'PASS' } else { 'FAIL' }
                        foreach ($problem in $problems) { $reasons.Add("compare: $problem") }
                    } else {
                        $steps['run'] = 'FAIL'
                        $reasons.Add("run: $(Get-PublicText $outcome)")
                    }
                }
            } catch {
                $steps[$step] = 'FAIL'
                $reasons.Add("${step}: $(Get-PublicText $_.Exception.Message)")
            } finally {
                $steps['cleanup'] = 'PASS'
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
        }

        $values = @($steps.Values)
        $result = if (@($values | Where-Object { $_ -ne 'PASS' }).Count -eq 0) { 'PASS' }
                  elseif ($values -contains 'FAIL') { 'FAIL' } else { 'NOT_RUN' }
        $entry = [ordered]@{ fixture_id = [string]$fixture.fixture_id; folder = $folder; steps = $steps }
        if ($null -ne $observed) { $entry.observed = $observed }
        $entry.result = $result
        if ($result -ne 'PASS') {
            $entry.reason = if ($reasons.Count -gt 0) { $reasons -join ' ' } else { 'A step did not pass.' }
        }
        $entries.Add($entry)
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
$results = @($entries | ForEach-Object { $_.result })
$result = if (@($results | Where-Object { $_ -ne 'PASS' }).Count -eq 0) { 'PASS' }
          elseif ($results -contains 'FAIL') { 'FAIL' } else { 'NOT_RUN' }
$record = [ordered]@{
    schema         = $Schema
    candidate_sha  = $sha
    recorded_on    = (Get-Date -Format 'yyyy-MM-dd')
    worktree_clean = $true
    host           = [ordered]@{ os = $os; excel = $excelText; bitness = $bitness }
    fingerprints   = $fingerprints
    fixtures       = $entries.ToArray()
    result         = $result
}
if ($result -ne 'PASS') {
    $record.reason = 'A fixture did not pass: ' + (@($entries | Where-Object { $_.result -ne 'PASS' } |
                                                     ForEach-Object { $_.fixture_id }) -join ', ') + '.'
}
$json = (ConvertTo-Json -InputObject $record -Depth 6) -replace "`r`n", "`n"
$folder = Join-Path $script:Root 'tests\evidence\fixtures'
if (-not (Test-Path $folder)) { [void](New-Item -ItemType Directory -Path $folder) }
$path = Join-Path $script:Root "tests\evidence\fixtures\$sha.json"
[IO.File]::WriteAllText($path, $json + "`n", (New-Object Text.UTF8Encoding $false))

$rule = '-' * 70
Write-Host $rule
Write-Host 'K-NSFR registered fixtures on the supported host'
Write-Host "Commit: $sha"
foreach ($entry in $entries) {
    Write-Host ('{0,-8} {1,-8} {2}' -f $entry.fixture_id, $entry.result,
                (($entry.steps.Keys | ForEach-Object { "$_ $($entry.steps[$_])" }) -join ', '))
    if ($entry.Contains('observed')) {
        Write-Host ('         ASF {0}, RSF {1}, ratio {2}' -f $entry.observed.available_stable_funding,
                    $entry.observed.required_stable_funding, $entry.observed.ratio)
    }
    if ($entry.Contains('reason')) { Write-Host "         $($entry.reason)" }
}
Write-Host "Result: $result"
Write-Host $rule
Write-Host "Record written to tests\evidence\fixtures\$sha.json"

$validation = Invoke-Python @('tools/check_host_evidence.py')
Write-Host $validation.Text
if ($validation.Code -eq 0) {
    Write-Host 'Propose the record in a pull request that adds only the record.'
} else {
    Write-Warning 'The host-evidence gate rejects the record: do not propose it until the findings above are fixed.'
}

if ($Keep) {
    Write-Host "Staging folder kept: $script:Staging"
} else {
    Remove-Item -Path $script:Staging -Recurse -Force
}
if ($result -ne 'PASS' -or $validation.Code -ne 0) { exit 1 }
