<#
.SYNOPSIS
    Builds RdpClientVB6 with the local VB6 compiler and runs the
    headless self-tests (/selftest).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\build.ps1
    powershell -ExecutionPolicy Bypass -File .\build.ps1 -Run
#>
param(
    [string]$Project = "RdpClientVB6.vbp",
    [string]$Vb6 = $env:VB6,
    [int]$TimeoutSeconds = 300,
    [switch]$SkipTests,
    [switch]$Run
)

$ErrorActionPreference = "Stop"

$root = $PSScriptRoot
& (Join-Path $root 'make-tlb.ps1')
# Locate the VB6 compiler from -Vb6, %VB6%, %VB6EXE%, the standard
# installation path, or a nearby development layout.
$vb6 = $null
$pf86 = ${env:ProgramFiles(x86)}
$candidates = @(
    $Vb6,
    $env:VB6EXE,
    $(if ($pf86) { Join-Path $pf86 "Microsoft Visual Studio\VB98\VB6.EXE" }),
    (Join-Path (Split-Path -Parent $root) "vb6_ide\VB6.EXE"),
    (Join-Path $root "..\..\Tools\vb6\VB6.EXE"),
    (Join-Path $root "..\..\..\tools\vb98\VB6.EXE")
)
foreach ($c in $candidates) {
    if ($c -and (Test-Path $c)) { $vb6 = (Resolve-Path $c).Path; break }
}
if (-not $vb6) { throw "VB6 compiler not found (set VB6 or pass -Vb6; looked in: $($candidates -join '; '))" }

$vbp = Join-Path $root $Project
if (-not (Test-Path $vbp)) { throw "Project not found: $vbp" }

$exe = Join-Path $root ([IO.Path]::GetFileNameWithoutExtension($Project) + ".exe")
$debugExe = Join-Path $root ([IO.Path]::GetFileNameWithoutExtension($Project) + "Debug.exe")
$debugVbp = Join-Path $root "_RdpClientVB6Debug.vbp"
$buildLog = Join-Path $root "build.log"
$debugBuildLog = Join-Path $root "build_debug.log"
$testLog = Join-Path $root "test.log"

function Normalize-Sources {
    param([string]$Dir)
    Get-ChildItem -Path (Join-Path $Dir '*') -File -Include *.bas, *.cls, *.frm, *.ctl, *.vbp, *.vbg |
        ForEach-Object {
            $text = [IO.File]::ReadAllText($_.FullName)
            $text = $text.Replace("`r`n", "`n").Replace("`r", "`n").Replace("`n", "`r`n")
            [IO.File]::WriteAllText($_.FullName, $text, [Text.Encoding]::Default)
        }
}

Normalize-Sources -Dir $root

# The project is Unicode end to end: no ANSI Win32 aliases and no VB6 file/path
# intrinsics (they silently use the ANSI code page and can corrupt Unicode
# names).  Comment lines are ignored.
$ansiPatterns = @(
    'Alias\s+"[^"]*A"',
    '\bDir\$',
    '\bEnviron\$',
    '\bCommand\$',
    '\bFileLen\s*\(',
    '\bGetAttr\s*\(',
    '\bFileDateTime\s*\(',
    '\bMkDir\s',
    '\bRmDir\s',
    '\bKill\s',
    '\bSavePicture\b',
    '\bLOF\s*\(',
    'Open\s+.*\s+For\s',
    'Print\s+#',
    'Put\s+#',
    'Get\s+#'
)
$ansiHits = New-Object System.Collections.Generic.List[string]
Get-ChildItem -Path $root -File -Include *.bas, *.frm | ForEach-Object {
    $file = $_.FullName
    $lineNo = 0
    foreach ($line in [IO.File]::ReadAllLines($file)) {
        $lineNo++
        if ($line.TrimStart().StartsWith("'")) { continue }
        foreach ($pattern in $ansiPatterns) {
            if ($line -match $pattern) {
                $ansiHits.Add("$($_.Name):$($lineNo): $($line.Trim())")
                break
            }
        }
    }
}
if ($ansiHits.Count -gt 0) {
    Write-Host "ANSI API/intrinsic found:"
    $ansiHits | ForEach-Object { Write-Host "  $_" }
    throw "ANSI API/intrinsic found ($($ansiHits.Count) line(s)); use the W helpers in modWin32.bas."
}

$badLibs = New-Object System.Collections.Generic.List[string]
Get-ChildItem -Path $root -File -Include *.bas, *.frm | ForEach-Object {
    $file = $_.FullName
    $lineNo = 0
    foreach ($line in [IO.File]::ReadAllLines($file)) {
        $lineNo++
        if ($line.TrimStart().StartsWith("'")) { continue }
        if ($line -match '^\s*(Public\s+|Private\s+)?Declare\b' -and $line -notmatch 'Lib\s+"[^"]+\.dll"') {
            $badLibs.Add("$($_.Name):$($lineNo): $($line.Trim())")
        }
    }
}
if ($badLibs.Count -gt 0) {
    Write-Host "Declare without .dll Lib found:"
    $badLibs | ForEach-Object { Write-Host "  $_" }
    throw "Declare without .dll Lib found ($($badLibs.Count) line(s))."
}

Get-Process RdpClientVB6, RdpClientVB6Debug, VB6 -ErrorAction SilentlyContinue | Stop-Process -Force
Remove-Item $buildLog, $debugBuildLog, $exe, $debugExe, $testLog, $debugVbp -ErrorAction SilentlyContinue
Get-ChildItem $root -Filter *.OBJ -ErrorAction SilentlyContinue | Remove-Item -Force

function Invoke-Vb6Make {
    param([string]$ProjectPath, [string]$LogPath, [string]$OutExe)
    $argLine = '/MAKE "' + $ProjectPath + '" /OUT "' + $LogPath + '"'
    $proc = Start-Process -FilePath $vb6 -ArgumentList $argLine -PassThru
    if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) {
        try { $proc.Kill() } catch { }
        throw "VB6 did not finish within $TimeoutSeconds seconds."
    }
    if (Test-Path $LogPath) { Get-Content $LogPath | Write-Host }
    $text = ""
    if (Test-Path $LogPath) { $text = Get-Content $LogPath -Raw }
    if ($text -notmatch "succeeded" -or -not (Test-Path $OutExe)) {
        throw "Build failed. See $LogPath"
    }
    Get-ChildItem $root -Filter *.OBJ -ErrorAction SilentlyContinue | Remove-Item -Force
}

# 1. Debug build: full CLI, probes, self-tests and debug logging.
$vbpText = Get-Content $vbp -Raw
if ($vbpText -notmatch 'CondComp="DEBUG_BUILD = 0(?:\s*:\s*NO_TYPELIB = 0)?"') {
    throw 'RdpClientVB6.vbp is missing CondComp="DEBUG_BUILD = 0 : NO_TYPELIB = 0".'
}
$debugText = $vbpText -replace 'CondComp="DEBUG_BUILD = 0', 'CondComp="DEBUG_BUILD = 1'
$debugText = $debugText -replace 'ExeName32="RdpClientVB6\.exe"', 'ExeName32="RdpClientVB6Debug.exe"'
Set-Content -Path $debugVbp -Value $debugText -Encoding ASCII
Invoke-Vb6Make -ProjectPath $debugVbp -LogPath $debugBuildLog -OutExe $debugExe
Remove-Item $debugVbp -ErrorAction SilentlyContinue
Write-Host "Debug build succeeded: $debugExe"

if (-not $SkipTests) {
    $test = Start-Process -FilePath $debugExe -ArgumentList "/selftest" -Wait -PassThru
    if (Test-Path $testLog) {
        Get-Content $testLog | Write-Host
        if ((Get-Content $testLog -Raw) -notmatch "RESULT: PASS") {
            throw "Self-tests failed. See $testLog"
        }
    } else {
        throw "No test.log produced; /selftest did not run."
    }
}

# 2. Release build: DEBUG_BUILD = 0, no CLI/debug/test code.
Invoke-Vb6Make -ProjectPath $vbp -LogPath $buildLog -OutExe $exe
Write-Host "Build succeeded: $exe"

if ($Run) {
    Start-Process -FilePath $exe | Out-Null
}
