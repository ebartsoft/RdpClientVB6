param(
    [string]$Midl = ''
)
$ErrorActionPreference = 'Stop'

$d = $PSScriptRoot
$idl = Join-Path $d 'RdpWin32Api.idl'
$tlb = Join-Path $d 'RdpWin32Api.tlb'

$pathMidl = ''
$midlCmd = Get-Command midl.exe -ErrorAction SilentlyContinue
if ($midlCmd) { $pathMidl = $midlCmd.Source }

$cands = @(
    $Midl,
    $env:MIDL,
    $pathMidl,
    (Join-Path $d '..\..\..\tools\midl\midl.exe'),
    (Join-Path $d '..\..\tools\midl\midl.exe')
)
$midl = $null
foreach ($c in $cands) {
    if ($c -and (Test-Path $c)) { $midl = (Resolve-Path $c).Path; break }
}
if (-not $midl) { throw 'midl.exe not found (set %MIDL% or pass -Midl).' }

$out = Join-Path $env:TEMP 'rdpclient_tlb'
New-Item -ItemType Directory -Force -Path $out | Out-Null
$inc = Split-Path -Parent $midl

& $midl /nologo /no_cpp /env win32 /pack 4 /I $inc /out $out /tlb $tlb $idl
if ($LASTEXITCODE -ne 0 -or -not (Test-Path $tlb)) {
    throw 'MIDL failed to produce RdpWin32Api.tlb'
}
Write-Host ("TLB OK: " + $tlb)
