# Check loader-time dependencies, not strings used for optional GetProcAddress calls.
# This is a regression guard for known incompatibilities, not a Win7 runtime test.
param(
    [Parameter(Mandatory=$true)][string]$Executable,
    [ValidateSet('x64','x86')][string]$Architecture = 'x64'
)
$ErrorActionPreference = 'Stop'
[byte[]]$image = [IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Executable).Path)
function Read-U16([int]$Offset) { [BitConverter]::ToUInt16($image,$Offset) }
function Read-U32([int]$Offset) { [BitConverter]::ToUInt32($image,$Offset) }
function Read-Ascii([int]$Offset) {
    $end = $Offset
    while ($end -lt $image.Length -and $image[$end] -ne 0) { $end++ }
    if ($end -ge $image.Length) { throw 'Unterminated PE string.' }
    [Text.Encoding]::ASCII.GetString($image,$Offset,$end-$Offset)
}
if ($image.Length -lt 64 -or (Read-U16 0) -ne 0x5A4D) { throw 'Expected a Windows PE executable.' }
$pe = [int](Read-U32 60)
if ((Read-U32 $pe) -ne 0x4550) { throw 'Invalid PE signature.' }
$machine = Read-U16 ($pe+4)
$expected = if ($Architecture -eq 'x64') { 0x8664 } else { 0x14c }
if ($machine -ne $expected) { throw "PE architecture does not match $Architecture." }
$sectionCount = Read-U16 ($pe+6)
$optionalSize = Read-U16 ($pe+20)
$optional = $pe+24
$magic = Read-U16 $optional
$directory = switch ($magic) { 0x20b { $optional+112 } 0x10b { $optional+96 } default { throw 'Unsupported PE optional header.' } }
$stride = if ($magic -eq 0x20b) { 8 } else { 4 }
$major = Read-U16 ($optional+48)
$minor = Read-U16 ($optional+50)
if ($major -gt 6 -or ($major -eq 6 -and $minor -gt 1)) { throw "Subsystem $major.$minor is newer than Windows 7." }
$sections = @()
for ($index=0; $index -lt $sectionCount; $index++) {
    $offset = $optional+$optionalSize+40*$index
    $sections += [PSCustomObject]@{
        Start = [long](Read-U32 ($offset+12))
        Size = [Math]::Max((Read-U32 ($offset+8)),(Read-U32 ($offset+16)))
        Raw = [long](Read-U32 ($offset+20))
    }
}
function Rva-Offset([long]$Rva) {
    if ($Rva -lt (Read-U32 ($optional+60))) { return [int]$Rva }
    foreach ($section in $sections) {
        if ($Rva -ge $section.Start -and $Rva -lt $section.Start+$section.Size) {
            return [int]($Rva-$section.Start+$section.Raw)
        }
    }
    throw "Unmapped PE RVA $Rva."
}
$blockedSymbols = @('GetSystemTimePreciseAsFileTime','WaitOnAddress','WakeByAddressSingle',
    'WakeByAddressAll','ProcessPrng','GetTempPath2W','GetTempPath2A','SetThreadDescription',
    'GetThreadDescription','CreateFile2','GetOverlappedResultEx','SetThreadInformation','GetThreadInformation')
$blockedDlls = @('bcryptprimitives.dll','api-ms-win-core-synch-l1-2-0.dll')
$errors = @()
$dlls = @()
$symbolCount = 0
$importRva = Read-U32 ($directory+8)
if ($importRva -eq 0) { throw 'Executable has no import directory.' }
$descriptor = Rva-Offset $importRva
while ((Read-U32 ($descriptor+12)) -ne 0) {
    $dll = (Read-Ascii (Rva-Offset (Read-U32 ($descriptor+12)))).ToLowerInvariant()
    $dlls += $dll
    if ($dll -in $blockedDlls -or $dll -match '^(vcruntime|msvcp|concrt|ucrtbase|api-ms-win-crt-)') {
        $errors += "DLL: $dll"
    }
    $table = Read-U32 $descriptor
    if ($table -eq 0) { $table = Read-U32 ($descriptor+16) }
    $thunk = Rva-Offset $table
    while ($true) {
        $value = if ($stride -eq 8) { [BitConverter]::ToUInt64($image,$thunk) } else { Read-U32 $thunk }
        if ($value -eq 0) { break }
        if (($image[$thunk+$stride-1] -band 0x80) -eq 0) {
            $symbol = Read-Ascii ((Rva-Offset (Read-U32 $thunk))+2)
            if ($symbol -in $blockedSymbols) { $errors += "${dll}: $symbol" }
        }
        $symbolCount++
        $thunk += $stride
    }
    $descriptor += 20
}
if ($errors.Count -gt 0) { throw ("Win7 incompatible loader imports:`n"+($errors -join "`n")) }
Write-Output "Win7 import check passed: $Architecture, subsystem $major.$minor, $($dlls.Count) DLLs, $symbolCount imports."
Write-Output ($dlls -join ', ')
