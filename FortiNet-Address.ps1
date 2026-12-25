# SPDX-License-Identifier: GPL-3.0-only
# Copyright (C) 2024-2026 Imakishankr
# This program comes without any warranty. See LICENSE.
#Requires -Version 7.2
<#
.SYNOPSIS
Generate FortiGate CLI text from a CSV or Excel address list.
.EXAMPLE
./FortiNet-Address.ps1 -InputPath ./examples/addresses.csv -GroupName demo-sites
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$InputPath,
    [Parameter(Mandatory)][string]$GroupName,
    [string]$OutputPath
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Read-AddressWorkbook([string]$Path) {
    if (-not $IsWindows) { throw 'Excel input requires Windows and Excel. Use CSV instead.' }
    $app = $books = $book = $sheets = $sheet = $range = $null
    try {
        $app = New-Object -ComObject Excel.Application
        $app.AutomationSecurity = 3
        $app.DisplayAlerts = $false
        $books = $app.Workbooks
        $book = $books.Open($Path, 0, $true)
        $sheets = $book.Worksheets
        $sheet = $sheets.Item(1)
        $range = $sheet.UsedRange
        $values = $range.Value2
        if ($range.Row -ne 1 -or $range.Column -ne 1 -or $values -isnot [array] -or
            $values.GetLength(1) -ne 3 -or
            "$($values[1,1]),$($values[1,2]),$($values[1,3])" -ne 'Name,IPAddress,SubnetMask') {
            throw 'Expected Name, IPAddress, SubnetMask in A1:C1.'
        }
        for ($i = 2; $i -le $values.GetLength(0); $i++) {
            [pscustomobject]@{Name=$values[$i,1]; IPAddress=$values[$i,2]; SubnetMask=$values[$i,3]}
        }
    } finally {
        try { if ($book) { $book.Close($false) } }
        finally {
            if ($app) { $app.Quit() }
            foreach ($obj in @($range,$sheet,$sheets,$book,$books,$app)) {
                if ($null -ne $obj) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }
            }
        }
    }
}

function Test-ObjectName([string]$Value) {
    return $Value -cmatch '\A[A-Za-z0-9][A-Za-z0-9_.-]{0,34}\z'
}

function ConvertTo-Octets([string]$Value, [int]$Row) {
    if ($Value -cnotmatch '\A(?:0|[1-9][0-9]{0,2})(?:\.(?:0|[1-9][0-9]{0,2})){3}\z') {
        throw "Invalid IPv4 address or mask at row $Row."
    }
    $parts = [int[]]($Value.Split('.'))
    if ($parts -gt 255) { throw "Octet outside 0-255 at row $Row." }
    return $parts
}

if (-not (Test-ObjectName $GroupName)) { throw 'Invalid group name.' }
$file = Get-Item -LiteralPath $InputPath
$rows = switch ($file.Extension) {
    '.xlsx' { Read-AddressWorkbook $file.FullName }
    '.csv' {
        $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($file.FullName)
        try {
            $parser.SetDelimiters(',')
            if (($parser.ReadFields() -join ',') -ne 'Name,IPAddress,SubnetMask') { throw 'Invalid CSV header.' }
            while (-not $parser.EndOfData) {
                $fields = $parser.ReadFields()
                if ($fields.Count -ne 3) { throw 'Expected three CSV fields per record.' }
                [pscustomobject]@{Name=$fields[0]; IPAddress=$fields[1]; SubnetMask=$fields[2]}
            }
        } finally { $parser.Dispose() }
    }
    default { throw 'Use a .csv or .xlsx file.' }
}
if (-not $rows) { throw 'No address records found.' }
$names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
[void]$names.Add($GroupName)
$members = [Collections.Generic.List[string]]::new()
$lines = [Collections.Generic.List[string]]::new()
$lines.Add('config firewall address')
$row = 1
foreach ($record in $rows) {
    $row++
    $name = ([string]$record.Name).Trim()
    if (-not (Test-ObjectName $name) -or -not $names.Add($name)) { throw "Invalid or duplicate name at row $row." }
    $ip = ConvertTo-Octets ([string]$record.IPAddress).Trim() $row
    $mask = ConvertTo-Octets ([string]$record.SubnetMask).Trim() $row
    $bits = ($mask | ForEach-Object { [Convert]::ToString($_,2).PadLeft(8,'0') }) -join ''
    if ($bits -match '01') { throw "Noncontiguous mask at row $row." }
    for ($i = 0; $i -lt 4; $i++) {
        if (($ip[$i] -band $mask[$i]) -ne $ip[$i]) { throw "Host bits set at row $row. Use a network address or a host mask." }
    }
    $members.Add('"' + $name + '"')
    $lines.Add('    edit "' + $name + '"')
    $lines.Add('        set type ipmask')
    $lines.Add("        set subnet $($ip -join '.') $($mask -join '.')")
    $lines.Add('    next')
}
$lines.Add('end')
$lines.Add('config firewall addrgrp')
$lines.Add('    edit "' + $GroupName + '"')
$lines.Add('        set member ' + ($members -join ' '))
$lines.Add('    next')
$lines.Add('end')
$text = ($lines -join [Environment]::NewLine) + [Environment]::NewLine
if ($OutputPath) {
    $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    $stream = [IO.File]::Open($target, 'CreateNew', 'Write', 'None')
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes($text)
        $stream.Write($bytes,0,$bytes.Length)
    } finally { $stream.Dispose() }
} else { $text }
