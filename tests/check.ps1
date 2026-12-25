param([switch]$Excel)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$scriptFile = Join-Path $root 'FortiNet-Address.ps1'
$csv = Join-Path $root 'examples/addresses.csv'
$expected = (Get-Content (Join-Path $root 'examples/expected.txt') -Raw).Trim().Replace("$( [char]13 )",'')
$temp = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $temp
function Assert-Example([string]$Actual) {
    if ($Actual.Trim().Replace("$( [char]13 )",'') -cne $expected) { throw 'Example mismatch' }
}
function Assert-Rejected([scriptblock]$Run) {
    try { & $Run } catch { return }
    throw 'Unexpected success'
}
try {
    Assert-Example (& $scriptFile $csv demo-sites)
    $out = Join-Path $temp 'output.txt'
    & $scriptFile $csv demo-sites $out
    Assert-Rejected { & $scriptFile $csv other $out }
    Assert-Example (Get-Content $out -Raw)
    Assert-Rejected { & $scriptFile $csv 'invalid group' }
    Assert-Rejected { & $scriptFile $csv DEMO-net }
    $inputFile = Join-Path $temp 'invalid.csv'
    $badOutput = Join-Path $temp 'invalid.txt'
    $header = 'Name,IPAddress,SubnetMask'
    $good = 'one,192.0.2.0,255.255.255.0'
    foreach ($bad in @('ONE,192.0.2.1,255.255.255.255','a,256.0.0.1,255.255.255.255',
        'a,192.0.2.1,255.255.255.0','a,192.0.2.0,255.0.255.0','a,1.2.3,255.255.255.0',
        'a;end,192.0.2.0,255.255.255.0','a,b','a,b,c,d',',192.0.2.0,255.255.255.0')) {
        Set-Content $inputFile -Value @($header,$good,$bad)
        Assert-Rejected { & $scriptFile $inputFile demo $badOutput }
        if (Test-Path $badOutput) { throw 'Partial output' }
    }
    Set-Content $inputFile $header
    Assert-Rejected { & $scriptFile $inputFile demo }
    Set-Content $inputFile -Value @('A,B,C',$good)
    Assert-Rejected { & $scriptFile $inputFile demo }
    'CSV example, file protection and negative tests passed'
    if ($Excel) {
        $xlsx = Join-Path $temp 'test.xlsx'
        $app = New-Object -ComObject Excel.Application
        try {
            $book = $app.Workbooks.Add()
            $sheet = $book.Worksheets.Item(1)
            $sheet.Range('A1:C3').NumberFormat = '@'
            $r = 0
            foreach ($line in Get-Content $csv) {
                $r++
                $col = 0
                foreach ($v in $line.Split(',')) { $col++; $sheet.Cells.Item($r,$col).Value2 = $v }
            }
            $book.SaveAs($xlsx,51)
        } finally {
            if ($book) { $book.Close($false) }
            $app.Quit()
        }
        Assert-Example (& $scriptFile $xlsx demo-sites)
        'Excel example passed'
    }
} finally {
    foreach ($item in @('output.txt','invalid.csv','invalid.txt','test.xlsx')) {
        $path = Join-Path $temp $item
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
    }
    [IO.Directory]::Delete($temp)
}
