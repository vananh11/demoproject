# Runs scenarios.txt against Excel (COM) and writes a dump in the same format as SpillPivotProbe.cs.
# Usage: powershell -File excel_probe.ps1 <scenarios.txt> <out.txt> [saveDir]
param([string]$Scenarios, [string]$Out, [string]$SaveDir)

$errNames = @{ 2000='#NULL!'; 2007='#DIV/0!'; 2015='#VALUE!'; 2023='#REF!'; 2029='#NAME?'; 2036='#NUM!';
               2042='#N/A'; 2043='#GETTING_DATA'; 2045='#SPILL!'; 2047='#BLOCKED!'; 2048='#UNKNOWN!'; 2049='#FIELD!'; 2050='#CALC!' }
function Fmt($v) {
  if ($null -eq $v) { return '.' }
  if ($v -is [string]) { if ($v.Length -eq 0) { return '.' } else { return $v } }
  if ($v -is [double]) { return $v.ToString('R', [Globalization.CultureInfo]::InvariantCulture) }
  if ($v -is [bool]) { if ($v) { return 'TRUE' } else { return 'FALSE' } }
  if ($v -is [int]) { $code = $v + 2146828288; if ($errNames.ContainsKey($code)) { return $errNames[$code] } ; return "$v" }
  return "$v<$($v.GetType().Name)>"
}
function ParseCell([string]$a) {
  $m = [regex]::Match($a, '^([A-Za-z]+)(\d+)$'); $col = 0
  foreach ($ch in $m.Groups[1].Value.ToUpper().ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
  return @([int]$m.Groups[2].Value, $col)
}

$scen = @(); $cur = $null
foreach ($raw in Get-Content $Scenarios) {
  $line = $raw.Trim()
  if ($line.Length -eq 0 -or $line.StartsWith('#')) { continue }
  if ($line.StartsWith('@ ')) { $cur = @{ Name = $line.Substring(2); Steps = New-Object System.Collections.ArrayList }; $scen += $cur }
  else { [void]$cur.Steps.Add($line) }
}

$sb = New-Object System.Text.StringBuilder
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  foreach ($s in $scen) {
    [void]$sb.AppendLine("@ " + $s.Name)
    $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $pt = $null
    foreach ($step in $s.Steps) {
      $parts = $step.Split(' ', 2); $cmd = $parts[0]; $arg = if ($parts.Length -gt 1) { $parts[1] } else { '' }
      try {
        switch ($cmd) {
          'data' {
            $d = @(@('Order no.','Product','Country','Seller','Amount','Rating','Prices'),
                   @(1001,'Apples','USA','Anna',250,0.25,6), @(1002,'Oranges','USA','John',120,0.05,8),
                   @(1003,'Bananas','Canada','John',157,0.14,3.5), @(1004,'Grapes','USA','Sarah',150,0.27,5),
                   @(1005,'Apples','Mexico','Carlos',270,0.10,1.8))
            $arr = New-Object 'object[,]' 6,7
            for ($r = 0; $r -lt 6; $r++) { for ($c = 0; $c -lt 7; $c++) { $arr[$r,$c] = $d[$r][$c] } }
            $ws.Range('A1:G6').Value2 = $arr
          }
          'set' { $a = $arg.Split(' ', 2); $n = 0.0
                  if ([double]::TryParse($a[1], [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { $ws.Range($a[0]).Value2 = $n } else { $ws.Range($a[0]).Value2 = $a[1] } }
          'f2' { $a = $arg.Split(' ', 2); $ws.Range($a[0]).Formula2 = $a[1] }
          'use' { $pt = $ws.PivotTables($arg) }
          'clear' { [void]$ws.Range($arg).ClearContents() }
          { $_ -in 'pivot','pivotsrc','pivotn' } {
            $a = $arg.Split(' '); $i = 0
            if ($cmd -eq 'pivotn') { $i = 1 }
            $src = if ($cmd -eq 'pivotsrc') { $a[$i++] } else { 'A1:G6' }
            $dest = $a[$i++]; $rowF = $a[$i++]; $dataF = $a[$i++]
            # string source (an 'if' expression would enumerate a Range object into its cells)
            $srcRef = "Sheet1!$src"
            # version 5 = xlPivotTableVersion15 (Excel 2013+); 8 is rejected by Excel 2019
            $pc = $wb.PivotCaches().Create(1, $srcRef, 5)
            $ptName = if ($cmd -eq 'pivotn') { $a[0] } else { 'PT1' }
            $pt = $pc.CreatePivotTable($ws.Range($dest), $ptName, $true, 5)
            $pt.PivotFields($rowF).Orientation = 1
            [void]$pt.AddDataField($pt.PivotFields($dataF), "Sum of $dataF", -4157)
          }
          'orient' { $a = $arg.Split(' '); $o = @{ Row = 1; Column = 2; Page = 3; Hidden = 0 }[$a[1]]; $pt.PivotFields($a[0]).Orientation = $o }
          'hide' { $a = $arg.Split(' '); $pt.PivotFields($a[0]).PivotItems($a[1]).Visible = $false }
          'rowgrand' { $pt.RowGrand = ($arg -eq 'on') }
          'colgrand' { $pt.ColumnGrand = ($arg -eq 'on') }
          'refresh' { [void]$pt.PivotCache().Refresh() }
          'calc' { $xl.CalculateFull() }
          'move' { $rc = ParseCell $arg; $pt.Location = "Sheet1!R$($rc[0])C$($rc[1])" }
          'clearpivot' { [void]$pt.TableRange2.Clear() }
          'ranges' { [void]$sb.AppendLine("  ranges: TR1=$($pt.TableRange1.Address($false,$false)) TR2=$($pt.TableRange2.Address($false,$false))") }
          'fx' { $c = $ws.Range($arg); [void]$sb.AppendLine("  fx ${arg}: formula2=[$($c.Formula2.TrimStart('='))] value=$(Fmt $c.Value2) hasSpill=$($c.HasSpill)") }
          'dump' {
            [void]$sb.AppendLine("  dump $arg")
            $rg = $ws.Range($arg); $r1 = $rg.Row; $c1 = $rg.Column
            for ($r = 0; $r -lt $rg.Rows.Count; $r++) {
              $cells = @(); for ($c = 0; $c -lt $rg.Columns.Count; $c++) { $cells += (Fmt $ws.Cells.Item($r1 + $r, $c1 + $c).Value2) }
              [void]$sb.AppendLine(("    {0,3}: " -f ($r1 + $r)) + ($cells -join ' | '))
            }
          }
          'save' { if ($SaveDir) { $wb.SaveAs((Join-Path $SaveDir $arg), 51) } }
          default { [void]$sb.AppendLine("  ? unknown command $step") }
        }
      } catch {
        [void]$sb.AppendLine("  ! $step -> $($_.Exception.Message.Split([char]10)[0].Trim())")
      }
    }
    [void]$sb.AppendLine()
    $wb.Close($false)
  }
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
[IO.File]::WriteAllText($Out, $sb.ToString())
