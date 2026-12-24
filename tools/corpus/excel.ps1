# For the sample workbooks (see tools/corpus/run.sh): Excel keeps a copy of each as .xlsx, changes some of the typed-in
# numbers, calculates everything again and writes down what every formula came to.
$rep = Join-Path $out "mkcalc-excel.log"
"start $(Get-Date -Format s)" | Out-File $rep -Encoding utf8
function say($s) { $s | Out-File $rep -Append -Encoding utf8 }
function note($sheet, $row, $col, $v) {
  if ($v -is [double]) { $t = "n"; $s = $v.ToString('R', $inv) }
  elseif ($v -is [bool]) { $t = "b"; $s = if ($v) { "1" } else { "0" } }
  elseif ($v -is [int]) { $t = "e"; $s = [string]$v }
  elseif ($v -eq $null) { $t = "s"; $s = "" }
  else { $t = "s"; $s = clean $v }
  [void]$values.AppendLine("$(clean $sheet)`t$row`t$col`t$t`t$s")
  $script:formulas++
}
function clean($s) { return ([string]$s).Replace("\", "\\").Replace("`t", "\t").Replace("`r", "").Replace("`n", "\n") }
$inv = [Globalization.CultureInfo]::InvariantCulture
$utf8 = New-Object Text.UTF8Encoding($true)     # half a character pair becomes a mark, not a failure
$xl = $null
try {
  $xl = New-Object -ComObject Excel.Application
  $xl.DisplayAlerts = $false
  $xl.AutomationSecurity = 3          # no macros of a downloaded file
  $xl.AskToUpdateLinks = $false
  $xl.EnableEvents = $false
  foreach ($f in Get-ChildItem $in -Filter mkcalc-*.xls*) {
    $name = $f.BaseName
    $local = Join-Path $env:TEMP $f.Name
    Copy-Item $f.FullName $local -Force
    Unblock-File $local
    try {
      try { $wb = $xl.Workbooks.Open($local, 0, $false) }
      catch {
        # a file Excel finds fault with: opened as "repair" does, which drops what it cannot read and keeps the rest
        $m = [Type]::Missing
        $wb = $xl.Workbooks.Open($local, 0, $false, $m, $m, $m, $true, $m, $m, $m, $m, $m, $false, $m, 1)
        say "  $name : opened by repairing"
      }
      $copy = Join-Path $env:TEMP "$name-copy.xlsx"
      if (Test-Path $copy) { Remove-Item $copy }
      $wb.SaveAs($copy, 51)
      Copy-Item $copy (Join-Path $out "$name.xlsx") -Force
      # the typed-in numbers, a couple of dozen of them spread over the workbook
      $found = New-Object System.Collections.ArrayList
      foreach ($ws in $wb.Worksheets) {
        if ($ws.ProtectContents) { continue }
        $u = $ws.UsedRange
        if ($u.Cells.Count -gt 200000) { continue }
        $k = $null
        try { $k = $u.SpecialCells(2, 1) } catch {}
        if ($k) { foreach ($c in $k.Cells) { [void]$found.Add($c); if ($found.Count -gt 4000) { break } } }
      }
      $inputs = New-Object System.Text.StringBuilder
      $every = [Math]::Max(1, [Math]::Floor($found.Count / 30))
      $changed = 0
      for ($i = 0; $i -lt $found.Count; $i += $every) {
        $c = $found[$i]
        try {
          if ($c.MergeCells -and $c.Address(0, 0) -ne $c.MergeArea.Cells.Item(1, 1).Address(0, 0)) { continue }
          $v = [double]$c.Value2
          if ($v -eq [Math]::Floor($v)) { $new = $v + 1 } else { $new = $v * 1.1 }
          $c.Value2 = $new
          [void]$inputs.AppendLine("$(clean $c.Worksheet.Name)`t$($c.Row)`t$($c.Column)`t$($new.ToString('R', $inv))")
          $changed++
        } catch {}
      }
      [IO.File]::WriteAllText((Join-Path $out "$name.inputs.tsv"), $inputs.ToString(), $utf8)
      $xl.CalculateFullRebuild()
      $values = New-Object System.Text.StringBuilder
      $script:formulas = 0
      foreach ($ws in $wb.Worksheets) {
        $u = $ws.UsedRange
        if ($u.Cells.Count -gt 400000) { say "  $name : sheet $($ws.Name) too large to compare"; continue }
        $fa = $u.Formula; $va = $u.Value2
        if ($fa -eq $null -or $va -eq $null) {
          # (some workbooks do not hand over the whole block at once: cell by cell then)
          $k = $null
          try { $k = $u.SpecialCells(-4123) } catch {}
          if ($k) { foreach ($c in $k.Cells) { note $ws.Name $c.Row $c.Column $c.Value2 } }
          continue
        }
        $rows = $u.Rows.Count; $cols = $u.Columns.Count
        for ($r = 1; $r -le $rows; $r++) {
          for ($q = 1; $q -le $cols; $q++) {
            if ($rows -eq 1 -and $cols -eq 1) { $ff = $fa; $v = $va } else { $ff = $fa[$r, $q]; $v = $va[$r, $q] }
            if (([string]$ff).StartsWith("=")) { note $ws.Name ($u.Row + $r - 1) ($u.Column + $q - 1) $v }
          }
        }
      }
      [IO.File]::WriteAllText((Join-Path $out "$name.values.tsv"), $values.ToString(), $utf8)
      say "DONE $name inputs=$changed formulas=$script:formulas"
      $wb.Close($false)
    } catch { say "FAILED $($name): $($_.Exception.Message)"; try { $wb.Close($false) } catch {} }
  }
} catch { say "FAILED: $($_.Exception.Message)" }
finally { if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } }
say "finished $(Get-Date -Format s)"
