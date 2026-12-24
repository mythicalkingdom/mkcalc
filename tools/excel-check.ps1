# Run inside the Windows guest by tools/excel-check.sh (dot-sourced by MKPresent's render-pptx.ps1, which sets $in and $out).
# Opens each mkcalc-*.xlsx in the real Excel, reports what it finds, exports the charts as pictures and saves a copy.
$rep = Join-Path $out "mkcalc-excel.log"
"start $(Get-Date -Format s)" | Out-File $rep -Encoding utf8
function say($s) { $s | Out-File $rep -Append -Encoding utf8 }
$xl = $null
try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $true
  $xl.DisplayAlerts = $false
  say "Excel $($xl.Version) build $($xl.Build)"
  foreach ($f in Get-ChildItem $in -Filter mkcalc-*.xlsx) {
    $local = Join-Path $env:TEMP $f.Name
    Copy-Item $f.FullName $local -Force
    try {
      $wb = $xl.Workbooks.Open($local, 0, $true)
      say "OPENED $($f.Name)"
      foreach ($ws in $wb.Worksheets) {
        foreach ($pt in $ws.PivotTables()) {
          try { [void]$pt.RefreshTable() } catch { say "    refresh: $($_.Exception.Message)" }
          try {
            $r = $pt.TableRange2
            say "  $($ws.Name) pivot '$($pt.Name)' at $($r.Address())"
            foreach ($row in $r.Rows) { say ("    " + (($row.Cells | ForEach-Object { $_.Text }) -join ' | ')) }
          } catch { say "    pivot: $($_.Exception.Message)" }
        }
        $n = 0
        foreach ($co in $ws.ChartObjects()) {
          $n++
          $c = $co.Chart
          $title = ""; if ($c.HasTitle) { $title = $c.ChartTitle.Text }
          $line = "  $($ws.Name) chart $n type=$($c.ChartType) '$title'"
          try {
            foreach ($s in $c.SeriesCollection()) {
              $tr = ""; try { foreach ($t in $s.Trendlines()) { $tr += " trend=$($t.Type)" } } catch {}
              $line += " | $($s.Name) type=$($s.ChartType) axis=$($s.AxisGroup)$tr"
            }
          } catch { $line += " series: $($_.Exception.Message)" }
          say $line
          try { $ws.Activate(); $co.Activate(); [void]$c.Export((Join-Path $env:TEMP "p.png"), "PNG")
                Copy-Item (Join-Path $env:TEMP "p.png") (Join-Path $out "$($f.BaseName)-$($ws.Index)-$n.png") -Force } catch { say "    export: $($_.Exception.Message)" }
        }
      }
      $copy = Join-Path $env:TEMP "$($f.BaseName)-resaved.xlsx"
      Remove-Item $copy -ErrorAction SilentlyContinue
      $wb.SaveAs($copy, 51)
      $wb.Close($false)
      Copy-Item $copy (Join-Path $out "$($f.BaseName)-resaved.xlsx") -Force
      Remove-Item $copy, $local -ErrorAction SilentlyContinue
    } catch { say "FAILED $($f.Name): $($_.Exception.Message)" }
  }
} catch { say "FAILED: $($_.Exception.Message)" }
finally { if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } }
say "finished $(Get-Date -Format s)"
