# Excel COM で数式を再計算し、行高を自動調整して保存する
#   usage: pwsh -File tools/finalize_xlsx.ps1 -File <xlsx>
# openpyxl は数式をキャッシュ値なしで書き出すため、そのままでは
# 数式セルが空として読まれる。Excel で開き直して再計算・保存する。
param([Parameter(Mandatory = $true)][string]$File)

$full = (Resolve-Path $File).Path

function New-Excel {
    for ($i = 0; $i -lt 10; $i++) {
        try {
            $x = New-Object -ComObject Excel.Application
            $x.Visible = $false
            $x.DisplayAlerts = $false
            $null = $x.Version
            return $x
        }
        catch { Start-Sleep -Seconds 6 }
    }
    throw "Excel COM を起動できませんでした"
}

$done = $false
for ($try = 1; $try -le 8 -and -not $done; $try++) {
    $xl = New-Excel
    try {
        $wb = $xl.Workbooks.Open($full)
        $xl.CalculateFullRebuild()

        $errs = 0
        $formulas = 0
        foreach ($ws in $wb.Worksheets) {
            # 数式セルの検査（xlCellTypeFormulas = -4123）
            try {
                $fr = $ws.Cells.SpecialCells(-4123)
                if ($fr) { $formulas += $fr.Count }
                # エラー値（xlCellTypeFormulas, xlErrors = 16）
                $er = $ws.Cells.SpecialCells(-4123, 16)
                if ($er) {
                    $errs += $er.Count
                    Write-Output ("  ERROR cells in {0}: {1}" -f $ws.Name, $er.Address())
                }
            }
            catch {}
            # 行高の自動調整
            try { $ws.Rows.AutoFit() | Out-Null } catch {}

        }
        $wb.Worksheets.Item(1).Activate()
        Write-Output ("{0}: sheets={1} formulas={2} errors={3}" -f
            [System.IO.Path]::GetFileName($full), $wb.Worksheets.Count, $formulas, $errs)

        # 主要な集計値を確認のため出力
        $ws7 = $wb.Worksheets.Item("07_費用モデル")
        $used = $ws7.UsedRange
        for ($r = 1; $r -le $used.Rows.Count; $r++) {
            $lbl = $ws7.Cells.Item($r, 2).Text
            if ($lbl -like "*小計*" -or $lbl -like "*累計*") {
                Write-Output ("  {0} : 月額 {1} / 年額 {2}" -f $lbl,
                    $ws7.Cells.Item($r, 3).Text, $ws7.Cells.Item($r, 4).Text)
            }
        }

        $wb.Save()
        $wb.Close($true)
        $done = $true
    }
    catch {
        Write-Output ("  retry {0}: {1}" -f $try, $_.Exception.Message)
    }
    finally {
        try { $xl.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch {}
        Start-Sleep -Seconds 5
    }
}
if (-not $done) { Write-Output "FAILED"; exit 1 }
Write-Output "done"
