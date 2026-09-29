# Word COM で目次フィールドを更新して保存し、任意で PDF を書き出す
#   usage: pwsh -File tools/finalize_docx.ps1 -File <docx> [-MakePdf]
#
# 本環境の Word COM は、直前のインスタンス終了直後に起動すると
# Documents.Open が RPC エラーで落ちることがある（ファイル側の不備ではない）。
# そのため各フェーズをリトライする。
param(
    [Parameter(Mandatory = $true)][string]$File,
    [switch]$MakePdf
)

$full = (Resolve-Path $File).Path
$name = [System.IO.Path]::GetFileName($full)

function New-Word {
    for ($i = 0; $i -lt 10; $i++) {
        try {
            $w = New-Object -ComObject Word.Application
            $w.Visible = $false
            $w.DisplayAlerts = 0
            $null = $w.Version
            return $w
        }
        catch { Start-Sleep -Seconds 6 }
    }
    throw "Word COM を起動できませんでした"
}

function Close-Word($w) {
    try { $w.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null } catch {}
    Start-Sleep -Seconds 9
}

# --- フェーズ1: フィールド更新して保存 ---------------------------------
$saved = $false
for ($try = 1; $try -le 15 -and -not $saved; $try++) {
    $w = New-Word
    try {
        $doc = $w.Documents.Open($full, $false, $false)
        $doc.Fields.Update() | Out-Null
        foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
        foreach ($sec in $doc.Sections) {
            foreach ($hf in $sec.Headers) { $hf.Range.Fields.Update() | Out-Null }
            foreach ($hf in $sec.Footers) { $hf.Range.Fields.Update() | Out-Null }
        }
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
        Write-Output ("{0}: pages={1} words={2} tables={3}" -f $name,
            $doc.ComputeStatistics(2), $doc.ComputeStatistics(0), $doc.Tables.Count)
        $doc.Save()
        $doc.Close(0)
        $saved = $true
    }
    catch {
        Write-Output ("  retry {0}: {1}" -f $try, $_.Exception.Message)
    }
    finally { Close-Word $w }
}
if (-not $saved) { Write-Output ("FAILED to update: " + $name); exit 1 }

# --- フェーズ2: PDF 出力 -----------------------------------------------
if ($MakePdf) {
    $outPdf = [System.IO.Path]::ChangeExtension($full, ".pdf")
    if (Test-Path $outPdf) { Remove-Item $outPdf -Force }
    for ($try = 1; $try -le 10 -and -not (Test-Path $outPdf); $try++) {
        $w2 = New-Word
        try {
            $doc2 = $w2.Documents.Open($full, $false, $true)
            $doc2.SaveAs([ref]$outPdf, [ref]17)
            $doc2.Close(0)
        }
        catch {
            Write-Output ("  pdf retry {0}: {1}" -f $try, $_.Exception.Message)
        }
        finally { Close-Word $w2 }
    }
    if (Test-Path $outPdf) { Write-Output ("  pdf: " + [System.IO.Path]::GetFileName($outPdf)) }
    else { Write-Output "  pdf export failed" }
}
Write-Output "done"
