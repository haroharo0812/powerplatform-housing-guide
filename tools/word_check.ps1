# 指定した .docx が Word で正常に開けるかを検査する（各ファイル最大3回リトライ）
# usage: pwsh -File tools/word_check.ps1 <docx> [<docx> ...]
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)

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
    Start-Sleep -Seconds 4
}

foreach ($f in $Files) {
    $full = (Resolve-Path $f).Path
    $name = [System.IO.Path]::GetFileName($full)
    $ok = $false
    $msg = ""
    for ($try = 1; $try -le 3 -and -not $ok; $try++) {
        $w = New-Word
        try {
            $d = $w.Documents.Open($full, $false, $true)
            $msg = "pages={0} tables={1} fields={2}" -f $d.ComputeStatistics(2), $d.Tables.Count, $d.Fields.Count
            $d.Close(0)
            $ok = $true
        }
        catch { $msg = $_.Exception.Message }
        finally { Close-Word $w }
    }
    if ($ok) { Write-Output ("OK   {0}  {1}" -f $name, $msg) }
    else { Write-Output ("FAIL {0}  {1}" -f $name, $msg) }
}
