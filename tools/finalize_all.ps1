$dir = "C:\Users\HideoA\Desktop\Calude\powerplatform-housing-guide"
$s   = Join-Path $dir "tools\finalize_docx.ps1"
foreach ($f in @(
  "PPHG-RPT-001_PowerPlatform開発事例・構築手順調査報告書_本編_v1.0.docx",
  "PPHG-RPT-002_PowerPlatform他製品連携_調査報告書_別紙_v1.0.docx")) {
  Write-Output ("=== " + $f)
  & $s -File (Join-Path $dir $f) -MakePdf
}
Write-Output "=== xlsx"
& (Join-Path $dir "tools\finalize_xlsx.ps1") -File (Join-Path $dir "PPHG-PRM-001_PowerPlatformパラメータシート_v1.0.xlsx")
