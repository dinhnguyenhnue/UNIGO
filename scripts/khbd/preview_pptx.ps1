<#
.SYNOPSIS
  Chụp ảnh PNG từng slide của một file .pptx bằng PowerPoint (để rà soát trực quan), có giới hạn thời gian.
  .\scripts\khbd\preview_pptx.ps1 -Pptx <file.pptx> -OutDir <thư mục> [-TimeoutSec 120]
  Nếu PowerPoint treo quá thời gian, chỉ tắt phiên PowerPoint tự động do script mở (/Automation), không đụng PowerPoint của người dùng.
#>
param([Parameter(Mandatory = $true)][string]$Pptx, [Parameter(Mandatory = $true)][string]$OutDir, [int]$TimeoutSec = 120)
New-Item -ItemType Directory -Force $OutDir | Out-Null
$full = (Resolve-Path $Pptx).Path
$job = Start-Job -ArgumentList $full, $OutDir -ScriptBlock {
  param($f, $o)
  $pp = New-Object -ComObject PowerPoint.Application
  try {
    $pres = $pp.Presentations.Open($f, 1, 0, 0)   # ReadOnly, Untitled=false, WithWindow=false
    $i = 0
    foreach ($s in $pres.Slides) { $i++; $s.Export((Join-Path $o ('slide_{0:D2}.png' -f $i)), 'PNG', 1333, 750) }
    $pres.Close()
    "exported $i"
  } finally { $pp.Quit() }
}
if (Wait-Job $job -Timeout $TimeoutSec) { Receive-Job $job } else {
  Stop-Job $job
  Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE'" | Where-Object { $_.CommandLine -match '/Automation|-Embedding' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
  "TIMEOUT: PowerPoint did not respond"
}
Remove-Job $job -Force
