<#
.SYNOPSIS
  Xuất KHBD .docx sang PDF bằng Microsoft Word rồi chụp các trang thành PNG để xem nhanh.
  .\scripts\khbd\preview_docx.ps1 -Docx <file.docx> -OutDir <thư mục> [-Pages 1,2,3]
#>
param([Parameter(Mandatory = $true)][string]$Docx, [Parameter(Mandatory = $true)][string]$OutDir, [int[]]$Pages = @(1, 2, 3))
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutDir | Out-Null
$pdf = Join-Path $OutDir (([IO.Path]::GetFileNameWithoutExtension($Docx)) + '.pdf')
$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
  $doc = $word.Documents.Open((Resolve-Path $Docx).Path, $false, $true)
  $doc.ExportAsFixedFormat($pdf, 17)   # 17 = wdExportFormatPDF
  $doc.Close($false)
} finally { $word.Quit() }
$py = @"
import sys, pypdfium2 as pdfium
pdf = pdfium.PdfDocument(sys.argv[1]); out = sys.argv[2]
print('pages', len(pdf))
for n in [int(x) for x in sys.argv[3].split(',')]:
    if n <= len(pdf):
        pdf[n-1].render(scale=1.3).to_pil().save(f'{out}/page{n}.png')
"@
$tmp = Join-Path $OutDir 'render.py'
[IO.File]::WriteAllText($tmp, $py)
python -I $tmp $pdf $OutDir ($Pages -join ',')
