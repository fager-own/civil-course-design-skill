param(
  [Parameter(Mandatory=$true)][string]$DocxPath,
  [string]$PdfPath = '',
  [string]$OutCheckDir = '',
  [switch]$UpdateToc,
  [string]$TaskPdfPath = '',
  [string]$MergedPdfPath = ''
)

$ErrorActionPreference = 'Stop'
$docx = [string](Resolve-Path $DocxPath).Path
if ([string]::IsNullOrWhiteSpace($PdfPath)) {
  $PdfPath = [System.IO.Path]::ChangeExtension($docx, '.pdf')
}
$pdf = [string]$PdfPath
Remove-Item $pdf -Force -ErrorAction SilentlyContinue

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $d = $word.Documents.Open($docx)
  if ($UpdateToc -and $d.TablesOfContents.Count -gt 0) {
    $s1 = $d.Styles.Item(-20)
    $s1.Font.NameFarEast = '宋体'; $s1.Font.NameAscii = 'Times New Roman'; $s1.Font.Size = 11; $s1.Font.Bold = 0
    $s1.ParagraphFormat.SpaceBefore = 2; $s1.ParagraphFormat.SpaceAfter = 1; $s1.ParagraphFormat.LineSpacingRule = 4; $s1.ParagraphFormat.LineSpacing = 17
    $s2 = $d.Styles.Item(-21)
    $s2.Font.NameFarEast = '宋体'; $s2.Font.NameAscii = 'Times New Roman'; $s2.Font.Size = 10.5; $s2.Font.Bold = 0
    $s2.ParagraphFormat.SpaceBefore = 0; $s2.ParagraphFormat.SpaceAfter = 0; $s2.ParagraphFormat.LineSpacingRule = 4; $s2.ParagraphFormat.LineSpacing = 15
    $d.TablesOfContents.Item(1).Update()
    $d.Save()
  }
  $fmt = 17
  $d.SaveAs2([ref]$pdf, [ref]$fmt)
  $sc = 0
  $d.Close([ref]$sc)
} finally {
  $word.Quit()
}

$py = @"
import os, pymupdf
pdf = r'$pdf'
chk = r'$OutCheckDir'
task_pdf = r'$TaskPdfPath'
merged_pdf = r'$MergedPdfPath'

doc = pymupdf.open(pdf)
lens = [len(pg.get_text().strip()) for pg in doc]
print(f'PDF exported: {pdf} ({len(doc)} pages), text_lens={lens}')
if any(l == 0 for l in lens):
    print('WARNING: detected blank page(s)!')

if chk:
    os.makedirs(chk, exist_ok=True)
    for i, pg in enumerate(doc):
        pg.get_pixmap(dpi=130).save(os.path.join(chk, f'page_{i+1}.png'))
    print(f'Rendered {len(doc)} check PNGs -> {chk}')

if task_pdf and merged_pdf and os.path.exists(task_pdf):
    doc_t = pymupdf.open(task_pdf)
    out = pymupdf.open()
    out.insert_pdf(doc, from_page=0, to_page=0)
    out.insert_pdf(doc_t)
    out.insert_pdf(doc, from_page=1, to_page=len(doc)-1)
    out.save(merged_pdf)
    print(f'Merged PDF saved: {merged_pdf} ({len(out)} pages)')
    doc_t.close(); out.close()
doc.close()
"@
python -c $py
