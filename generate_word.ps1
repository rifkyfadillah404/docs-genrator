$inputPath = "C:\laragon\www\peminjaman-barang\docs\manual_book_content.txt"
$outputPath = "C:\laragon\www\peminjaman-barang\docs\manual-book-peminjaman-barang.docx"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Add()
$selection = $word.Selection

$wdPageBreak = 7
$wdCollapseEnd = 0
$wdAlignParagraphLeft = 0
$wdAlignParagraphCenter = 1
$wdAlignParagraphRight = 2
$wdAlignParagraphJustify = 3
$wdFieldEmpty = -1
$wdWord9TableBehavior = 1
$wdAutoFitFixed = 0

$normal = $doc.Styles.Item('Normal')
$normal.Font.Name = 'Times New Roman'
$normal.Font.Size = 12
$normal.ParagraphFormat.Alignment = $wdAlignParagraphJustify
$normal.ParagraphFormat.LineSpacingRule = 4
$normal.ParagraphFormat.LineSpacing = 18
$normal.ParagraphFormat.SpaceAfter = 0
$normal.ParagraphFormat.FirstLineIndent = $word.CentimetersToPoints(1.25)

$heading1 = $doc.Styles.Item('Heading 1')
$heading1.Font.Name = 'Times New Roman'
$heading1.Font.Size = 12
$heading1.Font.Bold = 1
$heading1.Font.Color = 0
$heading1.ParagraphFormat.Alignment = $wdAlignParagraphLeft
$heading1.ParagraphFormat.SpaceBefore = 12
$heading1.ParagraphFormat.SpaceAfter = 6
$heading1.ParagraphFormat.FirstLineIndent = 0
$heading1.ParagraphFormat.LineSpacingRule = 4
$heading1.ParagraphFormat.LineSpacing = 18

$heading2 = $doc.Styles.Item('Heading 2')
$heading2.Font.Name = 'Times New Roman'
$heading2.Font.Size = 12
$heading2.Font.Bold = 1
$heading2.Font.Color = 0
$heading2.ParagraphFormat.Alignment = $wdAlignParagraphLeft
$heading2.ParagraphFormat.SpaceBefore = 6
$heading2.ParagraphFormat.SpaceAfter = 6
$heading2.ParagraphFormat.FirstLineIndent = 0
$heading2.ParagraphFormat.LeftIndent = 0
$heading2.ParagraphFormat.LineSpacingRule = 4
$heading2.ParagraphFormat.LineSpacing = 18

$doc.PageSetup.TopMargin = $word.CentimetersToPoints(2.54)
$doc.PageSetup.BottomMargin = $word.CentimetersToPoints(2.54)
$doc.PageSetup.LeftMargin = $word.CentimetersToPoints(4)
$doc.PageSetup.RightMargin = $word.CentimetersToPoints(3)

$lines = Get-Content -Path $inputPath -Encoding UTF8
$page = 1
$tocInserted = $false

function Add-Paragraph($text, $styleName = 'Normal', $align = 3, $bold = $null, $fontSize = $null) {
  $script:selection.Style = $script:doc.Styles.Item($styleName)
  $script:selection.ParagraphFormat.Alignment = $align
  if ($null -ne $bold) { $script:selection.Font.Bold = $bold }
  if ($null -ne $fontSize) { $script:selection.Font.Size = $fontSize }
  $script:selection.TypeText($text)
  $script:selection.TypeParagraph()
}

foreach ($line in $lines) {
  if ($line -eq '===PAGEBREAK===') {
    $selection.InsertBreak($wdPageBreak)
    $page++
    continue
  }

  $trim = $line.Trim()

  if ($page -eq 1) {
    if ($trim -eq '') {
      Add-Paragraph '' 'Normal' $wdAlignParagraphCenter 0 12
    } elseif ($trim -in @('LAPORAN MANUAL BOOK','APLIKASI / WEBSITE','SISTEM INFORMASI PEMINJAMAN ALAT / BARANG')) {
      Add-Paragraph $trim 'Normal' $wdAlignParagraphCenter 1 14
    } elseif ($trim -eq 'Disusun Oleh:' -or $trim -eq 'Tahun 2026') {
      Add-Paragraph $trim 'Normal' $wdAlignParagraphCenter 1 12
    } else {
      Add-Paragraph $trim 'Normal' $wdAlignParagraphCenter 0 12
    }
    continue
  }

  if ($page -eq 2) {
    if ($trim -eq 'KATA PENGANTAR') {
      Add-Paragraph $trim 'Normal' $wdAlignParagraphCenter 1 12
    } elseif ($trim -eq 'Depok, .......... 2026' -or $trim -eq 'Penyusun') {
      Add-Paragraph $trim 'Normal' $wdAlignParagraphRight 0 12
    } elseif ($trim -eq '') {
      Add-Paragraph '' 'Normal' $wdAlignParagraphJustify 0 12
    } else {
      Add-Paragraph $trim 'Normal' $wdAlignParagraphJustify 0 12
    }
    continue
  }

  if ($page -eq 3) {
    if (-not $tocInserted) {
      Add-Paragraph 'DAFTAR ISI' 'Heading 1' $wdAlignParagraphCenter 1 12
      $range = $selection.Range
      $doc.TablesOfContents.Add($range, $true, 1, 2) | Out-Null
      $selection.TypeParagraph()
      $tocInserted = $true
    }
    continue
  }

  if ($trim -match '^BAB ') {
    Add-Paragraph $trim 'Heading 1' $wdAlignParagraphCenter 1 12
  } elseif ($trim -in @('PENDAHULUAN','KEBUTUHAN SUMBER DAYA','PENGGUNA APLIKASI / WEBSITE','DESAIN','PANDUAN PENGGUNAAN APLIKASI / WEB','PENUTUP')) {
    Add-Paragraph $trim 'Heading 1' $wdAlignParagraphCenter 1 12
  } elseif ($trim -match '^[0-9]+\.[0-9]+ ') {
    Add-Paragraph $trim 'Heading 2' $wdAlignParagraphLeft 1 12
  } elseif ($trim -eq '') {
    Add-Paragraph '' 'Normal' $wdAlignParagraphJustify 0 12 $word.CentimetersToPoints(1.25)
  } else {
    Add-Paragraph $trim 'Normal' $wdAlignParagraphJustify 0 12 $word.CentimetersToPoints(1.25)
  }
}

foreach ($toc in $doc.TablesOfContents) {
  $toc.Update()
}

$doc.SaveAs([ref]$outputPath, [ref]16)
$doc.Close()
$word.Quit()
Write-Output "DOCX_OK"