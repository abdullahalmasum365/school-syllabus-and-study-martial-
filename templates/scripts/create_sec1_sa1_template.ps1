$ErrorActionPreference = "Stop"

$logoPath = "C:\Users\CS\.gemini\antigravity\brain\08125400-0bbe-4206-95f4-413793772330\scratch\logo.png"
$outDocx = "D:\School 26-27\06 - Secondary 1 (Sec 1)\Sec1_Computer_Science_SA1_Part_1_Template.docx"
$outPdf  = "D:\School 26-27\06 - Secondary 1 (Sec 1)\Sec1_Computer_Science_SA1_Part_1_Template.pdf"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

try {
    $doc = $word.Documents.Add()
    $sec = $doc.Sections.Item(1)

    # A4 Page Setup (in points: 1 inch = 72 pt)
    $sec.PageSetup.PaperSize = 7 # wdPaperA4
    $sec.PageSetup.TopMargin = 54
    $sec.PageSetup.BottomMargin = 54
    $sec.PageSetup.LeftMargin = 64
    $sec.PageSetup.RightMargin = 64
    $sec.PageSetup.DifferentFirstPageHeaderFooter = -1 # True

    $usableWidth = $sec.PageSetup.PageWidth - $sec.PageSetup.LeftMargin - $sec.PageSetup.RightMargin

    function Add-CenteredPara($range, $text, $size, $bold = 0, $underline = 0, $spaceAfter = 6) {
        $p = $doc.Content.Paragraphs.Add()
        $r = $p.Range
        $r.Text = $text
        $r.Font.Name = "Times New Roman"
        $r.Font.Size = $size
        $r.Font.Bold = $bold
        $r.Font.Underline = $underline
        $p.Alignment = 1 # wdAlignParagraphCenter
        $p.SpaceBefore = 0
        $p.SpaceAfter = $spaceAfter
        $r.InsertParagraphAfter()
        return $p
    }

    # --- PAGE 1: COVER PAGE ---
    # Logo
    $pLogo = $doc.Content.Paragraphs.Item(1)
    $pLogo.Alignment = 1
    $pLogo.SpaceBefore = 0
    $pLogo.SpaceAfter = 18
    $shape = $pLogo.Range.InlineShapes.AddPicture($logoPath)
    $shape.LockAspectRatio = -1
    $shape.Width = 105 # ~1.46 inches

    # Helper to append paragraph at end
    function Append-Para($text, $size, $bold = 0, $underline = 0, $align = 1, $spaceBefore = 0, $spaceAfter = 8) {
        $endRange = $doc.Content
        $endRange.Collapse(0) # wdCollapseEnd
        $endRange.InsertParagraphAfter()
        $p = $doc.Content.Paragraphs.Last
        $r = $p.Range
        $r.Text = $text
        $r.Font.Name = "Times New Roman"
        $r.Font.Size = $size
        $r.Font.Bold = $bold
        $r.Font.Underline = $underline
        $p.Alignment = $align
        $p.SpaceBefore = $spaceBefore
        $p.SpaceAfter = $spaceAfter
        return $p
    }

    Append-Para "Singapore School Kinderland" 18 1 0 1 6 12 | Out-Null
    Append-Para "Semestral Assessment 1" 15 0 0 1 0 12 | Out-Null
    Append-Para "Secondary 1" 14 1 0 1 0 12 | Out-Null
    Append-Para "Computer Science" 14 0 0 1 0 2 | Out-Null
    Append-Para "Part 1" 14 0 1 1 0 14 | Out-Null
    Append-Para "2026-2027" 13 1 0 1 0 28 | Out-Null

    # Date and Name line using borderless 1x2 table for clean alignment
    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertParagraphAfter()
    $tblRange = $doc.Content.Paragraphs.Last.Range
    $dnTable = $doc.Tables.Add($tblRange, 1, 2)
    $dnTable.Borders.Enable = 0
    $dnTable.PreferredWidthType = 3 # wdPreferredWidthPoints
    $dnTable.PreferredWidth = $usableWidth
    $dnTable.Columns.Item(1).Width = $usableWidth * 0.52
    $dnTable.Columns.Item(2).Width = $usableWidth * 0.48

    $c1 = $dnTable.Cell(1, 1).Range
    $c1.Text = "Date: ___________________"
    $c1.Font.Name = "Times New Roman"
    $c1.Font.Size = 12
    $c1.ParagraphFormat.Alignment = 0

    $c2 = $dnTable.Cell(1, 2).Range
    $c2.Text = "Name: ____________________"
    $c2.Font.Name = "Times New Roman"
    $c2.Font.Size = 12
    $c2.ParagraphFormat.Alignment = 2 # right

    # Spacer
    Append-Para "" 12 0 0 0 14 0 | Out-Null

    # Instructions
    Append-Para "Instructions:" 12 1 0 0 0 8 | Out-Null
    Append-Para "$([char]0x2022) Start answering the questions on time." 12 0 0 0 0 3 | Out-Null
    Append-Para "$([char]0x2022) Follow all instructions carefully." 12 0 0 0 0 3 | Out-Null
    Append-Para "$([char]0x2022) Answer all questions." 12 0 0 0 0 48 | Out-Null

    # Marks Table (right-aligned, 4 rows x 2 cols)
    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertParagraphAfter()
    $mRange = $doc.Content.Paragraphs.Last.Range
    $mTable = $doc.Tables.Add($mRange, 4, 2)
    $mTable.Rows.Alignment = 2 # wdAlignRowRight
    $mTable.Borders.Enable = 1
    $mTable.Borders.InsideLineStyle = 1 # wdLineStyleSingle
    $mTable.Borders.OutsideLineStyle = 1
    $mTable.Columns.Item(1).Width = 100
    $mTable.Columns.Item(2).Width = 90

    # Row 1: Total marks | 35
    $mTable.Cell(1, 1).Range.Text = "Total marks"
    $mTable.Cell(1, 1).Range.Font.Name = "Times New Roman"
    $mTable.Cell(1, 1).Range.Font.Size = 12
    $mTable.Cell(1, 1).Range.Font.Bold = 1
    $mTable.Cell(1, 1).Range.ParagraphFormat.SpaceAfter = 4

    $mTable.Cell(1, 2).Range.Text = "35"
    $mTable.Cell(1, 2).Range.Font.Name = "Times New Roman"
    $mTable.Cell(1, 2).Range.Font.Size = 12
    $mTable.Cell(1, 2).Range.Font.Bold = 1
    $mTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 1 # Center
    $mTable.Cell(1, 2).Range.ParagraphFormat.SpaceAfter = 4

    # Row 2: Part 1 | / 30
    $mTable.Cell(2, 1).Range.Text = "Part 1"
    $mTable.Cell(2, 1).Range.Font.Name = "Times New Roman"
    $mTable.Cell(2, 1).Range.Font.Size = 12
    $mTable.Cell(2, 1).Range.Font.Bold = 1
    $mTable.Cell(2, 1).Range.ParagraphFormat.SpaceAfter = 18

    $cell22 = $mTable.Cell(2, 2)
    $cell22.Range.Text = "`n30"
    $cell22.Range.Font.Name = "Times New Roman"
    $cell22.Range.Font.Size = 12
    $cell22.Range.Font.Bold = 1
    $cell22.Range.ParagraphFormat.Alignment = 2 # Right
    $cell22.Range.ParagraphFormat.SpaceAfter = 2
    $cell22.Borders.Item(-8).LineStyle = 1 # wdBorderDiagonalUp = -8

    # Row 3: CW | / 5
    $mTable.Cell(3, 1).Range.Text = "CW"
    $mTable.Cell(3, 1).Range.Font.Name = "Times New Roman"
    $mTable.Cell(3, 1).Range.Font.Size = 12
    $mTable.Cell(3, 1).Range.Font.Bold = 1
    $mTable.Cell(3, 1).Range.ParagraphFormat.SpaceAfter = 18

    $cell32 = $mTable.Cell(3, 2)
    $cell32.Range.Text = "`n5"
    $cell32.Range.Font.Name = "Times New Roman"
    $cell32.Range.Font.Size = 12
    $cell32.Range.Font.Bold = 1
    $cell32.Range.ParagraphFormat.Alignment = 2 # Right
    $cell32.Range.ParagraphFormat.SpaceAfter = 2
    $cell32.Borders.Item(-8).LineStyle = 1 # wdBorderDiagonalUp = -8

    # Row 4: Marks Obtained | (blank)
    $mTable.Cell(4, 1).Range.Text = "Marks`nObtained"
    $mTable.Cell(4, 1).Range.Font.Name = "Times New Roman"
    $mTable.Cell(4, 1).Range.Font.Size = 12
    $mTable.Cell(4, 1).Range.Font.Bold = 0
    $mTable.Cell(4, 1).Range.ParagraphFormat.SpaceAfter = 2

    $mTable.Cell(4, 2).Range.Text = ""

    # --- PAGES 2 TO 5 (Blank question pages with header & footer) ---
    for ($p = 2; $p -le 4; $p++) {
        $endRange = $doc.Content
        $endRange.Collapse(0)
        $endRange.InsertBreak(7) # wdPageBreak
    }

    # Header for pages 2+
    $hdr = $sec.Headers.Item(1) # wdHeaderFooterPrimary
    $hdrRange = $hdr.Range
    $hdrRange.Text = ""
    $hdrTable = $hdr.Range.Tables.Add($hdrRange, 1, 3)
    $hdrTable.Borders.Enable = 0
    $hdrTable.PreferredWidthType = 3
    $hdrTable.PreferredWidth = $usableWidth
    $hdrTable.Columns.Item(1).Width = $usableWidth * 0.25
    $hdrTable.Columns.Item(2).Width = $usableWidth * 0.50
    $hdrTable.Columns.Item(3).Width = $usableWidth * 0.25

    $hc1 = $hdrTable.Cell(1, 1).Range
    $hc1.Text = "Sec 1"
    $hc1.Font.Name = "Times New Roman"
    $hc1.Font.Size = 11
    $hc1.ParagraphFormat.Alignment = 0

    $hc2 = $hdrTable.Cell(1, 2).Range
    $hc2.Text = "Computer Science (Part 1)"
    $hc2.Font.Name = "Times New Roman"
    $hc2.Font.Size = 11
    $hc2.ParagraphFormat.Alignment = 1

    $hc3 = $hdrTable.Cell(1, 3).Range
    $hc3.Text = "SA-1"
    $hc3.Font.Name = "Times New Roman"
    $hc3.Font.Size = 11
    $hc3.ParagraphFormat.Alignment = 2

    # Footer for pages 2+ (centered page number)
    $ftr = $sec.Footers.Item(1) # wdHeaderFooterPrimary
    $ftr.PageNumbers.Add(1, $false) | Out-Null # wdAlignPageNumberCenter = 1, FirstPage = false
    $ftr.Range.Font.Name = "Times New Roman"
    $ftr.Range.Font.Size = 11

    # Save DOCX and PDF
    $doc.SaveAs([ref]$outDocx, [ref]16) # wdFormatDocumentDefault
    $doc.ExportAsFixedFormat($outPdf, 17) # wdExportFormatPDF
    $doc.Close(0)
    Write-Host "SUCCESS: Created $outDocx and $outPdf"
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
