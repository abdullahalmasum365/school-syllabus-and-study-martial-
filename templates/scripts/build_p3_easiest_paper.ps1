$ErrorActionPreference = "Stop"

$logoPath = "C:\Users\CS\.gemini\antigravity\brain\08125400-0bbe-4206-95f4-413793772330\scratch\logo.png"
$outDir   = "D:\School 26-27\03 - Primary 3\Term 2\SA1_Easiest_Question_Paper"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function New-P3Doc($isAnswerKey) {
    $doc = $word.Documents.Add()
    $sec = $doc.Sections.Item(1)
    $sec.PageSetup.PaperSize = 7 # A4
    $sec.PageSetup.TopMargin = 50
    $sec.PageSetup.BottomMargin = 50
    $sec.PageSetup.LeftMargin = 60
    $sec.PageSetup.RightMargin = 60
    $sec.PageSetup.DifferentFirstPageHeaderFooter = -1

    $usableWidth = $sec.PageSetup.PageWidth - $sec.PageSetup.LeftMargin - $sec.PageSetup.RightMargin

    # Cover Page Logo
    $pLogo = $doc.Content.Paragraphs.Item(1)
    $pLogo.Alignment = 1
    $pLogo.SpaceBefore = 0
    $pLogo.SpaceAfter = 14
    $shape = $pLogo.Range.InlineShapes.AddPicture($logoPath)
    $shape.LockAspectRatio = -1
    $shape.Width = 100

    function script:Add-Para($text, $size = 11.5, $bold = 0, $underline = 0, $align = 0, $spaceBefore = 0, $spaceAfter = 5, $color = 0) {
        $endRange = $doc.Content
        $endRange.Collapse(0)
        $endRange.InsertParagraphAfter()
        $p = $doc.Content.Paragraphs.Last
        $r = $p.Range
        $r.Text = $text
        $r.Font.Name = "Times New Roman"
        $r.Font.Size = [float]$size
        $r.Font.Bold = $bold
        $r.Font.Underline = $underline
        if ($color -ne 0) { $r.Font.Color = $color }
        $p.Alignment = $align
        $p.SpaceBefore = [float]$spaceBefore
        $p.SpaceAfter = [float]$spaceAfter
        $p.KeepWithNext = 0
        return $p
    }

    Add-Para "Singapore School Kinderland" 18 1 0 1 4 8 | Out-Null
    Add-Para "Term 2 Assessment" 15 0 0 1 0 8 | Out-Null
    Add-Para "Primary 3" 14 1 0 1 0 8 | Out-Null
    Add-Para "Information Technology" 14 0 0 1 0 2 | Out-Null
    $subTitle = if ($isAnswerKey) { "Part 1 — Answer Key" } else { "Part 1" }
    Add-Para $subTitle 14 0 1 1 0 10 | Out-Null
    Add-Para "2026-2027" 13 1 0 1 0 18 | Out-Null

    # Date & Name
    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertParagraphAfter()
    $dnTable = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 1, 2)
    $dnTable.Borders.Enable = 0
    $dnTable.PreferredWidthType = 3
    $dnTable.PreferredWidth = $usableWidth
    $dnTable.Columns.Item(1).Width = $usableWidth * 0.52
    $dnTable.Columns.Item(2).Width = $usableWidth * 0.48
    $dnTable.Cell(1, 1).Range.Text = "Date: ___________________"
    $dnTable.Cell(1, 1).Range.Font.Name = "Times New Roman"
    $dnTable.Cell(1, 1).Range.Font.Size = 12
    $dnTable.Cell(1, 2).Range.Text = "Name: ____________________"
    $dnTable.Cell(1, 2).Range.Font.Name = "Times New Roman"
    $dnTable.Cell(1, 2).Range.Font.Size = 12
    $dnTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 2

    Add-Para "" 12 0 0 0 12 0 | Out-Null
    Add-Para "Instructions:" 12 1 0 0 0 6 | Out-Null
    Add-Para "$([char]0x2022) Read each question carefully." 12 0 0 0 0 3 | Out-Null
    Add-Para "$([char]0x2022) Write neatly in the spaces provided." 12 0 0 0 0 3 | Out-Null
    Add-Para "$([char]0x2022) Answer all questions." 12 0 0 0 0 18 | Out-Null

    # Marks Table (Total 35 = Part 1 30 + HW 5)
    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertParagraphAfter()
    $mTable = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 4, 2)
    $mTable.Rows.Alignment = 2
    $mTable.Borders.Enable = 1
    $mTable.Borders.InsideLineStyle = 1
    $mTable.Borders.OutsideLineStyle = 1
    $mTable.Columns.Item(1).Width = 100
    $mTable.Columns.Item(2).Width = 90

    $mTable.Cell(1, 1).Range.Text = "Total marks"
    $mTable.Cell(1, 1).Range.Font.Name = "Times New Roman"; $mTable.Cell(1, 1).Range.Font.Size = 12; $mTable.Cell(1, 1).Range.Font.Bold = 1
    $mTable.Cell(1, 2).Range.Text = "35"
    $mTable.Cell(1, 2).Range.Font.Name = "Times New Roman"; $mTable.Cell(1, 2).Range.Font.Size = 12; $mTable.Cell(1, 2).Range.Font.Bold = 1
    $mTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 1

    $mTable.Cell(2, 1).Range.Text = "Part 1"
    $mTable.Cell(2, 1).Range.Font.Name = "Times New Roman"; $mTable.Cell(2, 1).Range.Font.Size = 12; $mTable.Cell(2, 1).Range.Font.Bold = 1
    $mTable.Cell(2, 1).Range.ParagraphFormat.SpaceAfter = 10
    $c22 = $mTable.Cell(2, 2)
    $c22.Range.Text = "`n30"
    $c22.Range.Font.Name = "Times New Roman"; $c22.Range.Font.Size = 12; $c22.Range.Font.Bold = 1
    $c22.Range.ParagraphFormat.Alignment = 2
    $c22.Borders.Item(-8).LineStyle = 1

    $mTable.Cell(3, 1).Range.Text = "HW"
    $mTable.Cell(3, 1).Range.Font.Name = "Times New Roman"; $mTable.Cell(3, 1).Range.Font.Size = 12; $mTable.Cell(3, 1).Range.Font.Bold = 1
    $mTable.Cell(3, 1).Range.ParagraphFormat.SpaceAfter = 10
    $c32 = $mTable.Cell(3, 2)
    $c32.Range.Text = "`n5"
    $c32.Range.Font.Name = "Times New Roman"; $c32.Range.Font.Size = 12; $c32.Range.Font.Bold = 1
    $c32.Range.ParagraphFormat.Alignment = 2
    $c32.Borders.Item(-8).LineStyle = 1

    $mTable.Cell(4, 1).Range.Text = "Marks`nObtained"
    $mTable.Cell(4, 1).Range.Font.Name = "Times New Roman"; $mTable.Cell(4, 1).Range.Font.Size = 12

    # Header & Footer for pages 2+
    $hdr = $sec.Headers.Item(1)
    $hdrTable = $hdr.Range.Tables.Add($hdr.Range, 1, 3)
    $hdrTable.Borders.Enable = 0
    $hdrTable.PreferredWidthType = 3
    $hdrTable.PreferredWidth = $usableWidth
    $hdrTable.Columns.Item(1).Width = $usableWidth * 0.25
    $hdrTable.Columns.Item(2).Width = $usableWidth * 0.50
    $hdrTable.Columns.Item(3).Width = $usableWidth * 0.25

    $hdrTable.Cell(1, 1).Range.Text = "P3"
    $hdrTable.Cell(1, 1).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 1).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.Text = "Information Technology (Term 2)"
    $hdrTable.Cell(1, 2).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 2).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 1
    $hdrTable.Cell(1, 3).Range.Text = if ($isAnswerKey) { "Answer Key" } else { "Question Paper" }
    $hdrTable.Cell(1, 3).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 3).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 3).Range.ParagraphFormat.Alignment = 2

    $ftr = $sec.Footers.Item(1)
    $ftr.PageNumbers.Add(1, $false) | Out-Null
    $ftr.Range.Font.Name = "Times New Roman"
    $ftr.Range.Font.Size = 10.5

    # Page break to Page 2
    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertBreak(7)

    return @{ Doc = $doc; UsableWidth = $usableWidth }
}

function Add-EasyMCQ($qText, $optA, $optB, $ansIdx, $isKey) {
    $pq = Add-Para $qText 11.5 1 0 0 5 2
    $pq.KeepWithNext = -1
    $line = "    a) $optA          b) $optB"
    if ($isKey) {
        $ansText = if ($ansIdx -eq 0) { "a) $optA" } else { "b) $optB" }
        Add-Para "$line     [Answer: $ansText]" 11 1 0 0 0 4 8388608 | Out-Null
    } else {
        Add-Para $line 11 0 0 0 0 4 | Out-Null
    }
}

try {
    foreach ($isKey in @($false, $true)) {
        $ctx = New-P3Doc $isKey
        $doc = $ctx.Doc
        $uw  = $ctx.UsableWidth

        # Section A
        Add-Para "Section A: Circle the Correct Answer (10 x 1 = 10 marks)" 12 1 1 0 2 6 | Out-Null
        Add-EasyMCQ "1. What does E-Commerce stand for?" "Easy Commerce" "Electronic Commerce" 1 $isKey
        Add-EasyMCQ "2. In E-Commerce, shopping is done using:" "The Internet" "A bicycle" 0 $isKey
        Add-EasyMCQ "3. Who opened an online Cloud Kitchen to sell tasty food from home?" "Madeeha" "Younus" 0 $isKey
        Add-EasyMCQ "4. Which item was too big when Younus bought it online for Eid?" "Shoes" "Sherwani" 1 $isKey
        Add-EasyMCQ "5. What animal symbol represents Cyber Bullying in the book?" "A charging Bull" "A Cat" 0 $isKey
        Add-EasyMCQ "6. Stealing and illegally copying paid software is called:" "Formatting" "Software Piracy" 1 $isKey
        Add-EasyMCQ "7. Which software helps us type, edit, and format documents?" "MS Word" "Paint" 0 $isKey
        Add-EasyMCQ "8. What is the blinking vertical line on the MS Word page called?" "Ruler" "Cursor" 1 $isKey
        Add-EasyMCQ "9. Which key erases letters to the LEFT of the cursor?" "Backspace" "Delete" 0 $isKey
        Add-EasyMCQ "10. Which shortcut key is used to Save your document in MS Word?" "Ctrl + Z" "Ctrl + S" 1 $isKey

        # Section B
        Add-Para "Section B: Write True or False (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        $tf = @(
            @("1. People can buy goods and order services from home using E-Commerce.", "True"),
            @("2. Heavy rain stops people from browsing online shops at home.", "False"),
            @("3. Cyber Police catch criminals on the Internet.", "True"),
            @("4. Making text Bold or changing its colour is called Formatting.", "True"),
            @("5. Ctrl + Z is used to Undo your last mistake in MS Word.", "True")
        )
        foreach ($item in $tf) {
            if ($isKey) {
                Add-Para "$($item[0])  [Answer: $($item[1])]" 11 0 0 0 2 4 8388608 | Out-Null
            } else {
                Add-Para "$($item[0])  [________]" 11 0 0 0 2 4 | Out-Null
            }
        }

        # Section C
        Add-Para "Section C: Fill in the Blanks (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        Add-Para "Word Bank:   [  Internet   |   Delete   |   Title Bar   |   Editing   |   Pirate  ]" 11 1 0 0 0 6 | Out-Null
        $fitb = @(
            @("1. Without an active ______________________, E-Commerce cannot work.", "Internet"),
            @("2. A ______________________ symbol is used to represent Software Piracy.", "Pirate"),
            @("3. You can see the name of your document at the top in the ______________________.", "Title Bar"),
            @("4. Fixing a spelling mistake in a sentence is called ______________________.", "Editing"),
            @("5. The ______________________ key erases letters to the RIGHT of the cursor.", "Delete")
        )
        foreach ($item in $fitb) {
            Add-Para $item[0] 11 0 0 0 2 3 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 10.5 1 0 0 0 3 8388608 | Out-Null }
        }

        # Section D
        $pSecD = Add-Para "Section D: Match Column A with Column B (5 x 1 = 5 marks)" 12 1 1 0 10 4
        $pSecD.KeepWithNext = -1
        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $mTbl = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 6, 3)
        $mTbl.Borders.Enable = 1
        $mTbl.Columns.Item(1).Width = $uw * 0.34
        $mTbl.Columns.Item(2).Width = $uw * 0.46
        $mTbl.Columns.Item(3).Width = $uw * 0.20

        $mHeaders = @("Column A (Tool / Shortcut)", "Column B (What It Does)", "Your Match")
        for ($c = 1; $c -le 3; $c++) {
            $cell = $mTbl.Cell(1, $c).Range
            $cell.Text = $mHeaders[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5; $cell.Font.Bold = 1
            $cell.ParagraphFormat.Alignment = 1
        }
        $mRows = @(
            @("1. Bold [ B ]",          "a) Opens a new document",               "1 -> d"),
            @("2. Italics [ I ]",       "b) Draws a line under text",            "2 -> e"),
            @("3. Underline [ U ]",     "c) Places text in the middle",          "3 -> b"),
            @("4. Center Alignment",    "d) Makes text darker and thicker",      "4 -> c"),
            @("5. Ctrl + N",            "e) Slants text to the right",           "5 -> a")
        )
        for ($r = 0; $r -lt 5; $r++) {
            $mTbl.Cell($r + 2, 1).Range.Text = $mRows[$r][0]
            $mTbl.Cell($r + 2, 2).Range.Text = $mRows[$r][1]
            $mTbl.Cell($r + 2, 3).Range.Text = if ($isKey) { $mRows[$r][2] } else { "" }
            for ($c = 1; $c -le 3; $c++) {
                $cell = $mTbl.Cell($r + 2, $c).Range
                $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5
                if ($c -eq 3) { $cell.ParagraphFormat.Alignment = 1 }
                if ($isKey -and $c -eq 3) { $cell.Font.Bold = 1; $cell.Font.Color = 8388608 }
            }
        }

        # Section E
        Add-Para "Section E: Very Short Answer Questions (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        $vsa = @(
            @("1. Name one thing people can buy online.", "Toys / Clothes / Books / Food (any valid item)."),
            @("2. Name one advantage of E-Commerce for buyers.", "No need to go to crowded markets / Saves travel time."),
            @("3. In 'B O O | K', which letter is removed if you press Backspace?", "O"),
            @("4. In 'B O O | K', which letter is removed if you press Delete?", "K"),
            @("5. What should you do if someone sends mean messages online?", "Tell your parents, teacher, or a trusted adult.")
        )
        foreach ($item in $vsa) {
            Add-Para $item[0] 11 1 0 0 3 2 | Out-Null
            if ($isKey) {
                Add-Para "    Answer: $($item[1])" 10.5 0 0 0 0 4 8388608 | Out-Null
            } else {
                Add-Para "    Answer: _______________________________________________________________________" 11 0 0 0 0 4 | Out-Null
            }
        }

        $baseName = if ($isKey) { "P3_IT_Term2_Easiest_Answer_Key" } else { "P3_IT_Term2_Easiest_Question_Paper" }
        $docxPath = Join-Path $outDir "$baseName.docx"
        $pdfPath  = Join-Path $outDir "$baseName.pdf"
        $doc.SaveAs2([string]$docxPath, 16)
        $doc.ExportAsFixedFormat([string]$pdfPath, 17)
        $doc.Close(0)
        Write-Host "Saved $baseName (.docx & .pdf)"
    }
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
