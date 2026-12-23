$ErrorActionPreference = "Stop"

$logoPath = "C:\Users\CS\.gemini\antigravity\brain\08125400-0bbe-4206-95f4-413793772330\scratch\logo.png"
$outDir   = "D:\School 26-27\04 - Primary 4\Term 2\SA1_2Part_Very_Easy"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function New-P4Doc($partLabel, $isAnswerKey) {
    $doc = $word.Documents.Add()
    $sec = $doc.Sections.Item(1)
    $sec.PageSetup.PaperSize = 7 # A4
    $sec.PageSetup.TopMargin = 50
    $sec.PageSetup.BottomMargin = 50
    $sec.PageSetup.LeftMargin = 60
    $sec.PageSetup.RightMargin = 60
    $sec.PageSetup.DifferentFirstPageHeaderFooter = -1

    $usableWidth = $sec.PageSetup.PageWidth - $sec.PageSetup.LeftMargin - $sec.PageSetup.RightMargin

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
    Add-Para "Primary 4" 14 1 0 1 0 8 | Out-Null
    Add-Para "Information Technology" 14 0 0 1 0 2 | Out-Null
    $subTitle = if ($isAnswerKey) { "$partLabel — Answer Key" } else { $partLabel }
    Add-Para $subTitle 14 0 1 1 0 10 | Out-Null
    Add-Para "2026-2027" 13 1 0 1 0 18 | Out-Null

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
    $dnTable.Cell(1, 1).Range.Font.Name = "Times New Roman"; $dnTable.Cell(1, 1).Range.Font.Size = 12
    $dnTable.Cell(1, 2).Range.Text = "Name: ____________________"
    $dnTable.Cell(1, 2).Range.Font.Name = "Times New Roman"; $dnTable.Cell(1, 2).Range.Font.Size = 12
    $dnTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 2

    Add-Para "" 12 0 0 0 12 0 | Out-Null
    Add-Para "Instructions:" 12 1 0 0 0 6 | Out-Null
    Add-Para "$([char]0x2022) Read each question carefully." 12 0 0 0 0 3 | Out-Null
    Add-Para "$([char]0x2022) Write neatly in the spaces provided." 12 0 0 0 0 3 | Out-Null
    Add-Para "$([char]0x2022) Answer all questions." 12 0 0 0 0 18 | Out-Null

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

    $mTable.Cell(2, 1).Range.Text = $partLabel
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

    $hdr = $sec.Headers.Item(1)
    $hdrTable = $hdr.Range.Tables.Add($hdr.Range, 1, 3)
    $hdrTable.Borders.Enable = 0
    $hdrTable.PreferredWidthType = 3
    $hdrTable.PreferredWidth = $usableWidth
    $hdrTable.Columns.Item(1).Width = $usableWidth * 0.25
    $hdrTable.Columns.Item(2).Width = $usableWidth * 0.50
    $hdrTable.Columns.Item(3).Width = $usableWidth * 0.25

    $hdrTable.Cell(1, 1).Range.Text = "P4"
    $hdrTable.Cell(1, 1).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 1).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.Text = "Information Technology ($partLabel)"
    $hdrTable.Cell(1, 2).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 2).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 1
    $hdrTable.Cell(1, 3).Range.Text = if ($isAnswerKey) { "Answer Key" } else { "Term 2" }
    $hdrTable.Cell(1, 3).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 3).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 3).Range.ParagraphFormat.Alignment = 2

    $ftr = $sec.Footers.Item(1)
    $ftr.PageNumbers.Add(1, $false) | Out-Null
    $ftr.Range.Font.Name = "Times New Roman"
    $ftr.Range.Font.Size = 10.5

    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertBreak(7)

    return @{ Doc = $doc; UsableWidth = $usableWidth }
}

function Add-EasyMCQ($qText, $optA, $optB, $ansIdx, $isKey) {
    $pq = Add-Para $qText 11.5 1 0 0 4 2
    $pq.KeepWithNext = -1
    $line = "    a) $optA          b) $optB"
    if ($isKey) {
        $ansText = if ($ansIdx -eq 0) { "a) $optA" } else { "b) $optB" }
        Add-Para "$line     [Answer: $ansText]" 11 1 0 0 0 3 8388608 | Out-Null
    } else {
        Add-Para $line 11 0 0 0 0 3 | Out-Null
    }
}

function Save-DocAndPdf($doc, $baseName) {
    $docxPath = Join-Path $outDir "$baseName.docx"
    $pdfPath  = Join-Path $outDir "$baseName.pdf"
    $doc.SaveAs2([string]$docxPath, 16)
    $doc.ExportAsFixedFormat([string]$pdfPath, 17)
    $doc.Close(0)
    Write-Host "Saved $baseName (.docx & .pdf)"
}

try {
    # ==========================================================
    # PART 1: E-Commerce & Digital Safety
    # ==========================================================
    foreach ($isKey in @($false, $true)) {
        $ctx = New-P4Doc "Part 1" $isKey
        $doc = $ctx.Doc; $uw = $ctx.UsableWidth

        Add-Para "Section A: Circle the Correct Answer (10 x 1 = 10 marks)" 12 1 1 0 2 5 | Out-Null
        Add-EasyMCQ "1. E-Commerce means buying and selling over the:" "Internet" "Telephone" 0 $isKey
        Add-EasyMCQ "2. Ordering a storybook on a phone app is:" "E-Commerce" "Offline Shopping" 0 $isKey
        Add-EasyMCQ "3. Going to a shop by rickshaw to buy vegetables is:" "E-Commerce" "Traditional Shopping" 1 $isKey
        Add-EasyMCQ "4. Who opened an online Cloud Kitchen to cook and sell food from home?" "Madeeha" "Huzefa" 0 $isKey
        Add-EasyMCQ "5. Who bought a sherwani online for Eid that was too big?" "Nilofer" "Younus" 1 $isKey
        Add-EasyMCQ "6. In the heavy rain, the delivery rider kept parcels dry in a:" "waterproof bag" "paper box" 0 $isKey
        Add-EasyMCQ "7. Buying clothes online can be hard because you cannot:" "try them on" "see the picture" 0 $isKey
        Add-EasyMCQ "8. Which animal symbol shows Cyber Bullying in the book?" "A Bull" "A Rabbit" 0 $isKey
        Add-EasyMCQ "9. Which symbol shows Software Piracy in the book?" "A Pirate" "A Doctor" 0 $isKey
        Add-EasyMCQ "10. Who catches criminals on the Internet?" "Cyber Police" "Hackers" 0 $isKey

        Add-Para "Section B: Write Yes or No (5 x 1 = 5 marks)" 12 1 1 0 8 4 | Out-Null
        $yn1 = @(
            @("1. Can people order food and books from home using E-Commerce?", "Yes"),
            @("2. Does E-Commerce work without an Internet connection?", "No"),
            @("3. Does E-Commerce save travel time for buyers?", "Yes"),
            @("4. Should you click on strange discount links from strangers?", "No"),
            @("5. Is it wrong to steal and copy paid software?", "Yes")
        )
        foreach ($item in $yn1) {
            if ($isKey) { Add-Para "$($item[0])  [Answer: $($item[1])]" 11 0 0 0 2 3 8388608 | Out-Null }
            else        { Add-Para "$($item[0])  [________]" 11 0 0 0 2 4 | Out-Null }
        }

        Add-Para "Section C: Fill in the Blanks (5 x 1 = 5 marks)" 12 1 1 0 8 4 | Out-Null
        Add-Para "Word Bank:   [  home   |   Delivery   |   fraud   |   bully   |   safe  ]" 11 1 0 0 0 5 | Out-Null
        $fitb1 = @(
            @("1. Online shopping lets busy parents order groceries from ______________________.", "home"),
            @("2. ______________________ riders bring parcels right to your door.", "Delivery"),
            @("3. Grandma lost 35,000 Taka because of online card ______________________.", "fraud"),
            @("4. Someone who teases or scares others online is a cyber ______________________.", "bully"),
            @("5. Always tell your parents or teacher to stay ______________________ online.", "safe")
        )
        foreach ($item in $fitb1) {
            Add-Para $item[0] 11 0 0 0 2 3 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 10.5 1 0 0 0 3 8388608 | Out-Null }
        }

        $pSecD1 = Add-Para "Section D: Match Column A with Column B (5 x 1 = 5 marks)" 12 1 1 0 8 4
        $pSecD1.KeepWithNext = -1
        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $mTbl1 = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 6, 3)
        $mTbl1.Borders.Enable = 1
        $mTbl1.Columns.Item(1).Width = $uw * 0.28; $mTbl1.Columns.Item(2).Width = $uw * 0.52; $mTbl1.Columns.Item(3).Width = $uw * 0.20
        $mH = @("Column A", "Column B", "Your Match")
        for ($c = 1; $c -le 3; $c++) {
            $cell = $mTbl1.Cell(1, $c).Range; $cell.Text = $mH[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5; $cell.Font.Bold = 1; $cell.ParagraphFormat.Alignment = 1
        }
        $mR1 = @(
            @("1. Buyer",         "a) Person who sells things",                 "1 -> d"),
            @("2. Seller",        "b) Connects computers around the world",     "2 -> a"),
            @("3. Cloud Kitchen", "c) Connects computers in one room/school",   "3 -> e"),
            @("4. Internet",      "d) Person who buys things",                  "4 -> b"),
            @("5. LAN",           "e) Cooking and selling food from home",      "5 -> c")
        )
        for ($r = 0; $r -lt 5; $r++) {
            $mTbl1.Cell($r + 2, 1).Range.Text = $mR1[$r][0]
            $mTbl1.Cell($r + 2, 2).Range.Text = $mR1[$r][1]
            $mTbl1.Cell($r + 2, 3).Range.Text = if ($isKey) { $mR1[$r][2] } else { "" }
            for ($c = 1; $c -le 3; $c++) {
                $cell = $mTbl1.Cell($r + 2, $c).Range; $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5
                if ($c -eq 3) { $cell.ParagraphFormat.Alignment = 1 }
                if ($isKey -and $c -eq 3) { $cell.Font.Bold = 1; $cell.Font.Color = 8388608 }
            }
        }

        Add-Para "Section E: One-Word Answers (5 x 1 = 5 marks)" 12 1 1 0 8 4 | Out-Null
        $vsa1 = @(
            @("1. Write one thing you can buy online:", "Toys / Books / Clothes / Food"),
            @("2. An online seller needs electricity and ______________________:", "Internet"),
            @("3. Which network connects different cities? (LAN / WAN):", "WAN"),
            @("4. Can you touch fabric when buying clothes online? (Yes / No):", "No"),
            @("5. Which is safer for a new online shop? (Cash on Delivery / Card):", "Cash on Delivery")
        )
        foreach ($item in $vsa1) {
            Add-Para $item[0] 11 1 0 0 3 2 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 10.5 0 0 0 0 4 8388608 | Out-Null }
            else        { Add-Para "    Answer: _______________________________________________________________________" 11 0 0 0 0 4 | Out-Null }
        }

        $name = if ($isKey) { "P4_IT_Term2_Part1_VeryEasy_Answer_Key" } else { "P4_IT_Term2_Part1_VeryEasy_Question_Paper" }
        Save-DocAndPdf $doc $name
    }

    # ==========================================================
    # PART 2: MS Word (Window, Formatting, Editing & Shortcuts)
    # ==========================================================
    foreach ($isKey in @($false, $true)) {
        $ctx = New-P4Doc "Part 2" $isKey
        $doc = $ctx.Doc; $uw = $ctx.UsableWidth

        Add-Para "Section A: Circle the Correct Answer (10 x 1 = 10 marks)" 12 1 1 0 2 5 | Out-Null
        Add-EasyMCQ "1. Microsoft Word is a:" "Word Processor" "Web Browser" 0 $isKey
        Add-EasyMCQ "2. Which bar at the top shows the name of your file?" "Title Bar" "Scroll Bar" 0 $isKey
        Add-EasyMCQ "3. What is the big white page where we type words?" "Document Area" "Ruler" 0 $isKey
        Add-EasyMCQ "4. Which tool helps you move up and down a long page?" "Scroll Bar" "Title Bar" 0 $isKey
        Add-EasyMCQ "5. Changing text colour or making it Bold is called:" "Formatting" "Editing" 0 $isKey
        Add-EasyMCQ "6. Fixing a spelling mistake is called:" "Formatting" "Editing" 1 $isKey
        Add-EasyMCQ "7. The [ B ] button makes text:" "Bold (thicker)" "Slanted" 0 $isKey
        Add-EasyMCQ "8. The [ I ] button makes text:" "Underlined" "Italics (slanted)" 1 $isKey
        Add-EasyMCQ "9. The [ U ] button draws a:" "line under text" "box around text" 0 $isKey
        Add-EasyMCQ "10. Which alignment puts a poem title in the middle?" "Center" "Left" 0 $isKey

        Add-Para "Section B: Write Yes or No (5 x 1 = 5 marks)" 12 1 1 0 8 4 | Out-Null
        $yn2 = @(
            @("1. Is the Save button on the Quick Access Toolbar?", "Yes"),
            @("2. Does Backspace erase letters to the LEFT of the cursor?", "Yes"),
            @("3. Does Delete erase letters to the LEFT of the cursor?", "No"),
            @("4. Does Ctrl + S save your MS Word document?", "Yes"),
            @("5. Does Ctrl + Z undo your last mistake?", "Yes")
        )
        foreach ($item in $yn2) {
            if ($isKey) { Add-Para "$($item[0])  [Answer: $($item[1])]" 11 0 0 0 2 3 8388608 | Out-Null }
            else        { Add-Para "$($item[0])  [________]" 11 0 0 0 2 4 | Out-Null }
        }

        Add-Para "Section C: Fill in the Blanks (5 x 1 = 5 marks)" 12 1 1 0 8 4 | Out-Null
        Add-Para "Word Bank:   [  Cursor   |   Redo   |   Save   |   Font Colour   |   Justify  ]" 11 1 0 0 0 5 | Out-Null
        $fitb2 = @(
            @("1. The blinking line on the page where you type is called the ______________________.", "Cursor"),
            @("2. The [ A ] button changes the ______________________ of your letters.", "Font Colour"),
            @("3. ______________________ alignment makes both left and right edges even.", "Justify"),
            @("4. Ctrl + Y is the shortcut key for ______________________.", "Redo"),
            @("5. Always press Ctrl + S often to ______________________ your work.", "Save")
        )
        foreach ($item in $fitb2) {
            Add-Para $item[0] 11 0 0 0 2 3 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 10.5 1 0 0 0 3 8388608 | Out-Null }
        }

        $pSecD2 = Add-Para "Section D: Match the Shortcut Key (5 x 1 = 5 marks)" 12 1 1 0 8 4
        $pSecD2.KeepWithNext = -1
        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $mTbl2 = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 6, 3)
        $mTbl2.Borders.Enable = 1
        $mTbl2.Columns.Item(1).Width = $uw * 0.28; $mTbl2.Columns.Item(2).Width = $uw * 0.52; $mTbl2.Columns.Item(3).Width = $uw * 0.20
        $mH2 = @("Shortcut Key", "What It Does", "Your Match")
        for ($c = 1; $c -le 3; $c++) {
            $cell = $mTbl2.Cell(1, $c).Range; $cell.Text = $mH2[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5; $cell.Font.Bold = 1; $cell.ParagraphFormat.Alignment = 1
        }
        $mR2 = @(
            @("1. Ctrl + N",    "a) Save the document",              "1 -> c"),
            @("2. Ctrl + S",    "b) Redo action",                    "2 -> a"),
            @("3. Ctrl + Z",    "c) Open a New document",            "3 -> e"),
            @("4. Ctrl + Y",    "d) Go to the top of the document",  "4 -> b"),
            @("5. Ctrl + Home", "e) Undo last action",               "5 -> d")
        )
        for ($r = 0; $r -lt 5; $r++) {
            $mTbl2.Cell($r + 2, 1).Range.Text = $mR2[$r][0]
            $mTbl2.Cell($r + 2, 2).Range.Text = $mR2[$r][1]
            $mTbl2.Cell($r + 2, 3).Range.Text = if ($isKey) { $mR2[$r][2] } else { "" }
            for ($c = 1; $c -le 3; $c++) {
                $cell = $mTbl2.Cell($r + 2, $c).Range; $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5
                if ($c -eq 3) { $cell.ParagraphFormat.Alignment = 1 }
                if ($isKey -and $c -eq 3) { $cell.Font.Bold = 1; $cell.Font.Color = 8388608 }
            }
        }

        Add-Para "Section E: Easy Cursor & Key Questions (5 x 1 = 5 marks)" 12 1 1 0 8 4 | Out-Null
        $vsa2 = @(
            @("1. In 'C A | T', which letter is erased if you press Backspace?", "A"),
            @("2. In 'C A | T', which letter is erased if you press Delete?", "T"),
            @("3. In 'D O | G', which letter is erased if you press Backspace?", "O"),
            @("4. In 'D O | G', which letter is erased if you press Delete?", "G"),
            @("5. Write one shortcut key you learned in MS Word:", "Ctrl + S / Ctrl + Z / Ctrl + N / Ctrl + Y")
        )
        foreach ($item in $vsa2) {
            Add-Para $item[0] 11 1 0 0 3 2 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 10.5 0 0 0 0 4 8388608 | Out-Null }
            else        { Add-Para "    Answer: _______________________________________________________________________" 11 0 0 0 0 4 | Out-Null }
        }

        $name = if ($isKey) { "P4_IT_Term2_Part2_VeryEasy_Answer_Key" } else { "P4_IT_Term2_Part2_VeryEasy_Question_Paper" }
        Save-DocAndPdf $doc $name
    }
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
