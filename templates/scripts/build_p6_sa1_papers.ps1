$ErrorActionPreference = "Stop"

$outDir = "D:\School 26-27\05 - Primary 6\term 2\SA1_Exam_Papers"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$logoPath = "C:\Users\CS\.gemini\antigravity\brain\08125400-0bbe-4206-95f4-413793772330\scratch\logo.png"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function Add-Para($doc, $text, $size = 11, $bold = 0, $underline = 0, $align = 0, $sb = 2, $sa = 3, $color = 0, $keepNext = 0) {
    $rng = $doc.Content
    $rng.Collapse(0)
    $rng.Text = [string]$text
    $rng.Font.Name = "Times New Roman"
    $rng.Font.Size = [single]$size
    $rng.Font.Bold = [int]$bold
    $rng.Font.Underline = [int]$underline
    $rng.Font.Color = [int]$color
    $pf = $rng.ParagraphFormat
    $pf.Alignment = [int]$align
    $pf.SpaceBefore = [single]$sb
    $pf.SpaceAfter = [single]$sa
    $pf.LineSpacingRule = 0
    $pf.KeepWithNext = if ($keepNext -ne 0) { -1 } else { 0 }
    $rng.InsertParagraphAfter() | Out-Null
    return $pf
}

function Set-TblPadding($tbl, $top = 2, $bottom = 2, $left = 5, $right = 5) {
    $tbl.TopPadding = $top
    $tbl.BottomPadding = $bottom
    $tbl.LeftPadding = $left
    $tbl.RightPadding = $right
}

function New-BaseExamDoc($partLabel, $isAnswerKey) {
    $doc = $word.Documents.Add()
    $sec = $doc.Sections.Item(1)
    $ps = $sec.PageSetup
    $ps.PaperSize = 7 # A4
    $ps.TopMargin = 46
    $ps.BottomMargin = 42
    $ps.LeftMargin = 50
    $ps.RightMargin = 50
    $ps.HeaderDistance = 20
    $ps.FooterDistance = 20
    $ps.DifferentFirstPageHeaderFooter = -1

    $usableWidth = $ps.PageWidth - $ps.LeftMargin - $ps.RightMargin

    # ---- COVER PAGE (Page 1) ----
    if (Test-Path $logoPath) {
        $pLogo = $doc.Content.Paragraphs.Item(1)
        $pLogo.Alignment = 1
        $pLogo.SpaceBefore = 4
        $pLogo.SpaceAfter = 14
        $shape = $pLogo.Range.InlineShapes.AddPicture($logoPath, $false, $true)
        $shape.LockAspectRatio = -1
        $shape.Width = 220
        $pLogo.Range.InsertParagraphAfter() | Out-Null
    } else {
        Add-Para $doc "Singapore School Kinderland" 16 1 0 1 10 12 | Out-Null
    }

    Add-Para $doc "Semestral Assessment 1" 16 1 0 1 16 10 | Out-Null
    Add-Para $doc "Primary 6" 14 1 0 1 6 10 | Out-Null
    Add-Para $doc "Information Technology" 14 1 0 1 6 10 | Out-Null
    $partTitle = if ($isAnswerKey) { "$partLabel  (Answer Key)" } else { $partLabel }
    Add-Para $doc $partTitle 14 1 1 1 6 10 | Out-Null
    Add-Para $doc "2026-2027" 13 1 0 1 6 34 | Out-Null

    Add-Para $doc "Date: __________________________          Name: _____________________________________" 11.5 1 0 0 10 34 | Out-Null

    Add-Para $doc "Instructions:" 12 1 0 0 8 8 | Out-Null
    Add-Para $doc "    $([char]0x2022)  Read all questions carefully before answering." 11.5 0 0 0 2 6 | Out-Null
    Add-Para $doc "    $([char]0x2022)  Show all necessary working clearly within the spaces provided." 11.5 0 0 0 2 6 | Out-Null
    Add-Para $doc "    $([char]0x2022)  Check your answers carefully before submitting the question paper." 11.5 0 0 0 2 70 | Out-Null

    # Right-aligned Marks Table matching P6 blank template
    $endR = $doc.Content; $endR.Collapse(0)
    $mTbl = $doc.Tables.Add($endR, 4, 2)
    $mTbl.Rows.Alignment = 2 # Right aligned
    $mTbl.Borders.Enable = 1
    Set-TblPadding $mTbl 5 5 8 8
    $mTbl.Columns.Item(1).Width = 115
    $mTbl.Columns.Item(2).Width = 55

    $marksRows = @(
        @("Total marks", "35"),
        @($partLabel, "30"),
        @("CW", "5"),
        @("Marks Obtained", "")
    )
    for ($r = 1; $r -le 4; $r++) {
        $c1 = $mTbl.Cell($r, 1).Range
        $c1.Text = $marksRows[$r - 1][0]
        $c1.Font.Name = "Times New Roman"; $c1.Font.Size = 11; $c1.Font.Bold = 1
        $c1.ParagraphFormat.Alignment = 0
        $c1.ParagraphFormat.SpaceBefore = 1; $c1.ParagraphFormat.SpaceAfter = 1

        $c2 = $mTbl.Cell($r, 2).Range
        $c2.Text = $marksRows[$r - 1][1]
        $c2.Font.Name = "Times New Roman"; $c2.Font.Size = 11; $c2.Font.Bold = 1
        $c2.ParagraphFormat.Alignment = 1
        $c2.ParagraphFormat.SpaceBefore = 1; $c2.ParagraphFormat.SpaceAfter = 1
    }
    # Diagonal slash in Marks Obtained value cell (-8 = wdBorderDiagonalUp)
    $mTbl.Cell(4, 2).Borders.Item(-8).LineStyle = 1

    # Header & Footer for pages 2+
    $hdr = $sec.Headers.Item(1)
    $hdrTable = $hdr.Range.Tables.Add($hdr.Range, 1, 3)
    $hdrTable.Borders.Enable = 0
    $hdrTable.PreferredWidthType = 3
    $hdrTable.PreferredWidth = $usableWidth
    $hdrTable.Columns.Item(1).Width = $usableWidth * 0.22
    $hdrTable.Columns.Item(2).Width = $usableWidth * 0.56
    $hdrTable.Columns.Item(3).Width = $usableWidth * 0.22

    $hdrTable.Cell(1, 1).Range.Text = "P6"
    $hdrTable.Cell(1, 1).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 1).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.Text = "Information Technology ($partLabel)"
    $hdrTable.Cell(1, 2).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 2).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.ParagraphFormat.Alignment = 1
    $hdrTable.Cell(1, 3).Range.Text = if ($isAnswerKey) { "SA-1 (Key)" } else { "SA-1" }
    $hdrTable.Cell(1, 3).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 3).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 3).Range.ParagraphFormat.Alignment = 2

    $ftr = $sec.Footers.Item(1)
    $ftr.PageNumbers.Add(1, $false) | Out-Null
    $ftr.Range.Font.Name = "Times New Roman"
    $ftr.Range.Font.Size = 10.5

    # Page break to Page 2
    $brk = $doc.Content; $brk.Collapse(0)
    $brk.InsertBreak(7)

    return @{ Doc = $doc; UsableWidth = $usableWidth }
}

function Add-MCQGrid($doc, $uw, $qText, $opts, $ansIdx = -1, $isKey = $false) {
    Add-Para $doc $qText 10.5 1 0 0 4 1 0 1 | Out-Null

    $endR = $doc.Content; $endR.Collapse(0)
    $tbl = $doc.Tables.Add($endR, 2, 2)
    $tbl.Borders.Enable = 0
    $tbl.AllowAutoFit = $false
    Set-TblPadding $tbl 1 1 14 4
    $tbl.Columns.Item(1).Width = $uw * 0.50
    $tbl.Columns.Item(2).Width = $uw * 0.50

    $labels = @("i.", "ii.", "iii.", "iv.")
    $coords = @(@(1,1), @(1,2), @(2,1), @(2,2))
    for ($k = 0; $k -lt 4; $k++) {
        $r = $coords[$k][0]; $c = $coords[$k][1]
        $cellR = $tbl.Cell($r, $c).Range
        $txt = "$($labels[$k])  $($opts[$k])"
        if ($isKey -and $k -eq $ansIdx) {
            $cellR.Text = "$txt  [CORRECT]"
            $cellR.Font.Bold = 1
            $cellR.Font.Color = 8388608
        } else {
            $cellR.Text = $txt
            $cellR.Font.Bold = 0
            $cellR.Font.Color = 0
        }
        $cellR.Font.Name = "Times New Roman"
        $cellR.Font.Size = [single]10.5
        $cellR.ParagraphFormat.SpaceBefore = [single]0
        $cellR.ParagraphFormat.SpaceAfter = [single]1
        if ($r -eq 1) { $cellR.ParagraphFormat.KeepWithNext = -1 }
    }
    $afterR = $doc.Content; $afterR.Collapse(0)
    $afterR.Font.Size = [single]3
    $afterR.ParagraphFormat.SpaceBefore = [single]0
    $afterR.ParagraphFormat.SpaceAfter = [single]1
}

function Save-DocAndPdf($doc, $baseName) {
    $docxPath = Join-Path $outDir "$baseName.docx"
    $pdfPath  = Join-Path $outDir "$baseName.pdf"
    $doc.SaveAs2([string]$docxPath, 16)
    $doc.ExportAsFixedFormat([string]$pdfPath, 17)
    $doc.Close([ref]0) | Out-Null
    Write-Host "Saved $baseName (.docx & .pdf)"
}

try {
    # ==========================================================
    # 1. PART 1: Chapter 2 - OpenOffice I (Writer & Impress)
    #    Marks: A(6) + B(6) + C(6) + D(5) + E(7) = 30 (+ 5 CW = 35)
    # ==========================================================
    foreach ($isKey in @($false, $true)) {
        $ctx = New-BaseExamDoc "Part 1" $isKey
        $doc = $ctx.Doc
        $uw  = $ctx.UsableWidth

        # SECTION A (6 marks)
        Add-Para $doc "Section A: Multiple Choice Questions (6 x 1 = 6 marks)" 11.5 1 1 0 2 2 0 1 | Out-Null
        Add-Para $doc "For questions 1-6, four options are given. Circle the correct option (i, ii, iii, or iv)." 10.5 0 0 0 0 3 0 1 | Out-Null

        Add-MCQGrid $doc $uw "1. Which OpenOffice component is a word processor used to create letters and documents?" @("OpenOffice Calc", "OpenOffice Writer", "OpenOffice Impress", "OpenOffice Base") 1 $isKey
        Add-MCQGrid $doc $uw "2. What default filename appears on the Title Bar when a new OpenOffice Writer document opens?" @("Document 1", "Book 1", "Untitled 1", "Presentation 1") 2 $isKey
        Add-MCQGrid $doc $uw "3. Which keyboard shortcut turns the Horizontal and Vertical Rulers on or off in Writer?" @("Ctrl + R", "Ctrl + Shift + R", "Shift + Enter", "Ctrl + S") 1 $isKey
        Add-MCQGrid $doc $uw "4. Which Impress view shows slide thumbnails in a grid so you can easily rearrange or delete slides?" @("Normal View", "Outline View", "Slide Sorter View", "Notes View") 2 $isKey
        Add-MCQGrid $doc $uw "5. What is the default file extension of a presentation saved in OpenOffice Impress?" @(".odt", ".ods", ".odb", ".odp") 3 $isKey
        Add-MCQGrid $doc $uw "6. Which key on the keyboard immediately stops and exits a running Slide Show?" @("F5", "Esc", "Enter", "Tab") 1 $isKey

        # SECTION B (6 marks)
        Add-Para $doc "Section B: Fill in the Blanks (6 x 1 = 6 marks)" 11.5 1 1 0 7 2 0 1 | Out-Null
        Add-Para $doc "Word Bank:   [  .odt   |   F5   |   Shift + Enter   |   Paste Special   |   Bullets and Numbering   |   Master  ]" 10.5 1 0 0 1 4 0 1 | Out-Null

        $p1Fitb = @(
            @("1. A document saved in OpenOffice Writer uses the default file extension ______________________.", ".odt"),
            @("2. Pressing ______________________ inserts a line break without starting a new paragraph.", "Shift + Enter"),
            @("3. The ______________________ command in the Edit menu lets you paste copied text without formatting.", "Paste Special"),
            @("4. To create ordered or unordered lists in Writer, select ______________________ from the Format menu.", "Bullets and Numbering"),
            @("5. To give every slide a uniform background, logo, or footer, edit the Slide ______________________.", "Master"),
            @("6. Pressing the ______________________ function key starts the Slide Show from the first slide.", "F5")
        )
        foreach ($item in $p1Fitb) {
            if ($isKey) {
                Add-Para $doc $item[0] 10.5 0 0 0 1 1 0 1 | Out-Null
                Add-Para $doc "    Answer: $($item[1])" 10.5 1 0 0 0 3 8388608 | Out-Null
            } else {
                Add-Para $doc $item[0] 10.5 0 0 0 1 3 | Out-Null
            }
        }

        # SECTION C (6 marks)
        Add-Para $doc "Section C: State True or False (6 x 1 = 6 marks)" 11.5 1 1 0 7 3 0 1 | Out-Null
        $p1Tf = @(
            @("1. Apache OpenOffice requires a paid license before it can be downloaded or installed.", "False"),
            @("2. In Writer, Undo (Ctrl + Z) reverses your last action, and Restore (Ctrl + Y) reverses Undo.", "True"),
            @("3. The Save As... option lets you save an existing document under a new filename or location.", "True"),
            @("4. Handout View in OpenOffice Impress lets you print 1, 2, 3, 4, 6, or 9 slides on a single page.", "True"),
            @("5. Slide Transition effects are applied to individual text boxes and pictures inside one slide.", "False"),
            @("6. Drag-and-drop can only move selected text; holding Ctrl while dragging will not copy it.", "False")
        )
        foreach ($item in $p1Tf) {
            if ($isKey) {
                Add-Para $doc "$($item[0])   [Answer: $($item[1])]" 10.5 0 0 0 1 3 8388608 | Out-Null
            } else {
                Add-Para $doc "$($item[0])   [__________]" 10.5 0 0 0 1 3 | Out-Null
            }
        }

        # SECTION D (5 marks)
        Add-Para $doc "Section D: Match Column A with Column B (5 x 1 = 5 marks)" 11.5 1 1 0 8 4 0 1 | Out-Null
        $endR = $doc.Content; $endR.Collapse(0)
        $mchTbl = $doc.Tables.Add($endR, 6, 3)
        $mchTbl.Borders.Enable = 1
        Set-TblPadding $mchTbl 5 5 6 6
        $mchTbl.Columns.Item(1).Width = $uw * 0.28
        $mchTbl.Columns.Item(2).Width = $uw * 0.56
        $mchTbl.Columns.Item(3).Width = $uw * 0.16

        $mchTbl.Cell(1,1).Range.Text = "Column A (Feature / View)"; $mchTbl.Cell(1,1).Range.Font.Bold = 1
        $mchTbl.Cell(1,2).Range.Text = "Column B (Description)"; $mchTbl.Cell(1,2).Range.Font.Bold = 1
        $mchTbl.Cell(1,3).Range.Text = "Answer"; $mchTbl.Cell(1,3).Range.Font.Bold = 1
        for ($c = 1; $c -le 3; $c++) {
            $mchTbl.Cell(1,$c).Range.Font.Name = "Times New Roman"
            $mchTbl.Cell(1,$c).Range.Font.Size = 10.5
            $mchTbl.Cell(1,$c).Range.ParagraphFormat.KeepWithNext = -1
        }
        $mchTbl.Cell(1,3).Range.ParagraphFormat.Alignment = 1

        $mchRows = @(
            @("1. Normal View", "a) Adds Entrance, Emphasis, or Exit effects to slide objects", "1 -> c"),
            @("2. Outline View", "b) Displays how a document will look when printed on paper", "2 -> e"),
            @("3. Custom Animation", "c) Main workspace view for creating and editing individual slides", "3 -> a"),
            @("4. Change Case", "d) Switches selected text between UPPERCASE, lowercase, etc.", "4 -> d"),
            @("5. Page Preview", "e) Shows only slide titles and text points for quick text editing", "5 -> b")
        )
        for ($r = 0; $r -lt 5; $r++) {
            $ri = $r + 2
            $mchTbl.Cell($ri,1).Range.Text = $mchRows[$r][0]
            $mchTbl.Cell($ri,2).Range.Text = $mchRows[$r][1]
            $mchTbl.Cell($ri,3).Range.Text = if ($isKey) { $mchRows[$r][2] } else { "" }
            for ($c = 1; $c -le 3; $c++) {
                $mchTbl.Cell($ri,$c).Range.Font.Name = "Times New Roman"
                $mchTbl.Cell($ri,$c).Range.Font.Size = 10.5
                $mchTbl.Cell($ri,$c).Range.ParagraphFormat.SpaceBefore = 0
                $mchTbl.Cell($ri,$c).Range.ParagraphFormat.SpaceAfter = 1
                if ($c -eq 3) {
                    $mchTbl.Cell($ri,$c).Range.ParagraphFormat.Alignment = 1
                    if ($isKey) { $mchTbl.Cell($ri,$c).Range.Font.Bold = 1; $mchTbl.Cell($ri,$c).Range.Font.Color = 8388608 }
                }
            }
        }

        # SECTION E (7 marks)
        Add-Para $doc "Section E: Short Answer Questions (7 marks)" 11.5 1 1 0 14 6 0 1 | Out-Null

        Add-Para $doc "1. Explain the difference between Slide Transition and Custom Animation in OpenOffice Impress. (2 marks)" 10.5 1 0 0 6 4 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "  - Slide Transition is a visual effect that plays when moving from one whole slide to the next during a Slide Show." 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para $doc "  - Custom Animation applies visual effects (Entrance, Emphasis, Exit, Motion Paths) to individual objects within a slide." 10.5 0 0 0 0 8 8388608 | Out-Null
        } else {
            Add-Para $doc "  ___________________________________________________________________________________________" 10.5 0 0 0 4 10 | Out-Null
            Add-Para $doc "  ___________________________________________________________________________________________" 10.5 0 0 0 4 10 | Out-Null
            Add-Para $doc "  ___________________________________________________________________________________________" 10.5 0 0 0 4 12 | Out-Null
        }

        Add-Para $doc "2. Name the three main component areas of the OpenOffice Impress window. (3 marks)" 10.5 1 0 0 6 4 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "  1) Slides Pane   2) Workspace   3) Task Pane  (1 mark each)" 10.5 0 0 0 0 8 8388608 | Out-Null
        } else {
            Add-Para $doc "  i)  ______________________________________    ii)  ______________________________________" 10.5 0 0 0 4 12 | Out-Null
            Add-Para $doc "  iii) _____________________________________" 10.5 0 0 0 4 14 | Out-Null
        }

        Add-Para $doc "3. State any two ways to start a Slide Show in OpenOffice Impress. (2 marks)" 10.5 1 0 0 6 4 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "  - Any two: (a) Menu: Slide Show -> Slide Show; (b) Press F5; (c) Click Slide Show icon on the toolbar." 10.5 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para $doc "  1) _______________________________________________________________________________________" 10.5 0 0 0 4 12 | Out-Null
            Add-Para $doc "  2) _______________________________________________________________________________________" 10.5 0 0 0 4 10 | Out-Null
        }

        $name = if ($isKey) { "P6_IT_SA1_Part1_Answer_Key" } else { "P6_IT_SA1_Part1_Question_Paper" }
        Save-DocAndPdf $doc $name
    }

    # ==========================================================
    # 2. PART 2: Chapter 3 - OpenOffice II (Calc & Base)
    #    Marks: A(6) + B(6) + C(5) + D(7) + E(6) = 30 (+ 5 CW = 35)
    # ==========================================================
    foreach ($isKey in @($false, $true)) {
        $ctx = New-BaseExamDoc "Part 2" $isKey
        $doc = $ctx.Doc
        $uw  = $ctx.UsableWidth

        # SECTION A (6 marks)
        Add-Para $doc "Section A: Multiple Choice Questions (6 x 1 = 6 marks)" 11.5 1 1 0 2 2 0 1 | Out-Null
        Add-Para $doc "For questions 1-6, four options are given. Circle the correct option (i, ii, iii, or iv)." 10.5 0 0 0 0 3 0 1 | Out-Null

        Add-MCQGrid $doc $uw "1. What is the default file extension of a spreadsheet file saved in OpenOffice Calc?" @(".odt", ".ods", ".odp", ".odb") 1 $isKey
        Add-MCQGrid $doc $uw "2. Which cell address identifies the bottom-right last cell of an OpenOffice Calc worksheet?" @("Z1000", "XFD1048576", "AMJ1048576", "IV65536") 2 $isKey
        Add-MCQGrid $doc $uw "3. In OpenOffice Calc, what does it mean when a numeric cell displays '###'?" @("Invalid formula name", "Division by zero", "Column width is too narrow", "Cell contains text") 2 $isKey
        Add-MCQGrid $doc $uw "4. Which symbol must every formula or function in OpenOffice Calc begin with?" @("+", "=", ":", ";") 1 $isKey
        Add-MCQGrid $doc $uw "5. What value does the function =COUNT(B2:B8) return in OpenOffice Calc?" @("Sum of cells B2 to B8", "Count of numeric cells in B2:B8", "Largest number in B2:B8", "Average of B2:B8") 1 $isKey
        Add-MCQGrid $doc $uw "6. Which OpenOffice Base object displays formatted, printable data from tables or queries?" @("Report", "Field", "Tuple", "Record") 0 $isKey

        # SECTION B (6 marks)
        Add-Para $doc "Section B: Fill in the Blanks (6 x 1 = 6 marks)" 11.5 1 1 0 7 2 0 1 | Out-Null
        Add-Para $doc "Word Bank:   [  .odb   |   Tuples   |   AutoFill   |   Primary Key   |   Ctrl + Home   |   RDBMS  ]" 10.5 1 0 0 1 4 0 1 | Out-Null

        $p2Fitb = @(
            @("1. Pressing ______________________ immediately moves the cell cursor back to cell A1.", "Ctrl + Home"),
            @("2. Dragging the small corner ______________________ handle fills a series such as Monday, Tuesday, Wednesday.", "AutoFill"),
            @("3. OpenOffice Base is a Relational Database Management System (______________________) for managing related tables.", "RDBMS"),
            @("4. A database saved in OpenOffice Base has the default file extension ______________________.", ".odb"),
            @("5. The horizontal rows of records inside a database table are also called ______________________.", "Tuples"),
            @("6. A ______________________ uniquely identifies every record in a table and disallows duplicate values.", "Primary Key")
        )
        foreach ($item in $p2Fitb) {
            if ($isKey) {
                Add-Para $doc $item[0] 10.5 0 0 0 1 1 0 1 | Out-Null
                Add-Para $doc "    Answer: $($item[1])" 10.5 1 0 0 0 3 8388608 | Out-Null
            } else {
                Add-Para $doc $item[0] 10.5 0 0 0 2 6 | Out-Null
            }
        }

        # SECTION C (5 marks)
        Add-Para $doc "Section C: State True or False (5 x 1 = 5 marks)" 11.5 1 1 0 9 4 0 1 | Out-Null
        $p2Tf = @(
            @("1. By default in Calc, text entries are left-aligned while numbers are right-aligned.", "True"),
            @("2. The range covering cells B2 through B10 is written as B2;B10.", "False"),
            @("3. You can rename Sheet1 by right-clicking its sheet tab and choosing Rename Sheet...", "True"),
            @("4. Once saved in OpenOffice Base, a table's structure can never be edited later.", "False"),
            @("5. Calc formulas cannot perform arithmetic calculations on text values.", "True")
        )
        foreach ($item in $p2Tf) {
            if ($isKey) {
                Add-Para $doc "$($item[0])   [Answer: $($item[1])]" 10.5 0 0 0 1 3 8388608 | Out-Null
            } else {
                Add-Para $doc "$($item[0])   [__________]" 10.5 0 0 0 2 6 | Out-Null
            }
        }

        # Keep Section D table + all 4 questions + Section E together on Page 3
        if (-not $isKey) {
            $brkD = $doc.Content; $brkD.Collapse(0)
            $brkD.InsertBreak(7)
        }

        # SECTION D (7 marks) - Practical Spreadsheet Table
        Add-Para $doc "Section D: Practical Spreadsheet Analysis - OpenOffice Calc (7 marks)" 11.5 1 1 0 4 3 0 1 | Out-Null
        Add-Para $doc "Study the OpenOffice Calc Bookshop worksheet below and answer questions 1 to 4." 10.5 0 0 0 0 4 0 1 | Out-Null

        $endR = $doc.Content; $endR.Collapse(0)
        $cTbl = $doc.Tables.Add($endR, 8, 5)
        $cTbl.Borders.Enable = 1
        Set-TblPadding $cTbl 2 2 5 5
        $cTbl.Columns.Item(1).Width = $uw * 0.08
        $cTbl.Columns.Item(2).Width = $uw * 0.34
        $cTbl.Columns.Item(3).Width = $uw * 0.20
        $cTbl.Columns.Item(4).Width = $uw * 0.16
        $cTbl.Columns.Item(5).Width = $uw * 0.22

        $cGrid = @(
            @("", "A", "B", "C", "D"),
            @("1", "Item", "Unit Price ($)", "Quantity", "Total ($)"),
            @("2", "Notebook", "15", "4", "60"),
            @("3", "Geometry Box", "80", "2", "160"),
            @("4", "Colour Pencils", "50", "3", "150"),
            @("5", "Eraser Pack", "10", "5", "[  Cell D5  ]"),
            @("6", "Grand Total", "", "", "[  Cell D6  ]"),
            @("7", "Highest Total", "", "", "[  Cell D7  ]")
        )
        for ($r = 0; $r -lt 8; $r++) {
            for ($c = 0; $c -lt 5; $c++) {
                $cellR = $cTbl.Cell($r + 1, $c + 1).Range
                $cellR.Text = $cGrid[$r][$c]
                $cellR.Font.Name = "Times New Roman"
                $cellR.Font.Size = 10
                $cellR.ParagraphFormat.SpaceBefore = 0
                $cellR.ParagraphFormat.SpaceAfter = 1
                if ($r -le 1 -or $c -eq 0) { $cellR.Font.Bold = 1 }
                if ($r -eq 0 -or $c -eq 0 -or $c -ge 2) { $cellR.ParagraphFormat.Alignment = 1 }
                if ($r -eq 0) { $cellR.Shading.BackgroundPatternColor = 15132390 }
                if ($r -lt 7) { $cellR.ParagraphFormat.KeepWithNext = -1 }
            }
        }

        Add-Para $doc "1. Write the exact Calc formula for cell D5 (Eraser Pack Total) and state its calculated result. (2 marks)" 10.5 1 0 0 6 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "   Formula: =B5*C5 (1 mark)    Result: 50 (1 mark)" 10.5 0 0 0 0 3 8388608 | Out-Null
        } else {
            Add-Para $doc "   Formula: ___________________________      Calculated Result: ______________" 10.5 0 0 0 2 7 | Out-Null
        }

        Add-Para $doc "2. Write the Calc function for cell D6 to find the Grand Total of cells D2 to D5. (2 marks)" 10.5 1 0 0 4 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "   =SUM(D2:D5)  (Result = 420)" 10.5 0 0 0 0 3 8388608 | Out-Null
        } else {
            Add-Para $doc "   Function in D6: _________________________________________________________" 10.5 0 0 0 2 7 | Out-Null
        }

        Add-Para $doc "3. Write the Calc function for cell D7 to display the Highest Total among D2:D5. (1 mark)" 10.5 1 0 0 4 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "   =MAX(D2:D5)  (Result = 160)" 10.5 0 0 0 0 3 8388608 | Out-Null
        } else {
            Add-Para $doc "   Function in D7: _________________________________________________________" 10.5 0 0 0 2 7 | Out-Null
        }

        Add-Para $doc "4. Write an =IF(...) function that displays 'PASS' if score in cell E2 is above 40, else 'FAIL'. (2 marks)" 10.5 1 0 0 4 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc '   =IF(E2>40;"PASS";"FAIL")   [OpenOffice Calc uses semicolons ; between arguments]' 10.5 0 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para $doc "   Function: _______________________________________________________________" 10.5 0 0 0 2 8 | Out-Null
        }

        # SECTION E (6 marks) - OpenOffice Base
        Add-Para $doc "Section E: Database Design - OpenOffice Base (6 marks)" 11.5 1 1 0 10 3 0 1 | Out-Null
        Add-Para $doc "A school library creates a 'Books' table in OpenOffice Base with the fields: Book_ID, Book_Title, Price, Available." 10.5 0 0 0 0 4 0 1 | Out-Null

        Add-Para $doc "1. Suggest a suitable Base Field Data Type for: (a) Price   (b) Available  (2 marks)" 10.5 1 0 0 4 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "   (a) Price: Decimal [DECIMAL] or Number [NUMERIC]   (b) Available: Yes/No [BOOLEAN]" 10.5 0 0 0 0 3 8388608 | Out-Null
        } else {
            Add-Para $doc "   (a) Price: ___________________________    (b) Available: ___________________________" 10.5 0 0 0 2 7 | Out-Null
        }

        Add-Para $doc "2. Which field above should be chosen as the Primary Key, and why? (2 marks)" 10.5 1 0 0 4 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "   Book_ID (1m); because each book needs a unique identifier and a Primary Key prevents duplicates or blanks (1m)." 10.5 0 0 0 0 3 8388608 | Out-Null
        } else {
            Add-Para $doc "   Field: _______________________  Reason: _________________________________________________" 10.5 0 0 0 2 7 | Out-Null
            Add-Para $doc "   _________________________________________________________________________________________" 10.5 0 0 0 2 7 | Out-Null
        }

        Add-Para $doc "3. Name any two database objects in OpenOffice Base (other than Tables) and state the use of one. (2 marks)" 10.5 1 0 0 4 2 0 1 | Out-Null
        if ($isKey) {
            Add-Para $doc "   Objects (any 2): Forms, Queries, Reports (1m). Use (any 1): Forms allow easy data entry/editing; Queries filter/search data; Reports format data for printing (1m)." 10.5 0 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para $doc "   Objects: ________________________________________________________________________________" 10.5 0 0 0 2 7 | Out-Null
            Add-Para $doc "   Use: ____________________________________________________________________________________" 10.5 0 0 0 2 6 | Out-Null
        }

        $name = if ($isKey) { "P6_IT_SA1_Part2_Answer_Key" } else { "P6_IT_SA1_Part2_Question_Paper" }
        Save-DocAndPdf $doc $name
    }
}
catch {
    Write-Host "ERROR: $_"
    throw
}
finally {
    if ($word) { $word.Quit([ref]0) | Out-Null }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
Write-Host "ALL DONE!"
