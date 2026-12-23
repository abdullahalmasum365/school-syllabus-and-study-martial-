$ErrorActionPreference = "Stop"

$outDir   = "D:\School 26-27\02 - Primary 2\Term 3"
$logoPath = "D:\School 26-27\02 - Primary 2\Term 3\assets\logo.png"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function Rgb($r, $g, $b) {
    return ($r + ($g * 256) + ($b * 65536))
}

try {
    # ==========================================================
    # 1. P2 TERM 3 SYLLABUS (2 Chapters Only)
    # ==========================================================
    $docS = $word.Documents.Add()
    $secS = $docS.Sections.Item(1)
    $secS.PageSetup.PaperSize = 7 # A4
    $secS.PageSetup.TopMargin = 42
    $secS.PageSetup.BottomMargin = 42
    $secS.PageSetup.LeftMargin = 42
    $secS.PageSetup.RightMargin = 42
    $uwS = $secS.PageSetup.PageWidth - $secS.PageSetup.LeftMargin - $secS.PageSetup.RightMargin

    # Logo
    $pLogo = $docS.Content.Paragraphs.Item(1)
    $pLogo.Alignment = 1; $pLogo.SpaceBefore = 0; $pLogo.SpaceAfter = 6
    $sh = $pLogo.Range.InlineShapes.AddPicture($logoPath)
    $sh.LockAspectRatio = -1; $sh.Width = 75

    function Add-SPara($text, $size = 10.5, $bold = 0, $italic = 0, $align = 1, $sb = 0, $sa = 4, $color = 0) {
        $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $p = $docS.Content.Paragraphs.Last; $r = $p.Range
        $r.Text = $text; $r.Font.Name = "Calibri"; $r.Font.Size = [float]$size
        $r.Font.Bold = $bold; $r.Font.Italic = $italic
        if ($color -ne 0) { $r.Font.Color = $color }
        $p.Alignment = $align; $p.SpaceBefore = [float]$sb; $p.SpaceAfter = [float]$sa
        return $p
    }

    Add-SPara "SINGAPORE SCHOOL KINDERLAND" 16 1 0 1 0 2 (Rgb 27 94 32) | Out-Null
    Add-SPara "Department of Information Technology & Computer Science" 10.5 0 0 1 0 6 (Rgb 60 60 60) | Out-Null

    # Banner pill
    $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $bTbl = $docS.Tables.Add($docS.Content.Paragraphs.Last.Range, 1, 1)
    $bTbl.Rows.Alignment = 1
    $bTbl.PreferredWidthType = 3; $bTbl.PreferredWidth = $uwS * 0.72
    $bTbl.Borders.Enable = 0
    $bCell = $bTbl.Cell(1, 1)
    $bCell.Shading.BackgroundPatternColor = (Rgb 27 94 32)
    $bCell.Range.Text = "ACADEMIC YEAR 2026-2027 · PRIMARY 2 TERM 3 SYLLABUS OUTLINE"
    $bCell.Range.Font.Name = "Calibri"; $bCell.Range.Font.Size = 10; $bCell.Range.Font.Bold = 1
    $bCell.Range.Font.Color = (Rgb 255 255 255)
    $bCell.Range.ParagraphFormat.Alignment = 1
    $bCell.Range.ParagraphFormat.SpaceBefore = 3; $bCell.Range.ParagraphFormat.SpaceAfter = 3

    Add-SPara "" 6 0 0 0 0 6 | Out-Null

    # Syllabus Table (Header + 2 Chapters ONLY)
    $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $sTbl = $docS.Tables.Add($docS.Content.Paragraphs.Last.Range, 3, 4)
    $sTbl.Borders.Enable = 1
    $sTbl.Borders.InsideColor = (Rgb 180 200 180)
    $sTbl.Borders.OutsideColor = (Rgb 27 94 32)
    $sTbl.PreferredWidthType = 3; $sTbl.PreferredWidth = $uwS
    $sTbl.Columns.Item(1).Width = $uwS * 0.13
    $sTbl.Columns.Item(2).Width = $uwS * 0.25
    $sTbl.Columns.Item(3).Width = $uwS * 0.47
    $sTbl.Columns.Item(4).Width = $uwS * 0.15

    $sHeaders = @("Class / Grade", "Term 3 Chapters & Book Pages", "Core Topics & Learning Scope", "Status")
    for ($c = 1; $c -le 4; $c++) {
        $cell = $sTbl.Cell(1, $c)
        $cell.Shading.BackgroundPatternColor = (Rgb 27 94 32)
        $cell.VerticalAlignment = 1
        $cell.Range.Text = $sHeaders[$c - 1]
        $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = 10; $cell.Range.Font.Bold = 1
        $cell.Range.Font.Color = (Rgb 255 255 255)
        $cell.Range.ParagraphFormat.Alignment = 1
        $cell.Range.ParagraphFormat.SpaceBefore = 4; $cell.Range.ParagraphFormat.SpaceAfter = 4
    }

    $sRows = @(
        @(
            "Primary 2",
            "Chapter 5: The Internet`n(Textbook Pg 51–58)",
            "• 5.1 Introduction & 5.2 The Internet: Internet as a network of millions of computers sharing information.`n• 5.2.1 Advantages: Collect info, communicate (chat, email, video call), e-commerce, book train/airways tickets, maps.`n• 5.2.2 Disadvantages: Spread viruses, addiction with games, spread rumors.`n• 5.3 Basic Terminology: Webpage, Website, Home Page, Web Browser, WWW, Download, Upload, Email, Surf, Search Engine.`n• 5.4 Opening a Website & 5.5 Online Safety rules (avoid unknown sites, protect identity, parental guidance, antivirus).",
            "Finalized`n(Book Verified)"
        ),
        @(
            "Primary 2",
            "Chapter 6: Amazing Robots`n(Textbook Pg 59–64)",
            "• 6.1 Introduction: What is a Robot? (man-made machine that works automatically and helps humans).`n• 6.2 Parts of a Robot: Plastic, Metal, Wires, Cameras, Speakers, Connectors (produced in robot factories).`n• 6.3 Uses of Robots: Lift heavy loads, clean big factories, doctor's assistant for operations, space exploration (planets & satellites).`n• 6.4 Drawbacks of Robots: Expensive, no emotion, make humans lazy, can get stuck due to machine problems.`n• 6.5 Interesting Robots of the World: Nanorobots, Chill-tolerant robots (Antarctica/Arctic), Robot waiters, Factory worker robots.",
            "Finalized`n(Book Verified)"
        )
    )

    for ($r = 0; $r -lt 2; $r++) {
        $rowIdx = $r + 2
        $bg = if ($r % 2 -eq 0) { (Rgb 246 250 246) } else { (Rgb 255 255 255) }
        for ($c = 1; $c -le 4; $c++) {
            $cell = $sTbl.Cell($rowIdx, $c)
            $cell.Shading.BackgroundPatternColor = if ($c -eq 4) { (Rgb 232 245 233) } else { $bg }
            $cell.VerticalAlignment = 1
            $cell.Range.Text = $sRows[$r][$c - 1]
            $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = 9.5
            $cell.Range.Font.Bold = if ($c -le 2) { 1 } else { 0 }
            if ($c -eq 4) { $cell.Range.Font.Color = (Rgb 27 94 32); $cell.Range.Font.Bold = 1 }
            $cell.Range.ParagraphFormat.Alignment = if ($c -eq 1 -or $c -eq 4) { 1 } else { 0 }
            $cell.Range.ParagraphFormat.SpaceBefore = 5; $cell.Range.ParagraphFormat.SpaceAfter = 5
        }
    }

    Add-SPara "Academic Reference & Course Mapping: Primary 2 Term 3 IT curriculum strictly follows the approved textbook (Chapter 5: The Internet, Pages 51–58; Chapter 6: Amazing Robots, Pages 59–64). No other chapters are included in Term 3." 9 0 1 0 10 4 (Rgb 80 80 80) | Out-Null

    $sylDocx = Join-Path $outDir "P2_IT_Term_3_Syllabus.docx"
    $sylPdf  = Join-Path $outDir "P2_IT_Term_3_Syllabus.pdf"
    $docS.SaveAs2([string]$sylDocx, 16)
    $docS.ExportAsFixedFormat([string]$sylPdf, 17)
    $docS.Close(0)
    Write-Host "Saved P2_IT_Term_3_Syllabus (.docx & .pdf)"

    # ==========================================================
    # 2. P2 TERM 3 TERM PLAN (Exact Landscape Multi-Week Format)
    # ==========================================================
    $docP = $word.Documents.Add()
    $secP = $docP.Sections.Item(1)
    $secP.PageSetup.PaperSize = 7 # A4
    $secP.PageSetup.Orientation = 1 # wdOrientLandscape
    $secP.PageSetup.TopMargin = 28
    $secP.PageSetup.BottomMargin = 28
    $secP.PageSetup.LeftMargin = 28
    $secP.PageSetup.RightMargin = 28
    $uwP = $secP.PageSetup.PageWidth - $secP.PageSetup.LeftMargin - $secP.PageSetup.RightMargin

    $p1 = $docP.Content.Paragraphs.Item(1)
    $p1.Range.Text = "Singapore School Kinderland"
    $p1.Range.Font.Name = "Calibri"; $p1.Range.Font.Size = 16; $p1.Range.Font.Bold = 1
    $p1.Range.Font.Color = (Rgb 27 94 32)
    $p1.Alignment = 1; $p1.SpaceBefore = 0; $p1.SpaceAfter = 2

    $er = $docP.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $p2 = $docP.Content.Paragraphs.Last
    $p2.Range.Text = "Primary 2 · IT · Term Plan · Term 3"
    $p2.Range.Font.Name = "Calibri"; $p2.Range.Font.Size = 12; $p2.Range.Font.Bold = 1
    $p2.Range.Font.Color = (Rgb 30 30 30)
    $p2.Alignment = 1; $p2.SpaceBefore = 0; $p2.SpaceAfter = 8

    # Table: 5 rows x 16 cols
    # Row 1: Group headers
    # Row 2: Wk 1..Wk 8
    # Row 3: Lesson Objective / Content headers
    # Row 4: Day 1
    # Row 5: Day 2
    $er = $docP.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $tTbl = $docP.Tables.Add($docP.Content.Paragraphs.Last.Range, 5, 16)
    $tTbl.Borders.Enable = 1
    $tTbl.Borders.InsideColor = (Rgb 140 140 140)
    $tTbl.Borders.OutsideColor = (Rgb 100 100 100)
    $tTbl.PreferredWidthType = 3; $tTbl.PreferredWidth = $uwP

    # Column widths: Col 1 (Day)=4.2%, Wk1-7 Obj=7.6% & Content=5.2%, Wk8=6.2%
    $tTbl.Columns.Item(1).Width = $uwP * 0.042
    for ($w = 0; $w -lt 7; $w++) {
        $tTbl.Columns.Item(2 + ($w * 2)).Width = $uwP * 0.076
        $tTbl.Columns.Item(3 + ($w * 2)).Width = $uwP * 0.052
    }
    $tTbl.Columns.Item(16).Width = $uwP * 0.062
    $tTbl.LeftPadding = 2; $tTbl.RightPadding = 2; $tTbl.TopPadding = 2; $tTbl.BottomPadding = 2

    # Colors per week matching Term 2 Plan palette
    $wkColors = @(
        (Rgb 217 234 211), # Wk1 Green
        (Rgb 252 229 205), # Wk2 Peach
        (Rgb 255 242 204), # Wk3 Yellow
        (Rgb 226 239 218), # Wk4 Sage
        (Rgb 207 226 243), # Wk5 Blue
        (Rgb 217 210 233), # Wk6 Lavender
        (Rgb 234 209 220), # Wk7 Lilac
        (Rgb 244 204 204)  # Wk8 Pink
    )
    $wkTitles = @(
        "Ch 5: The Internet (Pg 51-54)",
        "Ch 5: Terms & Safety (Pg 55-58)",
        "Ch 6: Amazing Robots (Pg 59-62)",
        "Ch 6: Drawbacks & World Robots (Pg 63-64)",
        "Ch 5 Review & Practice",
        "Ch 6 Review & Practice",
        "Term Review",
        "Exam"
    )

    function Style-TCell($cell, $text, $size = 7.5, $bold = 0, $align = 0, $bg = 0, $color = 0) {
        $cell.VerticalAlignment = 1
        if ($bg -ne 0) { $cell.Shading.BackgroundPatternColor = $bg }
        $cell.Range.Text = $text
        $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = [float]$size; $cell.Range.Font.Bold = $bold
        if ($color -ne 0) { $cell.Range.Font.Color = $color }
        $cell.Range.ParagraphFormat.Alignment = $align
        $cell.Range.ParagraphFormat.SpaceBefore = 2; $cell.Range.ParagraphFormat.SpaceAfter = 2
    }

    # Style Row 3, Col 1, and Wk 8 BEFORE merging Row 1 & Row 2 right-to-left
    Style-TCell $tTbl.Cell(1, 1) "" 7.5 1 1 (Rgb 255 255 255)
    Style-TCell $tTbl.Cell(2, 1) "" 7.5 1 1 (Rgb 255 255 255)
    Style-TCell $tTbl.Cell(3, 1) "" 7.5 1 1 (Rgb 255 255 255)

    Style-TCell $tTbl.Cell(1, 16) "Exam" 8.5 1 1 $wkColors[7] (Rgb 30 30 30)
    Style-TCell $tTbl.Cell(2, 16) "Wk 8" 8 1 1 (Rgb 245 245 245) (Rgb 30 30 30)
    Style-TCell $tTbl.Cell(3, 16) "Assessment" 7.5 1 1 $wkColors[7] (Rgb 30 30 30)

    for ($w = 6; $w -ge 0; $w--) {
        $c1 = 2 + ($w * 2); $c2 = $c1 + 1
        Style-TCell $tTbl.Cell(3, $c1) "Lesson Objective" 7.5 1 1 $wkColors[$w] (Rgb 30 30 30)
        Style-TCell $tTbl.Cell(3, $c2) "Content" 7.5 1 1 $wkColors[$w] (Rgb 30 30 30)

        $tTbl.Cell(1, $c1).Merge($tTbl.Cell(1, $c2))
        Style-TCell $tTbl.Cell(1, $c1) $wkTitles[$w] 8.5 1 1 $wkColors[$w] (Rgb 30 30 30)

        $tTbl.Cell(2, $c1).Merge($tTbl.Cell(2, $c2))
        Style-TCell $tTbl.Cell(2, $c1) "Wk $($w+1)" 8 1 1 (Rgb 245 245 245) (Rgb 30 30 30)
    }

    # Day 1 & Day 2 labels
    Style-TCell $tTbl.Cell(4, 1) "Day 1" 8.5 1 1 (Rgb 217 234 211) (Rgb 27 94 32)
    Style-TCell $tTbl.Cell(5, 1) "Day 2" 8.5 1 1 (Rgb 217 234 211) (Rgb 27 94 32)

    $day1Objs = @(
        "St will define the Internet as a worldwide network of millions of computers that share information and explore everyday uses (email, news, ticket booking).",
        "St will define basic Internet terms: Webpage, Website, Home Page, Web Browser, WWW, Download, Upload, Email, Surf, and Search Engine.",
        "St will define a Robot as a man-made automatic machine and identify parts needed to build a robot (Plastic, Metal, Wires, Cameras, Speakers, Connectors).",
        "St will examine key drawbacks of using robots (expensive, no emotion, make humans lazy, can get stuck due to machine problems).",
        "St will complete Ch 5 Review activities covering Internet uses, advantages/disadvantages, and matching basic terminology.",
        "St will complete Ch 6 Review activities covering Robot definition, robot parts, uses, and drawbacks.",
        "St will revise all Ch 5 & Ch 6 concepts through classroom group discussion, oral quiz, and visual identification.",
        "Term Exam"
    )
    $day1Cont = @(
        "TB Pg 51-52`n5.1 Intro &`n5.2 The Internet",
        "TB Pg 55`n5.3 Basic Internet Terminology",
        "TB Pg 59-61`n6.1 What is a Robot? & 6.2 Parts",
        "TB Pg 63`n6.4 Drawbacks of Robots",
        "WB Pg 2-5`nCh 5 Review`nFill Blanks & Match",
        "WB Pg 11-13`nCh 6 Review`nParts & Uses",
        "WB Pg 1-17`nCh 5 & Ch 6 Full Review",
        ""
    )

    $day2Objs = @(
        "St will compare Advantages of the Internet (collect info, communicate, e-commerce, train/airways tickets, maps) and Disadvantages (viruses, game addiction, rumors).",
        "St will learn steps to open a website using an address bar or search box and follow Online Safety rules (no unknown sites, no personal info, parental guidance, antivirus).",
        "St will describe how robots help humans: lifting heavy loads, cleaning big factories, working as a doctor's assistant, and collecting space information.",
        "St will explore interesting robots of the world (Nanorobots, Chill-tolerant robots in Antarctica/Arctic, Robot waiters, Factory robots) and solve Ch 6 exercise.",
        "St will practice steps to open a website, Online Safety rules, Ch 5 textbook exercises, and Ch 5 trace-and-color activities.",
        "St will complete activities on interesting world robots, Ch 6 textbook exercises, and Ch 6 robot trace-and-color activities.",
        "St will complete the Term 3 Grand Review Worksheet covering all question patterns from Ch 5 & Ch 6.",
        "Results & Feedback"
    )
    $day2Cont = @(
        "TB Pg 52-54`n5.2.1 Advantages & 5.2.2 Disadvantages",
        "TB Pg 56-58`n5.4 Open Site & 5.5 Safety + Ex",
        "TB Pg 61-62`n6.3 How are Robots Useful?",
        "TB Pg 63-64`n6.5 World Robots + Ex",
        "WB Pg 6-10`nSafety, Ch 5 Ex & Fun Zone",
        "WB Pg 14-17`nWorld Robots, Ex & Fun Zone",
        "WB Pg 18`nGrand Review & Certificate",
        ""
    )

    for ($w = 0; $w -lt 7; $w++) {
        $c1 = 2 + ($w * 2); $c2 = $c1 + 1
        Style-TCell $tTbl.Cell(4, $c1) $day1Objs[$w] 7.5 0 0 (Rgb 255 255 255)
        Style-TCell $tTbl.Cell(4, $c2) $day1Cont[$w] 7.5 0 0 (Rgb 250 250 250)
        Style-TCell $tTbl.Cell(5, $c1) $day2Objs[$w] 7.5 0 0 (Rgb 255 255 255)
        Style-TCell $tTbl.Cell(5, $c2) $day2Cont[$w] 7.5 0 0 (Rgb 250 250 250)
    }
    Style-TCell $tTbl.Cell(4, 16) "Term Exam" 8 1 1 (Rgb 255 255 255) (Rgb 106 27 154)
    Style-TCell $tTbl.Cell(5, 16) "Results & Feedback" 8 1 1 (Rgb 255 255 255) (Rgb 106 27 154)

    $planDocx = Join-Path $outDir "P2_IT_Term_Plan_Term3.docx"
    $planPdf  = Join-Path $outDir "P2_IT_Term_Plan_Term3.pdf"
    $docP.SaveAs2([string]$planDocx, 16)
    $docP.ExportAsFixedFormat([string]$planPdf, 17)
    $docP.Close(0)
    Write-Host "Saved P2_IT_Term_Plan_Term3 (.docx & .pdf)"
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
