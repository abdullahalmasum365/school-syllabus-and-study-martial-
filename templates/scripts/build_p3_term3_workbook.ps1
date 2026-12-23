$ErrorActionPreference = "Stop"

$outDir    = "D:\School 26-27\03 - Primary 3\Term 3"
$assetsDir = Join-Path $outDir "assets"

$imgLogo      = Join-Path $assetsDir "logo.png"

# Chapter 8 Canva Assets
$imgCh8Algo   = Join-Path $assetsDir "canva_ch8_algorithm_steps.png"
$imgCh8Const  = Join-Path $assetsDir "canva_ch8_constants_vars.png"
$imgCh8Sym    = Join-Path $assetsDir "canva_ch8_flowchart_symbols.png"
$imgCh8Ex     = Join-Path $assetsDir "canva_ch8_flowchart_examples.png"
$funCh8Dots   = Join-Path $assetsDir "canva_fun_ch8_dots.png"
$funCh8Grid   = Join-Path $assetsDir "canva_fun_ch8_grid.png"

# Chapter 9 Live Scratch 3.0 Website Screenshots & Fun Zones
$imgScrEdit   = Join-Path $assetsDir "scratch_live_editor.png"
$imgScrPen    = Join-Path $assetsDir "scratch_live_pen.png"
$imgScrBlocks = Join-Path $assetsDir "scratch_live_blocks.png"
$imgScrProg7  = Join-Path $assetsDir "scratch_live_prog7.png"
$imgScrProg8  = Join-Path $assetsDir "scratch_live_prog8.png"
$imgScrProg9  = Join-Path $assetsDir "scratch_live_prog9.png"
$imgScrOcean  = Join-Path $assetsDir "scratch_live_ocean.png"
$funCh9Cat    = Join-Path $assetsDir "fun_p3_scratch_cat_dots.png"
$funCh9Grid   = Join-Path $assetsDir "canva_fun_ch9_sprites.png"

Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function Rgb($r, $g, $b) { return ($r + ($g * 256) + ($b * 65536)) }

$NAVY   = Rgb 27 79 114
$NAVY_L = Rgb 235 245 251
$PURPLE = Rgb 91 44 111
$PURP_L = Rgb 245 238 248
$GREEN  = Rgb 27 94 32
$GRN_L  = Rgb 234 247 234
$GOLD_L = Rgb 254 249 231
$GOLD_B = Rgb 183 149 11
$ORNG   = Rgb 183 102 6
$DARK   = Rgb 30 40 48
$GRAY   = Rgb 85 95 105
$ROW_A  = Rgb 248 250 252
$RED_K  = Rgb 169 50 38

function Build-Workbook($isKey) {
    $doc = $word.Documents.Add()
    $sec = $doc.Sections.Item(1)
    $sec.PageSetup.PaperSize = 7 # A4
    $sec.PageSetup.TopMargin = 28
    $sec.PageSetup.BottomMargin = 28
    $sec.PageSetup.LeftMargin = 36
    $sec.PageSetup.RightMargin = 36
    $sec.PageSetup.HeaderDistance = 14
    $sec.PageSetup.FooterDistance = 14
    $sec.PageSetup.DifferentFirstPageHeaderFooter = -1

    $uw = $sec.PageSetup.PageWidth - $sec.PageSetup.LeftMargin - $sec.PageSetup.RightMargin

    # Running Header & Footer (Pages 2-18)
    $hdr = $sec.Headers.Item(1)
    $hTbl = $hdr.Range.Tables.Add($hdr.Range, 1, 3)
    $hTbl.Borders.Enable = 0
    $hTbl.PreferredWidthType = 3; $hTbl.PreferredWidth = $uw
    $hTbl.Columns.Item(1).Width = $uw * 0.42
    $hTbl.Columns.Item(2).Width = $uw * 0.36
    $hTbl.Columns.Item(3).Width = $uw * 0.22
    $hTbl.Cell(1, 1).Range.Text = "Singapore School Kinderland · Primary 3 IT (Term 3)"
    $hTbl.Cell(1, 2).Range.Text = if ($isKey) { "TEACHER ANSWER KEY (Ch 8 & Ch 9)" } else { "Comprehensive Study Workbook (Ch 8 & Ch 9)" }
    $hTbl.Cell(1, 3).Range.Text = "Academic Year 2026-2027"
    for ($c = 1; $c -le 3; $c++) {
        $r = $hTbl.Cell(1, $c).Range
        $r.Font.Name = "Calibri"; $r.Font.Size = 8.5; $r.Font.Bold = 1
        $r.Font.Color = if ($isKey -and $c -eq 2) { $RED_K } else { $NAVY }
        if ($c -eq 2) { $r.ParagraphFormat.Alignment = 1 }
        if ($c -eq 3) { $r.ParagraphFormat.Alignment = 2 }
    }

    $ftr = $sec.Footers.Item(1)
    $fP = $ftr.Range.Paragraphs.Item(1)
    $fP.Alignment = 1
    $fP.Range.Font.Name = "Calibri"; $fP.Range.Font.Size = 8.5; $fP.Range.Font.Color = $GRAY
    $rF = $fP.Range
    $rF.Text = "Primary 3 • Information Technology & Computer Science • Page "
    $rF.Collapse(0)
    $doc.Fields.Add($rF, 33) | Out-Null
    $rF2 = $fP.Range; $rF2.Collapse(0); $rF2.Text = " of 18"

    function script:P($text, $sz = 10.2, $b = 0, $i = 0, $align = 0, $sb = 0, $sa = 4, $col = $DARK) {
        $er = $doc.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $p = $doc.Content.Paragraphs.Last; $r = $p.Range
        $r.Text = [string]$text; $r.Font.Name = "Calibri"; $r.Font.Size = [float]$sz
        $r.Font.Bold = $b; $r.Font.Italic = $i; $r.Font.Color = $col
        $p.Alignment = $align; $p.SpaceBefore = [float]$sb; $p.SpaceAfter = [float]$sa
        $p.KeepWithNext = 0
        return $p
    }

    function script:Banner($title, $bg) {
        $er = $doc.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $t = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 1, 1)
        $t.Borders.Enable = 0; $t.PreferredWidthType = 3; $t.PreferredWidth = $uw
        $t.TopPadding = 4.5; $t.BottomPadding = 4.5; $t.LeftPadding = 8; $t.RightPadding = 8
        $c = $t.Cell(1, 1)
        $c.Shading.BackgroundPatternColor = $bg
        $c.Range.Text = [string]$title
        $c.Range.Font.Name = "Calibri"; $c.Range.Font.Size = 11.2; $c.Range.Font.Bold = 1
        $c.Range.Font.Color = (Rgb 255 255 255)
        $c.Range.ParagraphFormat.SpaceBefore = 0; $c.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:Concept($text, $bg, $borderCol) {
        $er = $doc.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $t = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 1, 1)
        $t.Borders.Enable = 1; $t.Borders.OutsideColor = $borderCol
        $t.PreferredWidthType = 3; $t.PreferredWidth = $uw
        $t.TopPadding = 4.5; $t.BottomPadding = 4.5; $t.LeftPadding = 8; $t.RightPadding = 8
        $c = $t.Cell(1, 1)
        $c.Shading.BackgroundPatternColor = $bg
        $c.Range.Text = [string]$text
        $c.Range.Font.Name = "Calibri"; $c.Range.Font.Size = 10; $c.Range.Font.Color = $DARK
        $c.Range.ParagraphFormat.SpaceBefore = 0; $c.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:Img($path, $widthPt = 350) {
        $p = P "" 4 0 0 1 2 2
        $sh = $p.Range.InlineShapes.AddPicture($path)
        $sh.LockAspectRatio = -1
        $sh.Width = $widthPt
    }

    function script:ImgPair($path1, $cap1, $path2, $cap2, $borderCol, $wPt = 240) {
        $t = Tbl 2 2 @(0.50, 0.50) $borderCol 3
        $c1 = $t.Cell(1, 1); $c1.VerticalAlignment = 1; $c1.Shading.BackgroundPatternColor = (Rgb 255 255 255); $c1.Range.ParagraphFormat.Alignment = 1
        $s1 = $c1.Range.InlineShapes.AddPicture($path1); $s1.LockAspectRatio = -1; $s1.Width = $wPt
        $c2 = $t.Cell(1, 2); $c2.VerticalAlignment = 1; $c2.Shading.BackgroundPatternColor = (Rgb 255 255 255); $c2.Range.ParagraphFormat.Alignment = 1
        $s2 = $c2.Range.InlineShapes.AddPicture($path2); $s2.LockAspectRatio = -1; $s2.Width = $wPt
        CellTxt $t.Cell(2, 1) $cap1 9.3 1 1 $ROW_A $DARK
        CellTxt $t.Cell(2, 2) $cap2 9.3 1 1 $ROW_A $DARK
    }

    function script:Tbl($rows, $cols, $widths, $borderCol, $padV = 4) {
        $er = $doc.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $t = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, $rows, $cols)
        $t.Borders.Enable = 1
        $t.Borders.InsideColor = (Rgb 195 205 215)
        $t.Borders.OutsideColor = $borderCol
        $t.PreferredWidthType = 3; $t.PreferredWidth = $uw
        $t.TopPadding = [float]$padV; $t.BottomPadding = [float]$padV; $t.LeftPadding = 6; $t.RightPadding = 6
        for ($i = 0; $i -lt $cols; $i++) { $t.Columns.Item($i + 1).Width = $uw * $widths[$i] }
        return $t
    }

    function script:CellTxt($cell, $txt, $sz = 10, $b = 0, $align = 0, $bg = 0, $col = $DARK) {
        $cell.VerticalAlignment = 1
        if ($bg -ne 0) { $cell.Shading.BackgroundPatternColor = $bg }
        $cell.Range.Text = [string]$txt
        $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = [float]$sz; $cell.Range.Font.Bold = $b
        $cell.Range.Font.Color = $col
        $cell.Range.ParagraphFormat.Alignment = $align
        $cell.Range.ParagraphFormat.SpaceBefore = 0; $cell.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:AnsBlock($items, $borderCol, $padV = 4) {
        if ($items.Count -gt 0 -and $items[0] -is [string]) { $items = @(, $items) }
        $t = Tbl $items.Count 1 @(1.0) $borderCol $padV
        $lineBar = "_" * 82
        for ($idx = 0; $idx -lt $items.Count; $idx++) {
            $q = $items[$idx][0]; $ans = $items[$idx][1]; $lines = $items[$idx][2]
            $cell = $t.Cell($idx + 1, 1)
            $bg = if ($idx % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
            $cell.Shading.BackgroundPatternColor = $bg
            if ($isKey) {
                $cell.Range.Text = "$q`nAnswer: $ans"
                $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = 9.8; $cell.Range.Font.Bold = 1; $cell.Range.Font.Color = $RED_K
                $cell.Range.ParagraphFormat.SpaceBefore = 1.5; $cell.Range.ParagraphFormat.SpaceAfter = 2.5
            } else {
                $lineStr = ""
                for ($l = 1; $l -le $lines; $l++) {
                    $lineStr += "`nLine ${l}: $lineBar"
                }
                $cell.Range.Text = "$q$lineStr"
                $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = 10.1; $cell.Range.Font.Bold = 0; $cell.Range.Font.Color = $DARK
                $cell.Range.ParagraphFormat.SpaceBefore = 2; $cell.Range.ParagraphFormat.SpaceAfter = 2.5
                $cell.Range.Paragraphs.Item(1).Range.Font.Bold = 1
                $cell.Range.Paragraphs.Item(1).SpaceBefore = 1
                $cell.Range.Paragraphs.Item(1).SpaceAfter = 2.5
            }
        }
    }

    function script:TeacherCheck() {
        P "" 2 0 0 0 0 0 | Out-Null
        $t = Tbl 1 2 @(0.56, 0.44) (Rgb 190 200 210) 3.8
        CellTxt $t.Cell(1, 1) "Teacher's Check:   [  ] Completed    [  ] Good Effort    [  ] Excellent" 9.3 1 0 (Rgb 245 247 250) $GRAY
        CellTxt $t.Cell(1, 2) "Teacher's Sign: __________________   Date: _________" 9.3 1 2 (Rgb 245 247 250) $GRAY
    }

    function script:PageBreak() {
        $er = $doc.Content; $er.Collapse(0); $er.InsertBreak(7)
    }

    # =========================================================================
    # PAGE 1: COVER PAGE & TERM 3 2-CHAPTER LEARNING ROADMAP (CH 8 & CH 9)
    # =========================================================================
    $pLogo = $doc.Content.Paragraphs.Item(1)
    $pLogo.Alignment = 1; $pLogo.SpaceBefore = 0; $pLogo.SpaceAfter = 4
    $shL = $pLogo.Range.InlineShapes.AddPicture($imgLogo)
    $shL.LockAspectRatio = -1; $shL.Width = 72

    P "SINGAPORE SCHOOL KINDERLAND" 17.5 1 0 1 0 2 $NAVY | Out-Null
    P "PRIMARY SECTION • INFORMATION TECHNOLOGY (IT) DEPARTMENT" 10 1 0 1 0 4 $GRAY | Out-Null
    $titleBanner = if ($isKey) { "PRIMARY 3 • TERM 3 IT WORKBOOK (18 PAGES) — TEACHER ANSWER KEY" } else { "PRIMARY 3 • TERM 3 IT ACTIVITY WORKBOOK & PRACTICE BOOKLET" }
    $bannerCol = if ($isKey) { $RED_K } else { $NAVY }
    Banner $titleBanner $bannerCol
    P "Prescribed Term 3 Chapters: Chapter 8 (Algorithm & Flowchart) & Chapter 9 (Scratch Programming)" 10.5 1 0 1 5 6 $PURPLE | Out-Null

    $pass = Tbl 3 2 @(0.50, 0.50) $NAVY 5.2
    CellTxt $pass.Cell(1, 1) "STUDENT CODER PASSPORT" 10.5 1 0 $NAVY_L $NAVY
    CellTxt $pass.Cell(1, 2) "Academic Year: 2026 - 2027   |   Term: Term 3" 10 1 2 $NAVY_L $NAVY
    CellTxt $pass.Cell(2, 1) $(if ($isKey) { "Student Name:  TEACHER COPY (ANSWER KEY)" } else { "Student Name:  ____________________________________" }) 10.2 1 0 (Rgb 255 255 255) $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $pass.Cell(2, 2) "Class: Primary 3     Section: ________   Roll: ______" 10.2 1 0 (Rgb 255 255 255) $DARK
    CellTxt $pass.Cell(3, 1) "IT Teacher:  ______________________________________" 10.2 1 0 (Rgb 255 255 255) $DARK
    CellTxt $pass.Cell(3, 2) "Parent's Sign: ____________________________________" 10.2 1 0 (Rgb 255 255 255) $DARK

    P "WHAT YOU WILL LEARN IN THIS 18-PAGE WORKBOOK (2 PRESCRIBED CHAPTERS)" 11 1 0 0 8 4 $NAVY | Out-Null
    $mapTbl = Tbl 6 3 @(0.16, 0.44, 0.40) $PURPLE 4.5
    CellTxt $mapTbl.Cell(1, 1) "Pages" 10 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $mapTbl.Cell(1, 2) "Chapter & Textbook Topic" 10 1 0 $PURPLE (Rgb 255 255 255)
    CellTxt $mapTbl.Cell(1, 3) "Key Student Activities" 10 1 0 $PURPLE (Rgb 255 255 255)

    CellTxt $mapTbl.Cell(2, 1) "Pages 2 - 4" 10 1 1 $PURP_L $PURPLE
    CellTxt $mapTbl.Cell(2, 2) "Ch 8: Algorithm, Constants & Variables (Pg 111-114)" 10 1 0 $PURP_L $DARK
    CellTxt $mapTbl.Cell(2, 3) "Going to School steps, Constants vs Variables, Math Algos 1-4" 9.8 0 0 $PURP_L $DARK

    CellTxt $mapTbl.Cell(3, 1) "Pages 5 - 8" 10 1 1 (Rgb 255 255 255) $PURPLE
    CellTxt $mapTbl.Cell(3, 2) "Ch 8: Flowcharts, Official Ex & Fun Zones (Pg 115-117)" 10 1 0 (Rgb 255 255 255) $DARK
    CellTxt $mapTbl.Cell(3, 3) "5 Symbols, Ex Q1-Q3, Rectify Bugs & 2 Trace/Color Fun Zones" 9.8 0 0 (Rgb 255 255 255) $DARK

    CellTxt $mapTbl.Cell(4, 1) "Pages 9 - 11" 10 1 1 $NAVY_L $NAVY
    CellTxt $mapTbl.Cell(4, 2) "Ch 9: Scratch IDE, Basic Scripts & Prog 1-6 (Pg 118-128)" 10 1 0 $NAVY_L $DARK
    CellTxt $mapTbl.Cell(4, 3) "Live Scratch IDE, Motion/Sound/Pen/Control & Programs 1-6" 9.8 0 0 $NAVY_L $DARK

    CellTxt $mapTbl.Cell(5, 1) "Pages 12 - 15" 10 1 1 (Rgb 255 255 255) $GREEN
    CellTxt $mapTbl.Cell(5, 2) "Ch 9: Programs 7-10 & Official Exercises (Pg 129-132)" 10 1 0 (Rgb 255 255 255) $DARK
    CellTxt $mapTbl.Cell(5, 3) "Wizard, Moon, Ballerina, Ocean 3-Sprites, Q1 & Q2 Scripts" 9.8 0 0 (Rgb 255 255 255) $DARK

    CellTxt $mapTbl.Cell(6, 1) "Pages 16 - 18" 10 1 1 $GOLD_L $ORNG
    CellTxt $mapTbl.Cell(6, 2) "Ch 9 Fun Zones & Term 3 Grand Review" 10 1 0 $GOLD_L $DARK
    CellTxt $mapTbl.Cell(6, 3) "2 Scratch Trace/Color Fun Zones, 10-Mark Quiz & Certificate" 9.8 0 0 $GOLD_L $DARK

    P "" 4 0 0 0 4 0 | Out-Null
    Concept ("5 GOLDEN RULES FOR PRIMARY 3 THINKERS & SCRATCH CODERS:`n" +
             "1. Always write Algorithms in exact logical order from Step 1 to End.`n" +
             "2. Never mix up Flowchart shapes: Oval = Start/Stop, Rectangle = Process, Parallelogram = Input/Output.`n" +
             "3. Every Flowchart must have one Start, one Stop, and flowline arrows connecting every step.`n" +
             "4. In Scratch, read block numbers & signs carefully (+ moves forward right, - moves backward left).`n" +
             "5. When multiple Sprites are on Stage, select the correct Sprite before building its Script!") $GOLD_L $GOLD_B

    # =========================================================================
    # PAGE 2: CH 8 LESSON 1 - WHAT IS AN ALGORITHM? (TB PG 111-112)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 · LESSON 1: INTRODUCTION TO ALGORITHMS (Textbook Pg 111-112)" $PURPLE
    Concept ("WHAT IS AN ALGORITHM? (Textbook Page 111-112):`n" +
             "• Every big task is made up of many smaller tasks done in proper order.`n" +
             "• Definition: An algorithm is a step-by-step process of doing a work. It describes the way of doing a work.`n" +
             "• Textbook Example ('Going to School' — 9 Steps): (1) Getting up -> (2) Brushing teeth -> (3) Taking bath -> (4) Wearing uniform -> (5) Combing hair -> (6) Having breakfast -> (7) Wearing shoes -> (8) Taking school bag -> (9) Getting on school bus.") $PURP_L $PURPLE

    Img $imgCh8Algo 365

    P "Activity 1: Number these mixed-up 'Going to School' steps in the right order (1 to 4):" 10.2 1 0 0 3 2 $PURPLE | Out-Null
    $t2 = Tbl 5 2 @(0.74, 0.26) $PURPLE 4
    CellTxt $t2.Cell(1, 1) "Action Step (Mixed Order)" 9.8 1 0 $PURPLE (Rgb 255 255 255)
    CellTxt $t2.Cell(1, 2) "Step Number (1 - 4)" 9.8 1 1 $PURPLE (Rgb 255 255 255)
    $stepsMix = @(
        @("Getting on the school bus", "Step 4 (Last)"),
        @("Getting up in the morning", "Step 1 (First)"),
        @("Wearing school uniform & combing hair", "Step 2"),
        @("Having breakfast & taking school bag", "Step 3")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t2.Cell($i + 2, 1) $stepsMix[$i][0] 9.8 0 0 $bg $DARK
        CellTxt $t2.Cell($i + 2, 2) $(if ($isKey) { $stepsMix[$i][1] } else { "Step ____" }) 9.8 1 1 $bg $(if ($isKey) { $RED_K } else { $PURPLE })
    }

    P "Activity 2: Answer in clean handwriting:" 10.2 1 0 0 3 2 $PURPLE | Out-Null
    AnsBlock @(
        @("Q1. Define an Algorithm (TB Pg 112):", "An algorithm is a step-by-step process of doing a work. It describes the way of doing a work.", 1),
        @("Q2. Write a simple 3-step Algorithm to make a glass of lemonade:", "Step 1: Take water & lemon juice.   Step 2: Add sugar and stir.   Step 3: Drink / End.", 1)
    ) $PURPLE 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 3: CH 8 LESSON 2 - CONSTANTS & VARIABLES (TB PG 112-113)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 · LESSON 2: VALUES — CONSTANTS & VARIABLES (TB Pg 112-113)" $NAVY
    Concept ("CONSTANTS vs VARIABLES (Textbook Page 112-113):`n" +
             "• Constants: Values whose value remains the same forever (e.g. number of hands a man has, wheels in a car).`n" +
             "• Variables: Values which do NOT have a fixed value and can change over time (e.g. weight or age of a growing child).`n" +
             "• Naming Rules: Alphabets denote a variable name (letters + digits after letters OK, e.g. 'wq', 'x1', NOT digits alone!). Value given by Let (Let x = 6).") $NAVY_L $NAVY

    Img $imgCh8Const 345

    P "Activity 1: Official Textbook Classification (Pg 113 — Write CONSTANT or VARIABLE for all 10):" 10.2 1 0 0 3 2 $NAVY | Out-Null
    $t3 = Tbl 6 4 @(0.35, 0.15, 0.35, 0.15) $NAVY 3.2
    CellTxt $t3.Cell(1, 1) "Items (i - v)" 9.3 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $t3.Cell(1, 2) "Type" 9.3 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $t3.Cell(1, 3) "Items (vi - x)" 9.3 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $t3.Cell(1, 4) "Type" 9.3 1 1 $NAVY (Rgb 255 255 255)
    $cvLeft = @(
        @("i. Colour of sky", "Variable"),
        @("ii. Colour of blood", "Constant"),
        @("iii. Bananas in a dozen", "Constant"),
        @("iv. Hours in a day", "Constant"),
        @("v. Charge in mobile phone", "Variable")
    )
    $cvRight = @(
        @("vi. Height of growing child", "Variable"),
        @("vii. Permanent home address", "Constant"),
        @("viii. Weather throughout year", "Variable"),
        @("ix. Time shown in a clock", "Variable"),
        @("x. Shoes in a pair", "Constant")
    )
    for ($i = 0; $i -lt 5; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t3.Cell($i + 2, 1) $cvLeft[$i][0] 9.3 0 0 $bg $DARK
        CellTxt $t3.Cell($i + 2, 2) $(if ($isKey) { $cvLeft[$i][1] } else { "_________" }) 9.3 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
        CellTxt $t3.Cell($i + 2, 3) $cvRight[$i][0] 9.3 0 0 $bg $DARK
        CellTxt $t3.Cell($i + 2, 4) $(if ($isKey) { $cvRight[$i][1] } else { "_________" }) 9.3 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
    }

    AnsBlock @(
        @("Activity 2: Can '123' be a valid variable name? Why or why not? (TB Pg 113)",
          "NO, only digits/numbers cannot be a variable name; it must start with alphabets (e.g. a, x, wq).", 1)
    ) $NAVY 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 4: CH 8 LESSON 3 - ALGORITHMS FOR MATHEMATICAL APPLICATIONS (TB PG 114)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 · LESSON 3: ALGORITHMS FOR MATHEMATICAL APPLICATIONS (TB Pg 114)" $PURPLE
    Concept ("HOW COMPUTERS SOLVE MATH USING ALGORITHMS & 'Let' STATEMENTS (TB Pg 114):`n" +
             "• Algorithm 1 (Sum): Step 1. Let a = 10 and b = 20   |   Step 2. Let s = a + b   |   Step 3. Print s   |   Step 4. End`n" +
             "• Algorithm 2 (Double): Step 1. Let x = 8   |   Step 2. Let d = x * 2   |   Step 3. Print d   |   Step 4. End`n" +
             "• Algorithm 3 (Half): Step 1. Let y = 42   |   Step 2. Let h = y / 2   |   Step 3. Print h   |   Step 4. End`n" +
             "• Algorithm 4 (Triple two vars): Step 1. Let p=4  Step 2. Let q=2  Step 3. Let tp=p*3  Step 4. Let tq=q*3  Step 5. Print tp  Step 6. Print tq  Step 7. End") $PURP_L $PURPLE

    P "Activity 1: Trace Textbook Algorithms 1 - 4 and calculate what gets Printed:" 10.4 1 0 0 4 2 $PURPLE | Out-Null
    $t4 = Tbl 5 3 @(0.42, 0.34, 0.24) $PURPLE 4.5
    CellTxt $t4.Cell(1, 1) "Textbook Algorithm (Pg 114)" 10 1 0 $PURPLE (Rgb 255 255 255)
    CellTxt $t4.Cell(1, 2) "Formula Used ('Let')" 10 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $t4.Cell(1, 3) "Final Printed Output" 10 1 1 $PURPLE (Rgb 255 255 255)
    $algRows = @(
        @("Algorithm 1: Sum of a=10 and b=20", "Let s = a + b", "s = 30"),
        @("Algorithm 2: Double of x=8", "Let d = x * 2", "d = 16"),
        @("Algorithm 3: Half of y=42", "Let h = y / 2", "h = 21"),
        @("Algorithm 4: Triple of p=4 and q=2", "tp = p * 3  |  tq = q * 3", "tp = 12,  tq = 6")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t4.Cell($i + 2, 1) $algRows[$i][0] 9.8 1 0 $bg $DARK
        CellTxt $t4.Cell($i + 2, 2) $(if ($isKey) { $algRows[$i][1] } else { "_" * 18 }) 9.8 1 1 $bg $(if ($isKey) { $RED_K } else { $PURPLE })
        CellTxt $t4.Cell($i + 2, 3) $(if ($isKey) { $algRows[$i][2] } else { "_" * 13 }) 9.8 1 1 $bg $(if ($isKey) { $RED_K } else { $PURPLE })
    }

    P "Activity 2: Write Complete Mathematical Algorithms using Step 1..4 & 'Let' statements:" 10.4 1 0 0 6 2 $PURPLE | Out-Null
    AnsBlock @(
        @("1. Write an Algorithm to print the sum of variables m = 15 and n = 25 using variable sum:",
          "Step 1. Let m = 15 and n = 25   |   Step 2. Let sum = m + n   |   Step 3. Print sum   |   Step 4. End (Output: 40)", 4),
        @("2. Write an Algorithm to print the double of variable k = 9 using variable db:",
          "Step 1. Let k = 9   |   Step 2. Let db = k * 2   |   Step 3. Print db   |   Step 4. End (Output: 18)", 4)
    ) $PURPLE 4.5
    TeacherCheck

    # =========================================================================
    # PAGE 5: CH 8 LESSON 4 - FLOWCHART SYMBOLS, RULES & EXAMPLES (TB PG 115-116)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 · LESSON 4: FLOWCHART SYMBOLS, RULES & EXAMPLES (Pg 115-116)" $NAVY
    Concept ("WHAT IS A FLOWCHART? (TB Pg 115): A flowchart is a diagrammatic or pictorial representation of the steps of doing a work.`n" +
             "RULES OF A FLOWCHART (Pg 115): (1) Every flowchart should have one Start and one Stop.  (2) Symbols must be connected using flowlines (arrows).  (3) Every path should lead to Stop.") $NAVY_L $NAVY

    ImgPair $imgCh8Sym "Canva Poster: 5 Standard Flowchart Symbols (Pg 115)" $imgCh8Ex "Canva Poster: Textbook Flowchart Examples 1-3 (Pg 116)" $NAVY 245

    P "Activity 1: Write which Flowchart Symbol (Oval / Rectangle / Parallelogram / Diamond / Flow lines) is used:" 10.2 1 0 0 4 2 $NAVY | Out-Null
    $t5 = Tbl 6 2 @(0.62, 0.38) $NAVY 3.8
    CellTxt $t5.Cell(1, 1) "Action / Statement in a Flowchart" 9.8 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $t5.Cell(1, 2) "Flowchart Symbol / Box Name" 9.8 1 1 $NAVY (Rgb 255 255 255)
    $symQ = @(
        @("1.  Start  or  Stop", "Start / Stop box (Oval)"),
        @("2.  Let s = a + b   (doing math/assigning value)", "Processing box (Rectangle)"),
        @("3.  Print s   (showing output or taking input)", "Input / Output box (Parallelogram)"),
        @("4.  Checking a Yes / No condition", "Decision box (Diamond)"),
        @("5.  Connecting shapes to show direction", "Flow lines (Arrows)")
    )
    for ($i = 0; $i -lt 5; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t5.Cell($i + 2, 1) $symQ[$i][0] 9.8 0 0 $bg $DARK
        CellTxt $t5.Cell($i + 2, 2) $(if ($isKey) { $symQ[$i][1] } else { "_" * 20 }) 9.8 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
    }

    AnsBlock @(
        @("Activity 2: Write TWO Rules to be followed when drawing a Flowchart (TB Pg 115):",
          "1. Every flowchart should have one Start and one Stop.   2. All symbols should be connected using flowlines (arrows).", 1)
    ) $NAVY 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 6: CH 8 LESSON 5 - OFFICIAL TEXTBOOK EXERCISE (TB PG 117 Q1-Q3)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 · LESSON 5: OFFICIAL TEXTBOOK EXERCISE (Pages 117 Q1 - Q3)" $GREEN
    P "Q1. In which Flowchart boxes will you represent the following? (TB Pg 117):" 10.2 1 0 0 2 2 $GREEN | Out-Null
    $t6a = Tbl 5 2 @(0.62, 0.38) $GREEN 3.3
    CellTxt $t6a.Cell(1, 1) "Statement" 9.5 1 0 $GREEN (Rgb 255 255 255)
    CellTxt $t6a.Cell(1, 2) "Flowchart Box Name" 9.5 1 1 $GREEN (Rgb 255 255 255)
    $ch8q1 = @(
        @("i.   Store the sum of variable x and y in s.", "Processing box (Rectangle)"),
        @("ii.  Print the variable s.", "Input / Output box (Parallelogram)"),
        @("iii. Store the cube of variable m in variable c.", "Processing box (Rectangle)"),
        @("iv.  End.", "Start / Stop box (Oval)")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t6a.Cell($i + 2, 1) $ch8q1[$i][0] 9.5 0 0 $bg $DARK
        CellTxt $t6a.Cell($i + 2, 2) $(if ($isKey) { $ch8q1[$i][1] } else { "_" * 20 }) 9.5 1 1 $bg $(if ($isKey) { $RED_K } else { $GREEN })
    }

    P "Q2. Some of the given flowchart symbols on Pg 117 are wrong. Identify (Correct/Wrong) & Rectify:" 10.2 1 0 0 4 2 $PURPLE | Out-Null
    $t6b = Tbl 7 3 @(0.42, 0.22, 0.36) $PURPLE 3.2
    CellTxt $t6b.Cell(1, 1) "Textbook Item & Shape Shown" 9.3 1 0 $PURPLE (Rgb 255 255 255)
    CellTxt $t6b.Cell(1, 2) "Right / Wrong?" 9.3 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $t6b.Cell(1, 3) "Correct Box Required" 9.3 1 1 $PURPLE (Rgb 255 255 255)
    $ch8q2 = @(
        @("i.   Start  [inside Oval]", "Correct", "Start / Stop box (Oval)"),
        @("ii.  Let p = 8  [inside Parallelogram]", "Wrong!", "Use Processing box (Rectangle)"),
        @("iii. Let k = 64  [inside Rectangle]", "Correct", "Processing box (Rectangle)"),
        @("iv.  Print 'Helo'  [inside Oval]", "Wrong!", "Use Input/Output box (Parallelogram)"),
        @("v.   Print 'Bye'  [inside Parallelogram]", "Correct", "Input / Output box (Parallelogram)"),
        @("vi.  Print K  [inside Rectangle]", "Wrong!", "Use Input/Output box (Parallelogram)")
    )
    for ($i = 0; $i -lt 6; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t6b.Cell($i + 2, 1) $ch8q2[$i][0] 9.2 0 0 $bg $DARK
        CellTxt $t6b.Cell($i + 2, 2) $(if ($isKey) { $ch8q2[$i][1] } else { "_________" }) 9.2 1 1 $bg $(if ($isKey) { $RED_K } else { $PURPLE })
        CellTxt $t6b.Cell($i + 2, 3) $(if ($isKey) { $ch8q2[$i][2] } else { "_" * 20 }) 9.2 1 1 $bg $(if ($isKey) { $RED_K } else { $PURPLE })
    }

    P "Q3. Write Algorithm & Flowchart sequence for both Textbook Pg 117 problems:" 10.2 1 0 0 4 2 $NAVY | Out-Null
    AnsBlock @(
        @("Q3(i). Print the triple of variable m having value 6 using variable t (Draw shapes in notebook too!):",
          "Algo/Flowchart: [Oval] Start -> [Rect] Let m = 6 -> [Rect] Let t = m * 3 -> [Parallelogram] Print t (18) -> [Oval] Stop.", 2),
        @("Q3(ii). Print the product of variables q=12 and r=5 using variable p:",
          "Algo/Flowchart: [Oval] Start -> [Rect] Let q = 12, r = 5 -> [Rect] Let p = q * r -> [Parallelogram] Print p (60) -> [Oval] Stop.", 2)
    ) $NAVY 3.4
    TeacherCheck

    # =========================================================================
    # PAGE 7: CH 8 FUN ZONE 1 - CANVA DOTTED ROBOT & FLOWCHART SHAPES
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 FUN ZONE 1: TRACE & COLOR CODING ROBOT & FLOWCHART SHAPES!" $ORNG
    Concept "INSTRUCTIONS: Carefully trace every dotted line of the friendly Coding Robot and all 4 Flowchart shapes on the right, then colour them neatly with crayons! (Oval = Pink, Rectangle = Yellow, Parallelogram = Light Blue, Diamond = Green)" $GOLD_L $GOLD_B

    Img $funCh8Dots 435

    AnsBlock @(
        @("1. Which shape on the right do we use to write 'Let s = a + b'?", "Process Box (Rectangle)", 1),
        @("2. Which shape on the right is used for BOTH 'Start' and 'Stop'?", "Oval (Start / Stop Box)", 1)
    ) $ORNG 4
    TeacherCheck

    # =========================================================================
    # PAGE 8: CH 8 FUN ZONE 2 - 2x2 CANVA ALGORITHM & VARIABLE COLORING GRID
    # =========================================================================
    PageBreak
    Banner "CHAPTER 8 FUN ZONE 2: TRACE & COLOR 4 ALGORITHM & VARIABLE SCENES!" $PURPLE
    Concept "INSTRUCTIONS: Trace the 4 dotted Chapter 8 illustrations below, colour them brightly, and write whether each picture shows an ALGORITHM, a CONSTANT, a VARIABLE, or CODING!" $PURP_L $PURPLE

    Img $funCh8Grid 435

    P "Label what concept each picture represents (Algorithm / Constant / Variable / Coding):" 10.2 1 0 0 4 2 $PURPLE | Out-Null
    $t8 = Tbl 3 2 @(0.50, 0.50) $PURPLE 4
    CellTxt $t8.Cell(1, 1) "Top Row (1 & 2)" 9.8 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $t8.Cell(1, 2) "Bottom Row (3 & 4)" 9.8 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $t8.Cell(2, 1) $(if ($isKey) { "1. School Bus -> Algorithm (Going to School)" } else { "1. _____________________________________" }) 9.8 1 0 (Rgb 255 255 255) $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $t8.Cell(2, 2) $(if ($isKey) { "3. Thermometer -> Variable (Weather changes)" } else { "3. _____________________________________" }) 9.8 1 0 (Rgb 255 255 255) $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $t8.Cell(3, 1) $(if ($isKey) { "2. Car Wheels -> Constant (4 wheels forever)" } else { "2. _____________________________________" }) 9.8 1 0 $ROW_A $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $t8.Cell(3, 2) $(if ($isKey) { "4. Owl with Laptop -> Coding / Programming" } else { "4. _____________________________________" }) 9.8 1 0 $ROW_A $(if ($isKey) { $RED_K } else { $DARK })
    TeacherCheck

    # =========================================================================
    # PAGE 9: CH 9 LESSON 1 - INTRO TO SCRATCH & LIVE SCRATCH SCREEN (PG 118-120)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 1: KNOWING THE SCRATCH SCREEN (Live scratch.mit.edu)" $NAVY
    Concept ("WELCOME TO CHAPTER 9 SCRATCH PROGRAMMING (Textbook Pages 118-120):`n" +
             "• A program is a set of instructions that performs a task, written in a programming language like Scratch (for beginners).`n" +
             "• Core Parts (Pg 119-120): Codes (Blocks), Scripts Area (where scripts get connected), Stage, Sprite, Sprite Library & Backdrop Library!`n" +
             "• New / Delete Sprite (Pg 120): Click the Cat+ Sprite Library icon to add; right-click a Sprite and click 'Delete' to remove.") $NAVY_L $NAVY

    Img $imgScrEdit 420

    P "Activity 1: Look at the REAL Scratch 3.0 Website Screenshot above & complete the facts:" 10.2 1 0 0 4 2 $NAVY | Out-Null
    $t9 = Tbl 5 2 @(0.62, 0.38) $NAVY 3.8
    CellTxt $t9.Cell(1, 1) "Scratch Screen Question (TB Pg 119-120)" 9.8 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $t9.Cell(1, 2) "Your Answer" 9.8 1 1 $NAVY (Rgb 255 255 255)
    $s1q = @(
        @("1. Where do we drag and connect script/command blocks?", "Scripts Area (middle blank area)"),
        @("2. What is the orange cat character on the Stage called?", "Sprite (Sprite1)"),
        @("3. Which two buttons sit at bottom-right to add characters & scenes?", "Sprite Library & Backdrop Library"),
        @("4. What colour flag button starts running Scratch scripts?", "Green Flag")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t9.Cell($i + 2, 1) $s1q[$i][0] 9.8 0 0 $bg $DARK
        CellTxt $t9.Cell($i + 2, 2) $(if ($isKey) { $s1q[$i][1] } else { "_" * 20 }) 9.8 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
    }

    AnsBlock @(
        @("Activity 2: How do you delete a Sprite you no longer want on the Stage? (TB Pg 120)",
          "Right-click on the Sprite (or click its trash-bin icon) and choose option Delete.", 1)
    ) $NAVY 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 10: CH 9 LESSON 2 - MOTION, SOUND, PEN & CONTROL SCRIPTS (PG 121-124)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 2: BASIC SCRIPTS — MOTION, SOUND & PEN (Pg 121-124)" $GREEN
    Concept ("4 BASIC BLOCK CATEGORIES IN CHAPTER 9 (TB Pg 121-124):`n" +
             "• MOTION (Pg 121): move steps (limit up to 200), turn CW / CCW, point in direction (90 = Right, -90 = Left, 0 = Up, 180 = Down).`n" +
             "• SOUND (Pg 122): play sound, play drum beats, rest (plays nothing), play note, set instrument (1 = Piano, Organ, Guitar...).`n" +
             "• PEN (Pg 123-124): pen down (draws), pen up (lifts), erase all (Clear), stamp (fixed image!), color numbers (0 Red, 70 Green, 130 Blue), size.") $GRN_L $GREEN

    Img $imgScrPen 410

    P "Activity 1: Match each Textbook Value (Pg 121 & Pg 123) to its Exact Effect:" 10.2 1 0 0 3 2 $GREEN | Out-Null
    $t10 = Tbl 5 2 @(0.58, 0.42) $GREEN 3.8
    CellTxt $t10.Cell(1, 1) "Scratch Value / Block" 9.8 1 0 $GREEN (Rgb 255 255 255)
    CellTxt $t10.Cell(1, 2) "What It Does" 9.8 1 1 $GREEN (Rgb 255 255 255)
    $bSq = @(
        @("1.  point in direction 0  /  point in direction 180", "0 points UP  |  180 points DOWN"),
        @("2.  set pen color to 0  /  70  /  130", "0 = Red,  70 = Green,  130 = Blue"),
        @("3.  erase all  (Clear block)  (TB Pg 123-124)", "Clears all pen marks & stamps"),
        @("4.  rest for 0.25 beats  (Sound script, Pg 122)", "Plays nothing (pause) for beats")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t10.Cell($i + 2, 1) $bSq[$i][0] 9.8 1 0 $bg $DARK
        CellTxt $t10.Cell($i + 2, 2) $(if ($isKey) { $bSq[$i][1] } else { "_" * 22 }) 9.8 1 1 $bg $(if ($isKey) { $RED_K } else { $GREEN })
    }

    AnsBlock @(
        @("Activity 2: Look at the live Pen screenshot above — which block made the lines thick enough (thickness 8)?",
          "set pen size to 8 (combined with pen down & repeat 4!).", 1)
    ) $GREEN 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 11: CH 9 LESSON 3 - CONTROL LOOPS & PROGRAMS 1 TO 6 (TB PG 124-128)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 3: CONTROL LOOPS & PROGRAMS 1 TO 6 (TB Pg 124-128)" $PURPLE
    Concept ("CONTROL SCRIPTS & TEXTBOOK PROGRAMS 1 - 6:`n" +
             "• repeat (n): Repeats scripts inside for the given number of times.   |   forever: Goes on repeating until stopped!`n" +
             "• Prog 1 (Pg 125): move 100 + turn CW 90.  |  Prog 2-3 (Pg 126-127): 4-color square & duplicated 4x square.`n" +
             "• Prog 4 (Pg 127): repeat 10 [move 20, wait 1s].  |  Prog 5 (Pg 128): Monkey forever turn 30 deg.  |  Prog 6 (Pg 128): Penguin repeat 4 (dir 0 & 90).") $PURP_L $PURPLE

    Img $imgScrBlocks 405

    P "Activity 1: Trace Textbook Programs 1 - 6 (Pages 125-128):" 10.2 1 0 0 3 2 $PURPLE | Out-Null
    $t11 = Tbl 5 3 @(0.24, 0.36, 0.40) $PURPLE 3.6
    CellTxt $t11.Cell(1, 1) "Program #" 9.6 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $t11.Cell(1, 2) "Key Blocks Used" 9.6 1 0 $PURPLE (Rgb 255 255 255)
    CellTxt $t11.Cell(1, 3) "Shape / Action Result" 9.6 1 0 $PURPLE (Rgb 255 255 255)
    $p16 = @(
        @("Program 2 & 3", "pen down + move 100 + turn 90 (4x)", "Draws a 4-sided Square"),
        @("Program 4", "repeat 10 [ move 20 -> wait 1s ]", "Sprite walks 200 steps total"),
        @("Program 5", "forever [ CCW 30 -> wait -> CW 30 ]", "Monkey wobbles until stopped"),
        @("Program 6", "repeat 4 [ dir 0 -> move 50 -> dir 90 ]", "Penguin steps up & right 4x")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t11.Cell($i + 2, 1) $p16[$i][0] 9.6 1 1 $bg $PURPLE
        CellTxt $t11.Cell($i + 2, 2) $(if ($isKey) { $p16[$i][1] } else { "_" * 20 }) 9.5 1 0 $bg $(if ($isKey) { $RED_K } else { $DARK })
        CellTxt $t11.Cell($i + 2, 3) $(if ($isKey) { $p16[$i][2] } else { "_" * 20 }) 9.5 1 0 $bg $(if ($isKey) { $RED_K } else { $DARK })
    }

    AnsBlock @(
        @("Activity 2: What is the difference between 'repeat 10' and 'forever' in Scratch Control blocks? (TB Pg 124)",
          "'repeat 10' stops after running 10 times; 'forever' keeps repeating until the user stops the program.", 1)
    ) $PURPLE 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 12: CH 9 LESSON 4 - PROGRAMS 7 & 8 (LIVE SCRATCH WEBSITE PG 129)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 4: PROGRAMS 7 & 8 — WIZARD & MOON ROCKET (Pg 129)" $NAVY
    Concept ("TEXTBOOK PAGE 129 PROGRAMS ON LIVE SCRATCH 3.0:`n" +
             "• Program 7 (Desert Wizard): Uses 'repeat 4' -> move 40, turn CW 30 deg, wait 1s, turn CCW 30 deg, move 40, wait 1s.`n" +
             "• Program 8 (Moon Space): Uses 'repeat 10' -> move 200 steps, turn CCW 90 degrees, wait 0.5 seconds.") $NAVY_L $NAVY

    ImgPair $imgScrProg7 "Live Scratch: Program 7 (Desert + Wizard)" $imgScrProg8 "Live Scratch: Program 8 (Moon + 200 Steps)" $NAVY 242

    P "Activity 1: Compare the two real Scratch screenshots above:" 10.2 1 0 0 4 2 $NAVY | Out-Null
    $t12 = Tbl 5 3 @(0.34, 0.33, 0.33) $NAVY 3.8
    CellTxt $t12.Cell(1, 1) "Program Feature" 9.8 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $t12.Cell(1, 2) "Scratch Program 7" 9.8 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $t12.Cell(1, 3) "Scratch Program 8" 9.8 1 1 $NAVY (Rgb 255 255 255)
    $cmp = @(
        @("1. Backdrop Used", "Desert", "Moon"),
        @("2. Repeat Count", "repeat 4 times", "repeat 10 times"),
        @("3. Move Steps & Turn", "40 steps | 30 deg CW/CCW", "200 steps | 90 deg CCW"),
        @("4. Wait Pause Time", "1 second", "0.5 seconds (half second)")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t12.Cell($i + 2, 1) $cmp[$i][0] 9.6 1 0 $bg $DARK
        CellTxt $t12.Cell($i + 2, 2) $(if ($isKey) { $cmp[$i][1] } else { "_" * 17 }) 9.6 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
        CellTxt $t12.Cell($i + 2, 3) $(if ($isKey) { $cmp[$i][2] } else { "_" * 17 }) 9.6 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
    }

    AnsBlock @(
        @("Activity 2: In Program 7, how many total steps does Wizard walk in ONE round (40+40)? What about after repeat 4?",
          "80 steps in one round; 4 x 80 = 320 total steps.", 1)
    ) $NAVY 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 13: CH 9 LESSON 5 - PROGRAMS 9 & 10 LIVE SCREENSHOTS (PG 130-131)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 5: PROGRAMS 9 & 10 — +/- STEPS & MULTI-SPRITE (Pg 130-131)" $GREEN
    Concept ("NEGATIVE STEPS & MULTI-SPRITE RULE (TB Pg 130-131):`n" +
             "• Program 9 (Party + Ballerina): 'repeat 5' [move 50 -> wait 1s -> move -100 -> wait 1s -> move 50 -> wait 1s]. Negative (-) moves BACKWARD!`n" +
             "• Program 10 (Ocean + 3 Sprites): 'There are 3 Sprites present (Octopus, Fish, Crab). Scripts can be written for every Sprite. Script is connected to Fish!'") $GRN_L $GREEN

    ImgPair $imgScrProg9 "Live Scratch: Program 9 (Party Ballerina)" $imgScrOcean "Live Scratch: Ocean Stage (Octopus, Crab, Fish)" $GREEN 242

    P "Activity 1: Trace Ballerina's position (+50, -100, +50) and Ocean Multi-Sprite Facts:" 10.2 1 0 0 4 2 $GREEN | Out-Null
    $t13 = Tbl 5 2 @(0.62, 0.38) $GREEN 3.8
    CellTxt $t13.Cell(1, 1) "Program 9 & Program 10 Question" 9.8 1 0 $GREEN (Rgb 255 255 255)
    CellTxt $t13.Cell(1, 2) "Your Answer" 9.8 1 1 $GREEN (Rgb 255 255 255)
    $p910 = @(
        @("1. In Program 9, which direction does 'move -100 steps' go?", "Backward / Left (-100)"),
        @("2. Where does Ballerina end after +50, -100, +50? (+50 - 100 + 50 = ?)", "0 (Back to start!)"),
        @("3. Name the 3 Sprites present in Ocean Program 10 (TB Pg 130-131):", "Octopus, Fish, and Crab"),
        @("4. To which Sprite is the Program 10 script connected?", "Fish (Sprite Fish)")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t13.Cell($i + 2, 1) $p910[$i][0] 9.6 0 0 $bg $DARK
        CellTxt $t13.Cell($i + 2, 2) $(if ($isKey) { $p910[$i][1] } else { "_" * 20 }) 9.6 1 1 $bg $(if ($isKey) { $RED_K } else { $GREEN })
    }

    AnsBlock @(
        @("Activity 2: In Program 10 (TB Pg 130), what angles does Fish turn inside 'repeat 10' and what does '.5 seconds' mean?",
          "Turns 60 degrees CW then 60 degrees CCW; '.5 seconds' means half a second (0.5 sec).", 1)
    ) $GREEN 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 14: CH 9 LESSON 6 - OFFICIAL TEXTBOOK EX Q1 BLANKS & Q2(i)-(ii) (PG 132)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 6: OFFICIAL EXERCISE — Q1 BLANKS & Q2(i)-(ii) (Pg 132)" $NAVY
    Concept "WORD BANK FROM 'LET US REVISE' (Pg 131):   program   |   language   |   beginners   |   Sprite   |   place   |   Scripts   |   Backdrop" $NAVY_L $NAVY

    P "Q1. Official Textbook Fill in the Blanks (Page 132 — All 7 items):" 10.2 1 0 0 3 2 $NAVY | Out-Null
    $t14 = Tbl 8 2 @(0.68, 0.32) $NAVY 3.6
    CellTxt $t14.Cell(1, 1) "Official Textbook Sentence (Pg 132)" 9.6 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $t14.Cell(1, 2) "Missing Word" 9.6 1 1 $NAVY (Rgb 255 255 255)
    $q1 = @(
        @("i.    A ________________ is a set of instructions that performs a task.", "program"),
        @("ii.   A program is written in a programming ________________.", "language"),
        @("iii.  Scratch is a programming language for ________________.", "beginners"),
        @("iv.  ________________ is a shape that is operated upon for various actions.", "Sprite"),
        @("v.   Scripts Area is the ________________ where scripts / commands are placed.", "place"),
        @("vi.  ________________ are commands of actions that can be applied to the Sprites.", "Scripts"),
        @("vii. ________________ is a colourful picture that appears on the stage.", "Backdrop")
    )
    for ($i = 0; $i -lt 7; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t14.Cell($i + 2, 1) $q1[$i][0] 9.6 0 0 $bg $DARK
        CellTxt $t14.Cell($i + 2, 2) $(if ($isKey) { $q1[$i][1] } else { "_" * 17 }) 9.6 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
    }

    P "Q2 (i) & (ii). Write the Scratch programs neatly on the lines below (TB Pg 132):" 10.2 1 0 0 5 2 $PURPLE | Out-Null
    AnsBlock @(
        @("Q2 (i). Write a Scratch program to make a Ball jump 10 times:",
          "when Green Flag clicked -> repeat 10 [ change y by 50 -> wait 0.3 seconds -> change y by -50 -> wait 0.3 seconds ].", 3),
        @("Q2 (ii). Write a Scratch program to make a text 'Twinkle Twinkle' blink 12 times:",
          "Text Sprite 'Twinkle Twinkle' -> when Green Flag clicked -> repeat 12 [ show -> wait 0.5 seconds -> hide -> wait 0.5 seconds ].", 3)
    ) $PURPLE 3.8
    TeacherCheck

    # =========================================================================
    # PAGE 15: CH 9 LESSON 7 - OFFICIAL EX Q2(iii)-(iv), APPLICATION & DEBUG (PG 132)
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 · LESSON 7: OFFICIAL EX Q2(iii)-(iv), OWN PROJECT & DEBUG (Pg 132)" $PURPLE
    Concept ("CODING HINTS FOR Q2 (iii) & (iv):`n" +
             "• Q2(iii) Rectangle (Length 50, Breadth 35): Put 'pen down', then 'repeat 2' [move 50 -> turn CW 90 -> move 35 -> turn CW 90]!`n" +
             "• Q2(iv) Monkey Round & Round: Moving forward + turning in a 'repeat 12' or 'forever' loop makes Monkey spin in a circle!") $PURP_L $PURPLE

    P "Write Q2 (iii), Q2 (iv), plan your Application project, and solve the 2 debugging questions:" 10.2 1 0 0 3 2 $PURPLE | Out-Null
    AnsBlock @(
        @("Q2 (iii). Draw a rectangle of length 50 and breadth 35 using any Sprite (TB Pg 132):",
          "pen down -> repeat 2 [ move 50 steps -> turn CW 90 degrees -> move 35 steps -> turn CW 90 degrees ] -> pen up.", 3),
        @("Q2 (iv). Make a Monkey (sprite) go round and round (TB Pg 132):",
          "when Green Flag clicked -> repeat 12 (or forever) [ move 20 steps -> turn CW 30 degrees -> wait 0.2 seconds ].", 3),
        @("Application (Pg 132): Design YOUR OWN Scratch Project (Sprite + Backdrop + Script blocks):",
          "Sprite: Rocket Ship   |   Backdrop: Moon   |   Script: repeat 10 [ move 20 steps -> turn CW 15 degrees -> wait 0.2s ].", 2),
        @("Debug Challenge: Why is 'repeat 4 [ move 50 -> turn 90 -> move 35 -> turn 90 ]' wrong for a rectangle?",
          "A rectangle has 2 pairs of length + breadth sides, so it should use repeat 2 (not repeat 4).", 1),
        @("Stamp Question: Can a 'stamp' image of a Sprite move? Which block clears it? (TB Pg 123)",
          "NO, a stamp cannot be moved; it is cleared using the 'erase all' (Clear) block.", 1)
    ) $PURPLE 3.6
    TeacherCheck

    # =========================================================================
    # PAGE 16: CH 9 FUN ZONE 1 - CONNECT DOTS 1-16 SCRATCH CAT & REPEAT BLOCK
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 FUN ZONE 1: CONNECT DOTS (1-16), TRACE & COLOR SCRATCH CAT!" $ORNG
    Concept "INSTRUCTIONS: Join dots 1 -> 16 around the Scratch Cat, trace all dotted lines & blocks on the right, fill in the missing 4th block, and color! (Orange Cat, Gold repeat/wait, Blue move)" $GOLD_L $GOLD_B

    Img $funCh9Cat 450

    AnsBlock @(
        @("1. Fill the empty 4th dotted block above with a Motion turn block from Program 7:", "turn CW [ 30 ] degrees", 1),
        @("2. Circle One: What is this friendly cat called in Scratch?   (  Backdrop  /  Sprite  /  Stage  )", "Sprite", 1)
    ) $ORNG 4
    TeacherCheck

    # =========================================================================
    # PAGE 17: CH 9 FUN ZONE 2 - 2x2 CANVA SCRATCH SPRITES & BACKDROPS GRID
    # =========================================================================
    PageBreak
    Banner "CHAPTER 9 FUN ZONE 2: TRACE & COLOR 4 SCRATCH SPRITES & BACKDROPS!" $GREEN
    Concept "INSTRUCTIONS: Join dots 1-12 on the Cat, trace every dotted sprite & stage below (Cat, Desert Wizard, Moon Space Rover, Ocean Fish + Crab + Penguin), and colour them neatly!" $GRN_L $GREEN

    Img $funCh9Grid 430

    P "Label the 4 Scratch Sprites & Scenes you traced above:" 10.2 1 0 0 3 2 $GREEN | Out-Null
    $t17 = Tbl 3 2 @(0.50, 0.50) $GREEN 3.8
    CellTxt $t17.Cell(1, 1) "Top Row (1 & 2)" 9.6 1 1 $GREEN (Rgb 255 255 255)
    CellTxt $t17.Cell(1, 2) "Bottom Row (3 & 4)" 9.6 1 1 $GREEN (Rgb 255 255 255)
    CellTxt $t17.Cell(2, 1) $(if ($isKey) { "1. Scratch Cat Sprite (1-12 Connect Dots)" } else { "1. _____________________________________" }) 9.8 1 0 (Rgb 255 255 255) $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $t17.Cell(2, 2) $(if ($isKey) { "3. Moon Backdrop & Space Rover (Prog 8)" } else { "3. _____________________________________" }) 9.8 1 0 (Rgb 255 255 255) $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $t17.Cell(3, 1) $(if ($isKey) { "2. Desert Backdrop & Wizard Sprite (Prog 7)" } else { "2. _____________________________________" }) 9.8 1 0 $ROW_A $(if ($isKey) { $RED_K } else { $DARK })
    CellTxt $t17.Cell(3, 2) $(if ($isKey) { "4. Fish, Crab & Penguin Sprites (Prog 6 & 10)" } else { "4. _____________________________________" }) 9.8 1 0 $ROW_A $(if ($isKey) { $RED_K } else { $DARK })
    TeacherCheck

    # =========================================================================
    # PAGE 18: GRAND REVIEW QUICK QUIZ (CH 8 & CH 9 - 10 MARKS) & CERTIFICATE
    # =========================================================================
    PageBreak
    Banner "TERM 3 GRAND REVIEW QUICK QUIZ (10 MARKS — CH 8 & CH 9) & CERTIFICATE" $NAVY
    P "Part 1: Term 3 Quick Check Quiz (Q1-Q5 Algorithm/Flowchart + Q6-Q10 Scratch — 10 Marks):" 10.2 1 0 0 2 2 $NAVY | Out-Null

    $qz = Tbl 11 2 @(0.70, 0.30) $NAVY 3.3
    CellTxt $qz.Cell(1, 1) "Question (Chapters 8 & 9)" 9.5 1 0 $NAVY (Rgb 255 255 255)
    CellTxt $qz.Cell(1, 2) "Your Answer" 9.5 1 1 $NAVY (Rgb 255 255 255)
    $qzs = @(
        @("1. [Ch 8] A step-by-step process of doing a work is called an ____________.", "Algorithm"),
        @("2. [Ch 8] Is 'number of hands a man has' a Constant or Variable?", "Constant"),
        @("3. [Ch 8] Which Flowchart box is shaped like an Oval for Start / Stop?", "Start / Stop box"),
        @("4. [Ch 8] 'Let p = 8' must be placed inside which box? (Rectangle / Oval)", "Processing (Rectangle)"),
        @("5. [Ch 8] Every path in a Flowchart should lead to ____________.", "Stop"),
        @("6. [Ch 9] Scratch is a programming language specially made for ____________.", "beginners"),
        @("7. [Ch 9] The place where scripts / commands are placed is ____________.", "Scripts Area"),
        @("8. [Ch 9] Which Pen color number gives Green in Scratch? (0 / 70 / 130)", "70 (Green)"),
        @("9. [Ch 9] In Program 9, does 'move -100 steps' move forward or backward?", "Backward"),
        @("10. [Ch 9] In Program 10 (Ocean stage), which Sprite holds the script?", "Fish")
    )
    for ($i = 0; $i -lt 10; $i++) {
        $bg = if ($i % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $qz.Cell($i + 2, 1) $qzs[$i][0] 9.4 0 0 $bg $DARK
        CellTxt $qz.Cell($i + 2, 2) $(if ($isKey) { $qzs[$i][1] } else { "_" * 15 }) 9.4 1 1 $bg $(if ($isKey) { $RED_K } else { $NAVY })
    }

    P "" 2 0 0 0 2 0 | Out-Null
    Concept ("MY JUNIOR CODER PLEDGE:  'I promise to design clear Algorithms & Flowcharts before coding, test my Scratch scripts patiently, and create awesome safe projects!'   Student Sign: __________________   Date: ________") $GOLD_L $GOLD_B

    P "TERM 3 WORKBOOK ASSESSMENT RUBRIC (100 MARKS TOTAL):" 9.8 1 0 0 3 1.5 $PURPLE | Out-Null
    $rub = Tbl 2 5 @(0.20, 0.20, 0.20, 0.20, 0.20) $PURPLE 3.2
    CellTxt $rub.Cell(1, 1) "Ch 8 Basics (Pg 2-4)`n/ 20" 9 1 1 $PURP_L $PURPLE
    CellTxt $rub.Cell(1, 2) "Flowcharts (Pg 5-6)`n/ 20" 9 1 1 $PURP_L $PURPLE
    CellTxt $rub.Cell(1, 3) "Ch 9 IDE & Prog (9-13)`n/ 25" 9 1 1 $PURP_L $PURPLE
    CellTxt $rub.Cell(1, 4) "Ex & Fun Zones (7-8,14-17)`n/ 25" 9 1 1 $PURP_L $PURPLE
    CellTxt $rub.Cell(1, 5) "Grand Quiz (Pg 18)`n/ 10" 9 1 1 $PURP_L $PURPLE
    for ($c = 1; $c -le 5; $c++) { CellTxt $rub.Cell(2, $c) $(if ($isKey) { "Full Marks" } else { "_____ / " + @(20,20,25,25,10)[$c-1] }) 9 1 1 (Rgb 255 255 255) $(if ($isKey) { $RED_K } else { $DARK }) }

    P "" 2 0 0 0 2 0 | Out-Null
    $cert = Tbl 1 1 @(1.0) $GOLD_B 4.5
    CellTxt $cert.Cell(1, 1) ("CERTIFICATE OF ACHIEVEMENT — PRIMARY 3 TERM 3 INFORMATION TECHNOLOGY`n" +
                               "Awarded to: ______________________________________   of Primary 3 for completing Chapter 8 (Algorithm & Flowchart) and Chapter 9 (Scratch Programming)!`n" +
                               "Teacher Signature: ___________________________     Total Score: _______ / 100     Date: ______________") 9.5 1 1 $GRN_L $GREEN

    # Clean old 14-page files if any before saving 18-page files
    $base = if ($isKey) { "P3_IT_Term3_Comprehensive_Workbook_Answer_Key_18Pages" } else { "P3_IT_Term3_Comprehensive_Workbook_18Pages" }
    $docx = Join-Path $outDir "$base.docx"
    $pdf  = Join-Path $outDir "$base.pdf"
    $doc.SaveAs2([string]$docx, 16)
    $doc.ExportAsFixedFormat([string]$pdf, 17)
    $doc.Close(0)
    Write-Host "Saved $base (.docx & .pdf)"
}

try {
    Build-Workbook $false
    Build-Workbook $true
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
