$ErrorActionPreference = "Stop"

$outDir    = "D:\School 26-27\03 - Primary 3\Term 3"
$assetsDir = Join-Path $outDir "assets"
$logoPath  = Join-Path $assetsDir "logo.png"

if (!(Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }

Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function Rgb($r, $g, $b) { return ($r + ($g * 256) + ($b * 65536)) }

$NAVY   = Rgb 27 79 114
$NAVY_L = Rgb 235 245 251
$PURP   = Rgb 91 44 111
$PURP_L = Rgb 245 238 248
$GREEN  = Rgb 27 94 32
$GRN_L  = Rgb 234 247 234
$GOLD_L = Rgb 254 249 231
$GOLD_B = Rgb 183 149 11
$ORNG   = Rgb 183 102 6
$DARK   = Rgb 30 40 48
$GRAY   = Rgb 90 100 110
$ROW_A  = Rgb 248 250 252

function Style-Cell($cell, $txt, $sz, $bold, $align, $bg, $col = $DARK) {
    $cell.VerticalAlignment = 1
    if ($bg -ne 0) { $cell.Shading.BackgroundPatternColor = $bg }
    $cell.Range.Text = [string]$txt
    $cell.Range.Font.Name = "Calibri"
    $cell.Range.Font.Size = [float]$sz
    $cell.Range.Font.Bold = $bold
    $cell.Range.Font.Color = $col
    $cell.Range.ParagraphFormat.Alignment = $align
    $cell.Range.ParagraphFormat.SpaceBefore = 0
    $cell.Range.ParagraphFormat.SpaceAfter = 0
}

try {
    # =========================================================================
    # 1. P3 TERM 3 SYLLABUS (1 PAGE PORTRAIT - CHAPTER 8 & CHAPTER 9 ONLY)
    # =========================================================================
    $docS = $word.Documents.Add()
    $secS = $docS.Sections.Item(1)
    $secS.PageSetup.PaperSize = 7 # A4
    $secS.PageSetup.TopMargin = 32; $secS.PageSetup.BottomMargin = 32
    $secS.PageSetup.LeftMargin = 40; $secS.PageSetup.RightMargin = 40
    $uwS = $secS.PageSetup.PageWidth - $secS.PageSetup.LeftMargin - $secS.PageSetup.RightMargin

    $pL = $docS.Content.Paragraphs.Item(1)
    $pL.Alignment = 1; $pL.SpaceBefore = 0; $pL.SpaceAfter = 4
    $sh = $pL.Range.InlineShapes.AddPicture($logoPath)
    $sh.LockAspectRatio = -1; $sh.Width = 72

    function Add-ParaS($txt, $sz, $b, $align, $sb, $sa, $col) {
        $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $p = $docS.Content.Paragraphs.Last
        $p.Range.Text = [string]$txt
        $p.Range.Font.Name = "Calibri"; $p.Range.Font.Size = [float]$sz; $p.Range.Font.Bold = $b; $p.Range.Font.Color = $col
        $p.Alignment = $align; $p.SpaceBefore = [float]$sb; $p.SpaceAfter = [float]$sa
    }

    Add-ParaS "SINGAPORE SCHOOL KINDERLAND" 17 1 1 0 2 $NAVY
    Add-ParaS "PRIMARY 3 • INFORMATION TECHNOLOGY (IT) • TERM 3 SYLLABUS" 11.5 1 1 0 3 $GREEN
    Add-ParaS "Academic Year 2026 - 2027  •  Term 3 Prescribed Syllabus (2 Chapters Only)" 10 0 1 0 10 $GRAY

    $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $tblS = $docS.Tables.Add($docS.Content.Paragraphs.Last.Range, 3, 4)
    $tblS.Borders.Enable = 1; $tblS.Borders.OutsideColor = $NAVY; $tblS.Borders.InsideColor = (Rgb 190 205 215)
    $tblS.PreferredWidthType = 3; $tblS.PreferredWidth = $uwS
    $tblS.TopPadding = 7; $tblS.BottomPadding = 7; $tblS.LeftPadding = 7; $tblS.RightPadding = 7
    $sWidths = @(0.16, 0.25, 0.44, 0.15)
    for ($i = 0; $i -lt 4; $i++) { $tblS.Columns.Item($i + 1).Width = $uwS * $sWidths[$i] }

    $sHeads = @("Chapter No.", "Chapter Title", "Prescribed Topics & Learning Scope", "Textbook Pages")
    for ($c = 1; $c -le 4; $c++) { Style-Cell $tblS.Cell(1, $c) $sHeads[$c - 1] 10.5 1 1 $NAVY (Rgb 255 255 255) }

    Style-Cell $tblS.Cell(2, 1) "Chapter 8" 11 1 1 $PURP_L $PURP
    Style-Cell $tblS.Cell(2, 2) "Algorithm and`nFlowchart" 11 1 1 $PURP_L $DARK
    Style-Cell $tblS.Cell(2, 3) ("• 8.1 Algorithm: Step-by-step process definition & 'Going to School' example`n" +
                                  "• 8.2 Values — Constants and Variables, Variable naming rules & Let statements`n" +
                                  "• 8.3 Algorithms for Mathematical Applications (Algorithms 1-4: Sum, Double, Half, Triple)`n" +
                                  "• 8.4 Flowchart & its Symbols (Start/Stop, Processing, Decision, Input/Output, Flow lines)`n" +
                                  "• 8.5 Rules of a Flowchart & 8.6 Flowchart Examples 1-3 + Ch 8 Exercise (Q1-Q3)") 10 0 0 (Rgb 255 255 255) $DARK
    Style-Cell $tblS.Cell(2, 4) "Pages`n111 - 117" 10.5 1 1 (Rgb 255 255 255) $PURP

    Style-Cell $tblS.Cell(3, 1) "Chapter 9" 11 1 1 $NAVY_L $NAVY
    Style-Cell $tblS.Cell(3, 2) "Scratch`nProgramming" 11 1 1 $NAVY_L $DARK
    Style-Cell $tblS.Cell(3, 3) ("• 9.1 & 9.2 Introduction & Knowing the Scratch Screen (Sprite, Sprite Library, New/Delete Sprite, Scripts Area, Scripts, Stage & Backdrop Library)`n" +
                                  "• 9.3 Basic Scripts: Motion (steps, turn, direction), Sound (pop, drum, rest, note, Piano), Pen (pen down/up, erase all, stamp, color, size), Control (repeat, forever)`n" +
                                  "• 9.4 Simple Scratch Programs 1 to 10 (Squares, Loops, Monkey, Penguin, Wizard, Moon Rover, Ballerina +/- steps, Multi-sprite Ocean)`n" +
                                  "• Let Us Revise (7 definitions) + Ch 9 Exercises Q1-Q2 & Application Project") 10 0 0 (Rgb 255 255 255) $DARK
    Style-Cell $tblS.Cell(3, 4) "Pages`n118 - 132" 10.5 1 1 (Rgb 255 255 255) $NAVY

    Add-ParaS "" 6 0 0 8 4 $DARK
    $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $boxS = $docS.Tables.Add($docS.Content.Paragraphs.Last.Range, 1, 1)
    $boxS.Borders.Enable = 1; $boxS.Borders.OutsideColor = $GOLD_B
    $boxS.PreferredWidthType = 3; $boxS.PreferredWidth = $uwS
    $boxS.TopPadding = 8; $boxS.BottomPadding = 8; $boxS.LeftPadding = 10; $boxS.RightPadding = 10
    Style-Cell $boxS.Cell(1, 1) ("TERM 3 ASSESSMENT & RESOURCE SUMMARY (PRIMARY 3 IT):`n" +
                                   "• Prescribed Textbook Scope: ONLY Chapter 8 (Algorithm and Flowchart, Pg 111-117) and Chapter 9 (Scratch Programming, Pg 118-132). *(Chapter 10 Paint is excluded for Term 3.)*`n" +
                                   "• Accompanying Study Workbook: 18-Page Comprehensive Student Workbook (Ch 8 & Ch 9 Lessons, Official Textbook Exercises, Trace & Color Fun Zones, and Grand Review).`n" +
                                   "• Term Assessment Focus: Constants vs Variables, Math Algorithms & Flowchart symbol rectification, Scratch IDE & Motion/Sound/Pen/Control scripts, Programs 1-10 tracing, and coding tasks.") 10 0 0 $GOLD_L $DARK

    $sylDocx = Join-Path $outDir "P3_IT_Term_3_Syllabus.docx"
    $sylPdf  = Join-Path $outDir "P3_IT_Term_3_Syllabus.pdf"
    $docS.SaveAs2([string]$sylDocx, 16)
    $docS.ExportAsFixedFormat([string]$sylPdf, 17)
    $docS.Close(0)
    Write-Host "Saved P3_IT_Term_3_Syllabus (.docx & .pdf)"

    # =========================================================================
    # 2. P3 TERM 3 TERM PLAN (1 PAGE LANDSCAPE - EXACT 8-WEEK SCHOOL FORMAT)
    # =========================================================================
    $docP = $word.Documents.Add()
    $secP = $docP.Sections.Item(1)
    $secP.PageSetup.PaperSize = 7 # A4
    $secP.PageSetup.Orientation = 1 # Landscape
    $secP.PageSetup.TopMargin = 22; $secP.PageSetup.BottomMargin = 20
    $secP.PageSetup.LeftMargin = 24; $secP.PageSetup.RightMargin = 24
    $uwP = $secP.PageSetup.PageWidth - $secP.PageSetup.LeftMargin - $secP.PageSetup.RightMargin

    $pH1 = $docP.Content.Paragraphs.Item(1)
    $pH1.Alignment = 1; $pH1.SpaceBefore = 0; $pH1.SpaceAfter = 1
    $pH1.Range.Text = "Singapore School Kinderland"
    $pH1.Range.Font.Name = "Calibri"; $pH1.Range.Font.Size = 15; $pH1.Range.Font.Bold = 1; $pH1.Range.Font.Color = $GREEN

    $er = $docP.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $pH2 = $docP.Content.Paragraphs.Last
    $pH2.Alignment = 1; $pH2.SpaceBefore = 0; $pH2.SpaceAfter = 6
    $pH2.Range.Text = "Primary 3 · IT · Term Plan · Term 3"
    $pH2.Range.Font.Name = "Calibri"; $pH2.Range.Font.Size = 11.5; $pH2.Range.Font.Bold = 1; $pH2.Range.Font.Color = $DARK

    $er = $docP.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $tTbl = $docP.Tables.Add($docP.Content.Paragraphs.Last.Range, 5, 16)
    $tTbl.Borders.Enable = 1; $tTbl.Borders.OutsideColor = (Rgb 140 150 160); $tTbl.Borders.InsideColor = (Rgb 170 180 190)
    $tTbl.PreferredWidthType = 3; $tTbl.PreferredWidth = $uwP
    $tTbl.TopPadding = 3.5; $tTbl.BottomPadding = 3.5; $tTbl.LeftPadding = 3; $tTbl.RightPadding = 3

    $colW = @(0.045, 0.085, 0.044, 0.085, 0.044, 0.085, 0.044, 0.085, 0.044, 0.085, 0.044, 0.085, 0.044, 0.085, 0.044, 0.052)
    for ($i = 0; $i -lt 16; $i++) { $tTbl.Columns.Item($i + 1).Width = $uwP * $colW[$i] }

    $tTbl.Cell(1, 1).Shading.BackgroundPatternColor = (Rgb 250 250 250)
    $tTbl.Cell(2, 1).Shading.BackgroundPatternColor = (Rgb 250 250 250)
    $tTbl.Cell(3, 1).Shading.BackgroundPatternColor = (Rgb 250 250 250)

    $wkTopics = @(
        @("Ch 8: Algorithm, Constants & Vars (Pg 111-114)", $PURP_L, $PURP),
        @("Ch 8: Flowchart Symbols & Rules (Pg 115-117)", $PURP_L, $PURP),
        @("Ch 9: Scratch IDE, Motion/Sound/Pen (Pg 118-124)", $NAVY_L, $NAVY),
        @("Ch 9: Control & Programs 1 - 10 (Pg 124-131)", $NAVY_L, $NAVY),
        @("Ch 8 Review, Ex Q1-Q3 & Fun Zone", (Rgb 252 229 205), (Rgb 160 64 0)),
        @("Ch 9 Review, Ex Q1-Q2 & Fun Zone", (Rgb 252 229 205), (Rgb 160 64 0)),
        @("Term Review & Quiz", $GRN_L, $GREEN)
    )
    Style-Cell $tTbl.Cell(1, 16) "Exam" 8.2 1 1 (Rgb 244 204 204) (Rgb 140 30 30)
    Style-Cell $tTbl.Cell(2, 16) "Wk 8" 8 1 1 (Rgb 245 245 245) $DARK
    Style-Cell $tTbl.Cell(3, 16) "Assessment" 7.2 1 1 (Rgb 242 245 248) $DARK

    for ($w = 6; $w -ge 0; $w--) {
        $c1 = 2 + ($w * 2); $c2 = $c1 + 1
        Style-Cell $tTbl.Cell(3, $c1) "Lesson Objective" 7.8 1 1 (Rgb 242 245 248) $DARK
        Style-Cell $tTbl.Cell(3, $c2) "Content" 7.8 1 1 (Rgb 242 245 248) $DARK

        $tTbl.Cell(2, $c1).Merge($tTbl.Cell(2, $c2))
        Style-Cell $tTbl.Cell(2, $c1) "Wk $($w+1)" 8 1 1 (Rgb 245 245 245) $DARK

        $tTbl.Cell(1, $c1).Merge($tTbl.Cell(1, $c2))
        Style-Cell $tTbl.Cell(1, $c1) $wkTopics[$w][0] 8.1 1 1 $wkTopics[$w][1] $wkTopics[$w][2]
    }

    Style-Cell $tTbl.Cell(4, 1) "Day 1" 8.5 1 1 $GRN_L $GREEN
    Style-Cell $tTbl.Cell(5, 1) "Day 2" 8.5 1 1 $GRN_L $GREEN

    $day1Objs = @(
        "St will define Algorithm as a step-by-step process ('Going to School') and distinguish Constants (fixed) from Variables (changing).",
        "St will define Flowchart, identify 5 standard symbols (Start/Stop oval, Process rect, Decision diamond, I/O parallelogram, Flow lines) and flowchart rules.",
        "St will define Program, Programming Language & Scratch, navigate the Scratch screen (Sprite, Scripts Area, Stage, Libraries) and add/delete sprites.",
        "St will understand Control blocks (repeat, forever) and build Scratch Programs 1-6 (90-deg turns, multicolor pen square, loops, Monkey & Penguin).",
        "St will complete Ch 8 Exercise Q1 (Identifying boxes) & Q2 (Rectifying wrong flowchart symbols for Start, Let p=8, Print 'Helo', Print K).",
        "St will master all 7 'Let Us Revise' definitions and solve Ch 9 Exercise Q1 (Fill blanks i-vii) & Q2(i)-(ii) (Ball jump & Twinkle blink).",
        "St will revise both Ch 8 (Algorithm/Flowchart) and Ch 9 (Scratch IDE, Scripts & Programs 1-10) through oral & board drills."
    )
    $day1Cont = @(
        "TB Pg 111-113`nWB Pg 2-3`nAlgo & Vars",
        "TB Pg 115-116`nWB Pg 5`nSymbols & Ex",
        "TB Pg 118-120`nWB Pg 9`nScratch IDE",
        "TB Pg 124-128`nWB Pg 11-12`nProg 1 - 6",
        "TB Pg 117`nWB Pg 6`nCh 8 Ex Q1-Q2",
        "TB Pg 131-132`nWB Pg 14-15`nCh 9 Q1 & Q2a",
        "WB Pg 1-17`nFull Term 3`nRevision"
    )
    $day2Objs = @(
        "St will apply variable naming rules & Let statements (Let x=6), classify 10 constants/variables (Pg 113), and write Math Algorithms 1-4 (Sum, Double, Half, Triple).",
        "St will trace Flowchart Examples 1-3 (Pg 116) step-by-step from Start to Stop and practice drawing neat oval, rectangle & parallelogram boxes.",
        "St will test Motion (steps/turn/direction), Sound (pop, drum, rest, note, Piano) & Pen scripts (pen down/up, erase all, stamp, color, size) in Scratch lab.",
        "St will build & compare Programs 7-10 (Desert Wizard repeat 4, Moon Rover repeat 10, Ballerina +50/-100 steps, 3-sprite Ocean Fish script).",
        "St will solve Ch 8 Exercise Q3 (Algorithm & Flowchart for triple m=6 & product q=12, r=5) and enjoy Ch 8 Trace & Color Fun Zones (Pg 7-8).",
        "St will code Q2(iii) 50x35 Rectangle & Q2(iv) Monkey circle + Own Project (Application), then enjoy Ch 9 Trace & Color Fun Zones (Pg 16-17).",
        "St will complete the 10-Mark Grand Review Quick Quiz (both Ch 8 & Ch 9) and earn the Term 3 Coding Certificate."
    )
    $day2Cont = @(
        "TB Pg 113-114`nWB Pg 3-4`nMath Algos",
        "TB Pg 116`nWB Pg 5`nExamples 1-3",
        "TB Pg 121-124`nWB Pg 10`nBasic Scripts",
        "TB Pg 129-131`nWB Pg 13`nProg 7 - 10",
        "TB Pg 117`nWB Pg 6-8`nQ3 & Fun Zone",
        "TB Pg 132`nWB Pg 15-17`nQ2b & Fun Zone",
        "WB Pg 18`nGrand Quiz`n& Cert."
    )

    for ($w = 0; $w -lt 7; $w++) {
        $c1 = 2 + ($w * 2); $c2 = $c1 + 1
        Style-Cell $tTbl.Cell(4, $c1) $day1Objs[$w] 7.3 0 0 (Rgb 255 255 255)
        Style-Cell $tTbl.Cell(4, $c2) $day1Cont[$w] 7.2 0 0 (Rgb 250 250 250)
        Style-Cell $tTbl.Cell(5, $c1) $day2Objs[$w] 7.3 0 0 (Rgb 255 255 255)
        Style-Cell $tTbl.Cell(5, $c2) $day2Cont[$w] 7.2 0 0 (Rgb 250 250 250)
    }
    Style-Cell $tTbl.Cell(4, 16) "Term Exam" 8 1 1 (Rgb 255 255 255) $PURP
    Style-Cell $tTbl.Cell(5, 16) "Results & Feedback" 7.8 1 1 (Rgb 255 255 255) $PURP

    $planDocx = Join-Path $outDir "P3_IT_Term_Plan_Term3.docx"
    $planPdf  = Join-Path $outDir "P3_IT_Term_Plan_Term3.pdf"
    $docP.SaveAs2([string]$planDocx, 16)
    $docP.ExportAsFixedFormat([string]$planPdf, 17)
    $docP.Close(0)
    Write-Host "Saved P3_IT_Term_Plan_Term3 (.docx & .pdf)"

    # =========================================================================
    # 3. P3 TERM 3 LESSON PLANS (10 DETAILED 35-MIN LESSONS - CH 8 & CH 9)
    # =========================================================================
    $docL = $word.Documents.Add()
    $secL = $docL.Sections.Item(1)
    $secL.PageSetup.PaperSize = 7 # A4
    $secL.PageSetup.TopMargin = 30; $secL.PageSetup.BottomMargin = 30
    $secL.PageSetup.LeftMargin = 34; $secL.PageSetup.RightMargin = 34
    $secL.PageSetup.HeaderDistance = 14; $secL.PageSetup.FooterDistance = 14
    $secL.PageSetup.DifferentFirstPageHeaderFooter = -1
    $uwL = $secL.PageSetup.PageWidth - $secL.PageSetup.LeftMargin - $secL.PageSetup.RightMargin

    $hdrL = $secL.Headers.Item(1)
    $hTL = $hdrL.Range.Tables.Add($hdrL.Range, 1, 2)
    $hTL.Borders.Enable = 0; $hTL.PreferredWidthType = 3; $hTL.PreferredWidth = $uwL
    $hTL.Columns.Item(1).Width = $uwL * 0.60; $hTL.Columns.Item(2).Width = $uwL * 0.40
    Style-Cell $hTL.Cell(1, 1) "Singapore School Kinderland • Primary 3 IT Lesson Plans (Term 3)" 8.5 1 0 0 $NAVY
    Style-Cell $hTL.Cell(1, 2) "Ch 8 (Algorithm) & Ch 9 (Scratch)" 8.5 1 2 0 $PURP

    $ftrL = $secL.Footers.Item(1)
    $fPL = $ftrL.Range.Paragraphs.Item(1); $fPL.Alignment = 1
    $fPL.Range.Font.Name = "Calibri"; $fPL.Range.Font.Size = 8.5; $fPL.Range.Font.Color = $GRAY
    $rf1 = $fPL.Range; $rf1.Text = "Primary 3 Information Technology • Term 3 Teacher Lesson Plans • Page "; $rf1.Collapse(0)
    $docL.Fields.Add($rf1, 33) | Out-Null

    $pLL = $docL.Content.Paragraphs.Item(1)
    $pLL.Alignment = 1; $pLL.SpaceBefore = 0; $pLL.SpaceAfter = 2
    $shLL = $pLL.Range.InlineShapes.AddPicture($logoPath)
    $shLL.LockAspectRatio = -1; $shLL.Width = 58

    $er = $docL.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $pLT = $docL.Content.Paragraphs.Last
    $pLT.Range.Text = "SINGAPORE SCHOOL KINDERLAND — PRIMARY 3 IT • TERM 3 LESSON PLANS"
    $pLT.Range.Font.Name = "Calibri"; $pLT.Range.Font.Size = 13.5; $pLT.Range.Font.Bold = 1; $pLT.Range.Font.Color = $NAVY
    $pLT.Alignment = 1; $pLT.SpaceBefore = 0; $pLT.SpaceAfter = 2

    $er = $docL.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $pLS = $docL.Content.Paragraphs.Last
    $pLS.Range.Text = "Academic Year 2026 - 2027  •  35-Minute Classroom & Lab Sessions  •  Ch 8 & Ch 9 (TB Pg 111-132 | WB Pg 1-18)"
    $pLS.Range.Font.Name = "Calibri"; $pLS.Range.Font.Size = 9.5; $pLS.Range.Font.Bold = 1; $pLS.Range.Font.Color = $GRAY
    $pLS.Alignment = 1; $pLS.SpaceBefore = 0; $pLS.SpaceAfter = 6

    $lessons = @(
        @{
            hdr = "LESSON 1 (Wk 1 · Day 1): Ch 8 — Algorithms & Constants vs Variables (TB Pg 111-113 | WB Pg 2-3)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will define an Algorithm ('Going to School' 9 steps), explain Constants (fixed) vs Variables (changing), and classify real-life items."
            aid = "Textbook Pg 111-113, Canva 'Going to School' & 'Constants vs Variables' posters, WB Pg 2-3."
            wrm = "Ask students to call out the exact morning steps before reaching school (5 min). Highlight how putting steps out of order (shoes before socks!) breaks the task."
            dev = "Define Algorithm, Constant (2 hands, 4 car wheels, 24 hours), and Variable (weight, age, mobile battery, weather). Walk through all 5 Justify examples & 10 classification items on Pg 113."
            act = "Pair sorting activity (10 min): Solve WB Pg 2 (Going to School ordering & algorithm definition) and Pg 3 (Pg 113 Choose Constants/Variables table)."
            chk = "Quick oral check: 'Is permanent home address a constant or variable? Why can't a variable name be only numbers?' Check WB Pg 2-3."
        },
        @{
            hdr = "LESSON 2 (Wk 1 · Day 2): Ch 8 — Let Statements & Mathematical Algorithms (TB Pg 113-114 | WB Pg 4)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will apply variable naming rules ('Let x = 6', alphabets + digits after letters) and trace Mathematical Algorithms 1-4 (Sum, Double, Half, Triple)."
            aid = "Textbook Pg 113-114, Whiteboard Step Cards, WB Pg 4."
            wrm = "Show labelled jar 'x = 6', 'y = 2' (5 min). Ask what happens inside 'Let s = a + b' if a=10 and b=20."
            dev = "Teach Algorithms 1-4 (Pg 114): 1. Sum (s=a+b=30), 2. Double (d=x*2=16), 3. Half (h=y/2=21), 4. Triple two vars (tp=p*3=12, tq=q*3=6). Emphasize 'Step 1..Let..Print..End'."
            act = "Guided problem solving (10 min): Students trace values and write a new Sum & Double algorithm neatly on WB Pg 4."
            chk = "Verify valid vs invalid variable names (x1 OK, 123 invalid) and check WB Pg 4 answers."
        },
        @{
            hdr = "LESSON 3 (Wk 2 · Days 1-2): Ch 8 — Flowchart Symbols, Rules & Math Examples (TB Pg 115-116 | WB Pg 5)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will draw & identify the 5 Flowchart symbols (Start/Stop oval, Processing rect, Decision diamond, Input/Output parallelogram, Flow lines), list Flowchart rules, and trace Examples 1-3."
            aid = "Textbook Pg 115-116, Canva '5 Flowchart Symbols' & 'Examples 1-3' posters, shape cutouts, WB Pg 5."
            wrm = "Match cutout shapes to jobs on board (5 min): Why do Start & Stop share one oval shape while Print uses a slanted parallelogram?"
            dev = "Teach Pg 115 Rules (one Start & one Stop, flowline arrows, every path leads to Stop) and inspect Examples 1-3 on Pg 116 converting Math Algorithms 1-3 into flowcharts."
            act = "Tracing & Drawing practice (12 min): Label all 5 shapes, match symbols to tasks, and draw a clean 5-box flowchart on WB Pg 5."
            chk = "Oral check: 'Which box stores Let x = 8?' (Processing/Rectangle). 'Which box prints output?' (Input/Output/Parallelogram)."
        },
        @{
            hdr = "LESSON 4 (Wk 3 · Day 1): Ch 9 — Intro to Scratch & Knowing the Scratch Screen (TB Pg 118-120 | WB Pg 9)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will define Program, Programming Language & Scratch, label the 6 Scratch screen areas (Codes, Scripts Area, Stage, Sprite, Sprite Library, Backdrop Library), and add/delete Sprites."
            aid = "Live Scratch 3.0 editor (scratch.mit.edu), TB Pg 118-120, Live Scratch Editor screenshot, WB Pg 9."
            wrm = "Connect Ch 8 & Ch 9 (5 min): 'Algorithms tell step-by-step plans on paper; Scratch turns those steps into interactive animations on screen!'"
            dev = "Walk through TB Pg 119-120: Sprite, Sprite Library categories, adding New Sprite, right-click Delete Sprite, Scripts Area (where scripts connect), Scripts, Stage & Backdrop Library."
            act = "Hands-on Scratch lab (12 min): Add a new Sprite, switch Stage Backdrop, right-click delete a Sprite, then complete WB Pg 9 IDE labeling & Q&A."
            chk = "Quick check: 'How do you delete a Sprite?' (Right-click -> Delete). Inspect WB Pg 9."
        },
        @{
            hdr = "LESSON 5 (Wk 3 · Day 2): Ch 9 — Motion, Sound & Pen Scripts (TB Pg 121-124 | WB Pg 10)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will test Motion (move max 200, turn CW/CCW, point in direction 90/-90/0/180), Sound (pop, drum, rest, note, Piano), and Pen blocks (pen down/up, erase all, stamp, color 0-200, size)."
            aid = "Scratch 3.0 online/desktop with Pen extension added, TB Pg 121-124, WB Pg 10."
            wrm = "Play Simon Says with directions (5 min): 90=Right, -90=Left, 0=Up, 180=Down!"
            dev = "Demonstrate Pg 121-124: Motion limits (up to 200 steps), Sound rests/instruments, and Pen actions (pen down draws, pen up lifts, stamp cannot move unless erased with erase all/Clear, color 0=Red/70=Green/130=Blue)."
            act = "Lab exploration (12 min): Add Pen extension, test dashed line script from TB Pg 124 (pen down -> move 50 -> pen up -> move 50), then solve WB Pg 10."
            chk = "Ask: 'Which color number is Green?' (70) & 'What removes pen marks & stamps?' (erase all / Clear)."
        },
        @{
            hdr = "LESSON 6 (Wk 4 · Days 1-2): Ch 9 — Control Loops & Simple Programs 1-10 (TB Pg 124-131 | WB Pg 11-13)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will differentiate repeat vs forever Control loops, trace Programs 1-6 (Pg 125-128: duplicate vs repeat, Monkey forever, Penguin 0/90), and Programs 7-10 (Wizard, Moon Rover, Ballerina +/- steps, Ocean 3 Sprites)."
            aid = "Scratch 3.0 live editor, TB Pg 124-131, Live Scratch screenshots, WB Pg 11-13."
            wrm = "Compare writing 'move 100, turn 90' 4 times (Prog 3) vs using 'repeat 4' (5 min) — kids see why loops save blocks!"
            dev = "Walk systematically through Programs 1-6 (Pen multicolor square, Monkey forever wobble, Penguin direction steps) and Programs 7-10 (Wizard repeat 4, Moon 200/90 CCW, Ballerina +50/-100/+50=0, Ocean Octopus/Fish/Crab)."
            act = "Lab build (20 min across Wk 4): Run Programs 2, 4, 7, 9, 10 in Scratch; solve WB Pg 11-13 trace tables."
            chk = "Check Ballerina net steps (+50 - 100 + 50 = 0) and identify which Ocean sprite holds Program 10 script (Fish)."
        },
        @{
            hdr = "LESSON 7 (Wk 5 · Days 1-2): Ch 8 Consolidation — Official Exercises Q1-Q3 & Fun Zones (TB Pg 117 | WB Pg 6-8)"
            bg  = $GREEN; bgL = $GRN_L
            obj = "Students will complete all Ch 8 Official Exercises (Pg 117 Q1-Q3: identify boxes, rectify wrong symbols in i-vi, write Algorithm & Flowchart for m=6 triple and q=12, r=5 product) and Ch 8 Trace & Color Fun Zones."
            aid = "Textbook Pg 117, Canva Flowchart Coloring Sheets, pencils & crayons, WB Pg 6-8."
            wrm = "'Spot the Wrong Flowchart Shape!' game (5 min): Hold up 'Print Helo' in an Oval -> class yells 'Wrong! Use Parallelogram!'"
            dev = "Review Pg 117 Q1-Q3 step by step: Highlight that Q2(ii) Let p=8 & Q2(vi) Print K & Q2(iv) Print 'Helo' use the WRONG shapes, while Q2(i), (iii), (v) are already correct!"
            act = "Complete WB Pg 6 (Q1-Q3 written algorithms & flowcharts) and Pg 7-8 Ch 8 Trace & Color Fun Zones with shape labeling."
            chk = "Grade WB Pg 6 Q2 rectifications & check t=18, p=60 answers on Q3; stamp Fun Zones."
        },
        @{
            hdr = "LESSON 8 (Wk 6 · Day 1): Ch 9 Consolidation — Let Us Revise & Official Q1-Q2 Pt 1 (TB Pg 131-132 | WB Pg 14)"
            bg  = $GREEN; bgL = $GRN_L
            obj = "Students will recall all 7 'Let Us Revise' definitions cleanly and solve Ch 9 Exercise Q1 (i-vii Fill in the Blanks) and Q2(i)-(ii) (Ball jump 10x, Twinkle Twinkle blink 12x)."
            aid = "Textbook Pg 131-132, keyword flashcards, Scratch Lab PCs, WB Pg 14."
            wrm = "7-Word Lightning Match (5 min): Program, language, beginners, Sprite, place, Scripts, Backdrop."
            dev = "Model exact wording of TB Pg 132 Q1(i-vii) plus explain vertical jump ('change y by +50 / -50' inside 'repeat 10') and text blinking ('show / wait / hide / wait' inside 'repeat 12')."
            act = "Independent workbook writing (15 min) + test Q2(i) & Q2(ii) live in Scratch; complete WB Pg 14."
            chk = "Inspect spelling of all 7 Q1 blanks and verify repeat loop counts (10 and 12) on WB Pg 14."
        },
        @{
            hdr = "LESSON 9 (Wk 6 · Day 2): Ch 9 Coding Lab — Ex Q2(iii)-(iv), Application & Fun Zones (TB Pg 132 | WB Pg 15-17)"
            bg  = $ORNG; bgL = $GOLD_L
            obj = "Students will write Scratch scripts for Q2(iii) 50x35 Rectangle and Q2(iv) Monkey round & round, design their own Application project, and complete Ch 9 Trace & Color Fun Zones."
            aid = "Textbook Pg 132, Scratch Lab PCs, crayons/colored pencils, WB Pg 15-17."
            wrm = "Why does a rectangle use 'repeat 2' instead of 'repeat 4'? (5 min: Two long sides = 50 + two short sides = 35!)"
            dev = "Guide Q2(iii) ('pen down -> repeat 2 [move 50, turn 90, move 35, turn 90]') and Q2(iv) Monkey circle ('repeat 12 [move 20, turn 30]'). Launch Application project showcase."
            act = "Complete WB Pg 15 (Q2 iii-iv & Own Project Planner) + Pg 16-17 Ch 9 Dot-to-Dot & Trace-and-Color Fun Zones."
            chk = "Stamp Teacher's Check boxes on WB Pg 15-17 and verify 50x35 rectangle steps."
        },
        @{
            hdr = "LESSON 10 (Wk 7 · Days 1-2): Term 3 Full Revision, Grand Review Quiz & Certificate (WB Pg 1-18)"
            bg  = $ORNG; bgL = $GOLD_L
            obj = "Students will revise both Ch 8 (Algorithm/Flowchart) and Ch 9 (Scratch Programming), pass the 10-Mark Grand Quiz, and earn the Term 3 Completion Certificate."
            aid = "Completed 18-Page Workbook, quiz cards, stamps/stickers."
            wrm = "Two-Team Quiz Bowl (8 min): Team Algorithm vs Team Scratch answering rapid shape/block/bug questions."
            dev = "Recap exam essentials: Constant vs Variable, 5 Flowchart boxes & wrong-shape bugs, Let Us Revise blanks, Scratch direction/pen/control blocks & Programs 1-10."
            act = "Individual Assessment (15 min): Students complete WB Pg 18 Grand Review Quiz (10 Marks — 5 Ch 8 + 5 Ch 9) and sign the Term 3 Coder Pledge."
            chk = "Grade 100-Mark Rubric on WB Pg 18 and sign the Official Term 3 Completion Certificate!"
        }
    )

    $lIdx = 0
    foreach ($ls in $lessons) {
        if ($lIdx -in @(3, 6, 8)) {
            $erB = $docL.Content; $erB.Collapse(0); $erB.InsertBreak(7)
        }
        $lIdx++
        $er = $docL.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $lt = $docL.Tables.Add($docL.Content.Paragraphs.Last.Range, 5, 2)
        $lt.Borders.Enable = 1; $lt.Borders.OutsideColor = $ls.bg; $lt.Borders.InsideColor = (Rgb 195 205 215)
        $lt.PreferredWidthType = 3; $lt.PreferredWidth = $uwL
        $lt.TopPadding = 3.6; $lt.BottomPadding = 3.6; $lt.LeftPadding = 6; $lt.RightPadding = 6
        $lt.Columns.Item(1).Width = $uwL * 0.22
        $lt.Columns.Item(2).Width = $uwL * 0.78
        for ($r = 1; $r -le 5; $r++) { $lt.Rows.Item($r).AllowBreakAcrossPages = 0 }

        $lt.Cell(1, 1).Merge($lt.Cell(1, 2))
        Style-Cell $lt.Cell(1, 1) $ls.hdr 10.1 1 0 $ls.bg (Rgb 255 255 255)

        Style-Cell $lt.Cell(2, 1) "Objective & Aids" 9.1 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(2, 2) "Objective: $($ls.obj)`nMaterials: $($ls.aid)" 9.1 0 0 (Rgb 255 255 255) $DARK

        Style-Cell $lt.Cell(3, 1) "Warm-Up & Teaching`n(20 min)" 9.1 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(3, 2) "Warm-Up: $($ls.wrm)`nPresentation: $($ls.dev)" 9.1 0 0 $ROW_A $DARK

        Style-Cell $lt.Cell(4, 1) "Practice & Lab`n(10 min)" 9.1 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(4, 2) $ls.act 9.1 0 0 (Rgb 255 255 255) $DARK

        Style-Cell $lt.Cell(5, 1) "Wrap-Up / Check`n(5 min)" 9.1 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(5, 2) $ls.chk 9.1 0 0 $ROW_A $DARK

        if ($lIdx -notin @(3, 6, 8, 10)) {
            $er2 = $docL.Content; $er2.Collapse(0); $er2.InsertParagraphAfter()
            $sp = $docL.Content.Paragraphs.Last; $sp.SpaceBefore = 2; $sp.SpaceAfter = 3
            $sp.Range.Font.Size = 3; $sp.Range.Text = ""
        }
    }

    $lpDocx = Join-Path $outDir "P3_IT_Term_3_Lesson_Plans.docx"
    $lpPdf  = Join-Path $outDir "P3_IT_Term_3_Lesson_Plans.pdf"
    $docL.SaveAs2([string]$lpDocx, 16)
    $docL.ExportAsFixedFormat([string]$lpPdf, 17)
    $docL.Close(0)
    Write-Host "Saved P3_IT_Term_3_Lesson_Plans (.docx & .pdf)"
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
