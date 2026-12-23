$ErrorActionPreference = "Stop"

$outDir    = "D:\School 26-27\01 - Primary 1\Term 3"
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
    # 1. P1 TERM 3 SYLLABUS (1 PAGE PORTRAIT - ONLY CHAPTER 6 & CHAPTER 7)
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
    Add-ParaS "PRIMARY 1 • INFORMATION TECHNOLOGY (IT) • TERM 3 SYLLABUS" 11.5 1 1 0 3 $GREEN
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

    Style-Cell $tblS.Cell(2, 1) "Chapter 6" 11 1 1 $NAVY_L $NAVY
    Style-Cell $tblS.Cell(2, 2) "Knowing the`nComputer Mouse" 11 1 1 $NAVY_L $DARK
    Style-Cell $tblS.Cell(2, 3) ("• Introduction: Real Mouse vs Computer Mouse, CPU Connection & Mouse-Pad`n" +
                                  "• Mouse-Pointer: Arrow symbol moving on monitor screen`n" +
                                  "• Parts of a Mouse: Left Button, Right Button, Scroll Wheel & Connecting Wire`n" +
                                  "• Wireless Mouse: Mouse connected without a wire`n" +
                                  "• Holding a Mouse (Right-handed & Left-handed friendly + button interchange)`n" +
                                  "• Mouse Actions: Left Click, Right Click & Double Click + Ch 6 Exercises") 10 0 0 (Rgb 255 255 255) $DARK
    Style-Cell $tblS.Cell(2, 4) "Pages`n45 - 52" 10.5 1 1 (Rgb 255 255 255) $NAVY

    Style-Cell $tblS.Cell(3, 1) "Chapter 7" 11 1 1 $PURP_L $PURP
    Style-Cell $tblS.Cell(3, 2) "Knowing the`nKeyboard" 11 1 1 $PURP_L $DARK
    Style-Cell $tblS.Cell(3, 3) ("• Introduction to Keyboard & 6 Keyboard Sections / Indicator Lights`n" +
                                  "• Character (Typing) Keys: Alphabets, Numbers, Symbols, Enter, Backspace, Tab & Space`n" +
                                  "• Control Keys: Ctrl, Alt, Windows Logo Key & Esc`n" +
                                  "• Function Keys: F1 to F12 (Top of keyboard for special functions)`n" +
                                  "• Numeric Keypad: Calculator-style number block on right side`n" +
                                  "• Navigation Keys: Arrow keys, Home, End, Page Up, Page Down, Delete & Insert`n" +
                                  "• Practical Activity: Delete Key vs Backspace Key + Ch 7 Exercises") 10 0 0 (Rgb 255 255 255) $DARK
    Style-Cell $tblS.Cell(3, 4) "Pages`n53 - 58" 10.5 1 1 (Rgb 255 255 255) $PURP

    Add-ParaS "" 6 0 0 8 4 $DARK
    $er = $docS.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $boxS = $docS.Tables.Add($docS.Content.Paragraphs.Last.Range, 1, 1)
    $boxS.Borders.Enable = 1; $boxS.Borders.OutsideColor = $GOLD_B
    $boxS.PreferredWidthType = 3; $boxS.PreferredWidth = $uwS
    $boxS.TopPadding = 8; $boxS.BottomPadding = 8; $boxS.LeftPadding = 10; $boxS.RightPadding = 10
    Style-Cell $boxS.Cell(1, 1) ("TERM 3 ASSESSMENT & RESOURCE SUMMARY (PRIMARY 1 IT):`n" +
                                   "• Prescribed Textbook Scope: ONLY Chapter 6 (Pg 45-52) and Chapter 7 (Pg 53-58).`n" +
                                   "• Accompanying Study Workbook: 18-Page Activity Workbook (Ch 6 & Ch 7 Lessons, Textbook Exercises, Trace & Color Fun Zones, and Grand Review).`n" +
                                   "• Term Assessment Focus: Identifying mouse parts & actions, recognizing keyboard key types, Delete vs Backspace difference, diagram labeling, and hands-on lab practice.") 10 0 0 $GOLD_L $DARK

    $sylDocx = Join-Path $outDir "P1_IT_Term_3_Syllabus.docx"
    $sylPdf  = Join-Path $outDir "P1_IT_Term_3_Syllabus.pdf"
    $docS.SaveAs2([string]$sylDocx, 16)
    $docS.ExportAsFixedFormat([string]$sylPdf, 17)
    $docS.Close(0)
    Write-Host "Saved P1_IT_Term_3_Syllabus (.docx & .pdf)"

    # =========================================================================
    # 2. P1 TERM 3 TERM PLAN (1 PAGE LANDSCAPE - EXACT SCHOOL FORMAT)
    # =========================================================================
    $docP = $word.Documents.Add()
    $secP = $docP.Sections.Item(1)
    $secP.PageSetup.PaperSize = 7 # A4
    $secP.PageSetup.Orientation = 1 # Landscape (841.9 x 595.3)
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
    $pH2.Range.Text = "Primary 1 · IT · Term Plan · Term 3"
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
        @("Ch 6: Computer Mouse & Pointer (Pg 45-46)", $GRN_L, (Rgb 27 94 32)),
        @("Ch 6: Parts & Mouse Actions (Pg 47-50)", $GRN_L, (Rgb 27 94 32)),
        @("Ch 7: Keyboard & Character Keys (Pg 53-54)", (Rgb 252 229 205), (Rgb 160 64 0)),
        @("Ch 7: Keys & Delete vs Bksp (Pg 55-58)", (Rgb 252 229 205), (Rgb 160 64 0)),
        @("Ch 6 Review, Exercise & Fun Zone", $NAVY_L, $NAVY),
        @("Ch 7 Review, Exercise & Fun Zone", $NAVY_L, $NAVY),
        @("Term Review", $PURP_L, $PURP)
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
        Style-Cell $tTbl.Cell(1, $c1) $wkTopics[$w][0] 8.2 1 1 $wkTopics[$w][1] $wkTopics[$w][2]
    }

    Style-Cell $tTbl.Cell(4, 1) "Day 1" 8.5 1 1 $GRN_L $GREEN
    Style-Cell $tTbl.Cell(5, 1) "Day 2" 8.5 1 1 $GRN_L $GREEN

    $day1Objs = @(
        "St will identify a Computer Mouse as a pointing device connected to the CPU, compare it with a Real Mouse, and place it on a Mouse-Pad.",
        "St will identify the 4 parts of a mouse (Left Button, Right Button, Scroll Wheel, Connecting Wire) and recognize a Wireless Mouse.",
        "St will explore the Keyboard layout (6 sections + Indicator lights) and identify Character/Typing Keys (Alphabets, Numbers, Symbols, Enter, Bksp, Tab).",
        "St will identify Navigation Keys (Arrows, Home, End, PgUp, PgDn, Delete, Insert) and demonstrate Delete vs Backspace keys in the lab.",
        "St will complete Ch 6 Workbook Review (Real vs Computer mouse, mouse parts, mouse actions) and Ch 6 Official Textbook Exercises.",
        "St will complete Ch 7 Workbook Review (Character, Control, Function, Numeric & Navigation keys) and Delete vs Backspace tasks.",
        "St will revise all Ch 6 & Ch 7 concepts through classroom Q&A, hands-on mouse/keyboard identification, and diagram checks."
    )
    $day1Cont = @(
        "TB Pg 45-46`nMouse, Pad & Pointer",
        "TB Pg 47`nParts & Wireless Mouse",
        "TB Pg 53-54`nKeyboard & Typing Keys",
        "TB Pg 55-56`nNav Keys & Lab Activity",
        "WB Pg 2-6`nCh 6 Review & Ex Pt 1",
        "WB Pg 10-14`nCh 7 Review & Ex Pt 1",
        "WB Pg 1-17`nFull Term 3 Revision"
    )
    $day2Objs = @(
        "St will identify the Mouse-Pointer (small arrow on monitor) and practice moving the mouse on a mouse-pad to point at objects on screen.",
        "St will demonstrate how right-handed & left-handed users hold a mouse and perform Left Click, Right Click, and Double Click + solve Pg 51-52 Ex.",
        "St will identify Control Keys (Ctrl, Alt, Win, Esc), Function Keys (F1-F12), and Numeric Keypad (0-9 calculator block) on the keyboard.",
        "St will classify keys (Character, Control, Function, Navigation, Numeric) and label the 6 keyboard sections in Ch 7 Exercises (Pg 57-58).",
        "St will complete Ch 6 Q4-Q5 (Naseem's mistakes & Real vs Computer mouse) and enjoy Ch 6 Trace & Color Fun Zone pages.",
        "St will label the Ch 7 Keyboard Diagram (Q3) and complete Ch 7 Trace & Color Keyboard Fun Zone pages.",
        "St will complete the Term 3 Grand Review Quick Quiz (10 Marks) and earn the Junior IT Certificate."
    )
    $day2Cont = @(
        "TB Pg 46`nUsing Mouse Pointer",
        "TB Pg 48-52`nActions + Ch 6 Ex",
        "TB Pg 55`nCtrl, Func & Num Keypad",
        "TB Pg 57-58`nCh 7 Exercises Q1-Q3",
        "WB Pg 7-9`nNaseem Ex & Fun Zone",
        "WB Pg 15-17`nDiagram Ex & Fun Zone",
        "WB Pg 18`nGrand Review & Cert."
    )

    for ($w = 0; $w -lt 7; $w++) {
        $c1 = 2 + ($w * 2); $c2 = $c1 + 1
        Style-Cell $tTbl.Cell(4, $c1) $day1Objs[$w] 7.5 0 0 (Rgb 255 255 255)
        Style-Cell $tTbl.Cell(4, $c2) $day1Cont[$w] 7.5 0 0 (Rgb 250 250 250)
        Style-Cell $tTbl.Cell(5, $c1) $day2Objs[$w] 7.5 0 0 (Rgb 255 255 255)
        Style-Cell $tTbl.Cell(5, $c2) $day2Cont[$w] 7.5 0 0 (Rgb 250 250 250)
    }
    Style-Cell $tTbl.Cell(4, 16) "Term Exam" 8 1 1 (Rgb 255 255 255) $PURP
    Style-Cell $tTbl.Cell(5, 16) "Results & Feedback" 7.8 1 1 (Rgb 255 255 255) $PURP

    $planDocx = Join-Path $outDir "P1_IT_Term_Plan_Term3.docx"
    $planPdf  = Join-Path $outDir "P1_IT_Term_Plan_Term3.pdf"
    $docP.SaveAs2([string]$planDocx, 16)
    $docP.ExportAsFixedFormat([string]$planPdf, 17)
    $docP.Close(0)
    Write-Host "Saved P1_IT_Term_Plan_Term3 (.docx & .pdf)"

    # =========================================================================
    # 3. P1 TERM 3 LESSON PLANS (DETAILED TEACHER LESSON PLANS - WEEKS 1 TO 7)
    # =========================================================================
    $docL = $word.Documents.Add()
    $secL = $docL.Sections.Item(1)
    $secL.PageSetup.PaperSize = 7 # A4
    $secL.PageSetup.TopMargin = 30; $secL.PageSetup.BottomMargin = 30
    $secL.PageSetup.LeftMargin = 34; $secL.PageSetup.RightMargin = 34
    $secL.PageSetup.HeaderDistance = 14; $secL.PageSetup.FooterDistance = 14
    $secL.PageSetup.DifferentFirstPageHeaderFooter = -1
    $uwL = $secL.PageSetup.PageWidth - $secL.PageSetup.LeftMargin - $secL.PageSetup.RightMargin

    # Running Header/Footer
    $hdrL = $secL.Headers.Item(1)
    $hTL = $hdrL.Range.Tables.Add($hdrL.Range, 1, 2)
    $hTL.Borders.Enable = 0; $hTL.PreferredWidthType = 3; $hTL.PreferredWidth = $uwL
    $hTL.Columns.Item(1).Width = $uwL * 0.60; $hTL.Columns.Item(2).Width = $uwL * 0.40
    Style-Cell $hTL.Cell(1, 1) "Singapore School Kinderland • Primary 1 IT Lesson Plans (Term 3)" 8.5 1 0 0 $NAVY
    Style-Cell $hTL.Cell(1, 2) "Chapter 6 (Mouse) & Chapter 7 (Keyboard)" 8.5 1 2 0 $PURP

    $ftrL = $secL.Footers.Item(1)
    $fPL = $ftrL.Range.Paragraphs.Item(1); $fPL.Alignment = 1
    $fPL.Range.Font.Name = "Calibri"; $fPL.Range.Font.Size = 8.5; $fPL.Range.Font.Color = $GRAY
    $rf1 = $fPL.Range; $rf1.Text = "Primary 1 Information Technology • Term 3 Teacher Lesson Plans • Page "; $rf1.Collapse(0)
    $docL.Fields.Add($rf1, 33) | Out-Null

    # Cover Header on Page 1
    $pLL = $docL.Content.Paragraphs.Item(1)
    $pLL.Alignment = 1; $pLL.SpaceBefore = 0; $pLL.SpaceAfter = 2
    $shLL = $pLL.Range.InlineShapes.AddPicture($logoPath)
    $shLL.LockAspectRatio = -1; $shLL.Width = 58

    $er = $docL.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $pLT = $docL.Content.Paragraphs.Last
    $pLT.Range.Text = "SINGAPORE SCHOOL KINDERLAND — PRIMARY 1 IT • TERM 3 LESSON PLANS"
    $pLT.Range.Font.Name = "Calibri"; $pLT.Range.Font.Size = 13.5; $pLT.Range.Font.Bold = 1; $pLT.Range.Font.Color = $NAVY
    $pLT.Alignment = 1; $pLT.SpaceBefore = 0; $pLT.SpaceAfter = 2

    $er = $docL.Content; $er.Collapse(0); $er.InsertParagraphAfter()
    $pLS = $docL.Content.Paragraphs.Last
    $pLS.Range.Text = "Academic Year 2026 - 2027  •  35-Minute Classroom & Lab Sessions  •  Chapters 6 & 7 (TB Pg 45-58 | WB Pg 1-18)"
    $pLS.Range.Font.Name = "Calibri"; $pLS.Range.Font.Size = 9.5; $pLS.Range.Font.Bold = 1; $pLS.Range.Font.Color = $GRAY
    $pLS.Alignment = 1; $pLS.SpaceBefore = 0; $pLS.SpaceAfter = 6

    $lessons = @(
        @{
            hdr = "LESSON 1 (Week 1 · Day 1): Introduction to the Computer Mouse & Mouse-Pad (TB Pg 45 | WB Pg 2)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will define a computer mouse as a pointing device connected to the CPU, distinguish it from a real mouse, and understand why a mouse is kept on a mouse-pad."
            aid = "Real computer mouse, toy/picture of a real mouse, smooth mouse-pad, desktop monitor & CPU, Workbook Pg 2."
            wrm = "Hold up a real mouse picture and a computer mouse (5 min). Ask: 'Can a computer mouse eat cheese or run?' Discuss why it was named 'mouse' (shape + wire tail)."
            dev = "1. Show how the computer mouse connects to the CPU. 2. Place it on a mouse-pad and show why a flat pad helps smooth movement. 3. Contrast living animal vs machine."
            act = "Hands-on desk practice placing mouse on pad (10 min); complete WB Pg 2 Activity 1 (Fill Blanks) & Activity 2 (Real vs Computer Mouse table)."
            chk = "Oral check: 'Where do we keep a computer mouse?' & check WB Pg 2 Activity 3 sentences."
        },
        @{
            hdr = "LESSON 2 (Week 1 · Day 2): Mouse-Pointer & Using the Mouse on Screen (TB Pg 46 | WB Pg 3)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will recognize the mouse-pointer (small white arrow) on the monitor and move the mouse smoothly to point at objects on screen."
            aid = "Projector / Lab computers with Paint or Desktop icons, mouse-pads, Workbook Pg 3."
            wrm = "Point to the tiny arrow on the projector monitor (5 min). Ask students to spot where it moves as teacher slides the mouse."
            dev = "Explain: 'The small arrow on the monitor is called the Mouse-Pointer. When you move the mouse on the mouse-pad, the pointer moves in the same direction.'"
            act = "Lab/Projector Game (10 min): Students take turns moving the mouse to point at colored blocks/shapes on screen; solve WB Pg 3."
            chk = "Quick check: What shape is the mouse-pointer? (Arrow). Verify WB Pg 3 matching & short answers."
        },
        @{
            hdr = "LESSON 3 (Week 2 · Day 1): Parts of a Computer Mouse & Wireless Mouse (TB Pg 47 | WB Pg 4)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will identify the 4 parts of a mouse (Left Button, Right Button, Scroll Wheel, Connecting Wire) and distinguish a Wireless Mouse from a wired mouse."
            aid = "Wired USB mouse, Wireless optical mouse, labeled diagram chart, Workbook Pg 4."
            wrm = "Finger-tap warm-up (5 min): Raise left index finger (Left Button), middle finger (Right Button), roll finger like a wheel (Scroll Wheel)."
            dev = "Display wired & wireless mice side-by-side. Teach: Left Button (left side), Right Button (right side), Scroll Wheel (small wheel in between), Connecting Wire vs Wireless (no wire)."
            act = "Students trace & touch each part on lab mice (10 min), then complete WB Pg 4 Labeling & Part-to-Job Matching activities."
            chk = "Hold up Wireless Mouse: 'Why has it no tail/wire?' Check WB Pg 4 short answers."
        },
        @{
            hdr = "LESSON 4 (Week 2 · Day 2): Holding a Mouse & Mouse Actions (TB Pg 48-52 | WB Pg 5-6)"
            bg  = $NAVY; bgL = $NAVY_L
            obj = "Students will demonstrate proper mouse grip (friendly to right- and left-handed users) and perform Left Click, Right Click, and Double Click."
            aid = "Lab PCs with 'This PC' / Computer icon on desktop, sticker dots on left/right buttons, WB Pg 5-6."
            wrm = "Story intro (5 min): Fatima (right-handed) & Azeen (left-handed) — show how mouse settings can swap buttons so everyone is comfortable."
            dev = "Model 3 actions on screen: Left Click (1x press -> selects & darkens icon), Right Click (1x press -> opens options list/menu), Double Click (2x rapid left press -> opens program/window)."
            act = "Students select, right-click, and double-click the Computer icon in lab (10 min). Complete WB Pg 5 & Pg 6 (Ch 6 Ex Pt 1)."
            chk = "Ask: 'Which click opens a menu list? Which click opens a program?' Review TB Pg 51-52 Q1-Q3."
        },
        @{
            hdr = "LESSON 5 (Week 3 · Day 1): Knowing the Keyboard & Character Keys (TB Pg 53-54 | WB Pg 10-11)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will identify the 6 main keyboard sections (Character, Control, Function, Navigation, Numeric Keypad, Indicator Lights) and use Character/Typing keys."
            aid = "Color-coded Keyboard chart (TB Pg 54), classroom/lab keyboards, letter flash cards, WB Pg 10-11."
            wrm = "Compare writing with a pencil vs typing on a keyboard (5 min). Spot Alphabet keys (A-Z) and Number keys (0-9) on real keyboards."
            dev = "Introduce the 6 color-coded zones on TB Pg 54. Focus on Character (Typing) Keys: Alphabets, Numbers, Symbols (@, &), Enter (next line), Backspace (erase left), Tab, and Spacebar (space)."
            act = "Guided typing mini-challenge (10 min): Type own first name + age using Alphabet, Number, Spacebar & Enter; complete WB Pg 10 & Pg 11."
            chk = "Quick quiz: 'What is another name for Character keys?' (Typing keys)."
        },
        @{
            hdr = "LESSON 6 (Week 3 · Day 2): Control Keys, Function Keys & Numeric Keypad (TB Pg 55 | WB Pg 12)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will locate and state the purpose of Control Keys (Ctrl, Alt, Win, Esc), Function Keys (F1-F12), and the Numeric Keypad."
            aid = "Real keyboards, large cut-out key cards (Ctrl, F1, F10, Num Lock block), calculator prop, WB Pg 12."
            wrm = "Calculator Hunt (5 min): Ask students to point to the part of the keyboard that looks just like a pocket calculator (right side!)."
            dev = "1. Control Keys (Ctrl, Alt, Windows key, Esc) — work alone or with other keys. 2. Function Keys (F1-F12 on top row) — special functions. 3. Numeric Keypad (right side) — faster number typing."
            act = "Keyboard Scavenger Hunt (10 min): Teacher calls 'F5!', 'Esc!', 'Numeric 7!', 'Windows key!' — kids point fast; complete WB Pg 12."
            chk = "Where are Function keys found? (Top). Where is the Numeric Keypad? (Right side)."
        },
        @{
            hdr = "LESSON 7 (Week 4 · Day 1): Navigation Keys & Lab: Delete vs Backspace (TB Pg 55-56 | WB Pg 13)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will identify Navigation Keys (Arrows, Home, End, PgUp, PgDn, Delete, Insert) and demonstrate the practical difference between Delete and Backspace."
            aid = "Projector + Notepad/WordPad in lab with sample sentence 'COM|PUTER', WB Pg 13."
            wrm = "Show blinking cursor '|' between 'COM' and 'PUTER' on board (5 min). Ask: 'Which key erases M? Which key erases P?'"
            dev = "Teach Navigation Keys (moving around & editing). Demonstrate TB Pg 56 Table: Backspace deletes LEFT of cursor (cursor moves left); Delete deletes RIGHT of cursor (cursor stays still)."
            act = "Mandatory Practical Lab (10 min, TB Pg 56): Type 'APPLE TREE', place cursor in middle, test Backspace vs Delete; solve WB Pg 13."
            chk = "Check WB Pg 13 table & sentence activity: 'Which key erases to the right of cursor?'"
        },
        @{
            hdr = "LESSON 8 (Week 4 · Day 2): Chapter 7 Official Textbook Exercises (TB Pg 57-58 | WB Pg 14-15)"
            bg  = $PURP; bgL = $PURP_L
            obj = "Students will classify 10 keys by type (TB Pg 58 Q2) and label the 6 keyboard parts on an unlabeled keyboard diagram (TB Pg 58 Q3)."
            aid = "Textbook Pg 57-58, unlabeled keyboard poster, colored crayons/pencils, WB Pg 14-15."
            wrm = "Rapid-fire Key Classification game (5 min): Call '8', '<Enter>', '<Ctrl>', 'F10', '<Home>', '<Delete>' -> class shouts key category!"
            dev = "Walk through TB Pg 57 Fill-in-the-Blanks and Pg 58 Q2 together, then guide students through reading the 6 callout boxes on Pg 58 Q3 diagram."
            act = "Independent/pair work (15 min): Complete WB Pg 14 (Q1 & Q2) and Pg 15 (Q3 Keyboard Diagram Labeling)."
            chk = "Peer/teacher check of all 10 Q2 answers and all 6 Q3 diagram boxes."
        },
        @{
            hdr = "LESSON 9 (Weeks 5 & 6): Workbook Consolidation, Naseem's Mistakes & Trace-and-Color Fun Zones (WB Pg 7-9, 16-17)"
            bg  = $GREEN; bgL = $GRN_L
            obj = "Students will debug Naseem's mixed-up mouse labels (TB Pg 52 Q4), compare Real vs Computer mouse (Q5), and reinforce parts via Connect-the-Dots & Trace-and-Color pages."
            aid = "Workbook Pg 7-9 & Pg 16-17, pencils, crayons/colored pencils."
            wrm = "Play 'Help Naseem!' (5 min): Project wrong mouse labels on board and let kids catch every mistake with giggles."
            dev = "Guide Pg 7 Q4 & Q5 writing neatly on full lines. Then explain color rules on Fun Zone pages (Left Button Red, Right Button Blue, Scroll Wheel Yellow, Section colors on keyboard)."
            act = "Creative Trace-and-Color Workshop (20 min): Wk 5 completes Ch 6 Fun Zones (Pg 8-9); Wk 6 completes Ch 7 Fun Zones (Pg 16-17) with part labeling."
            chk = "Teacher stamps/ticks 'Teacher's Check' box on Fun Zone pages and checks part names."
        },
        @{
            hdr = "LESSON 10 (Week 7 · Days 1-2): Term 3 Full Revision, Grand Review Quiz & Junior IT Certificate (WB Pg 1-18)"
            bg  = $GREEN; bgL = $GRN_L
            obj = "Students will revise all Chapter 6 & Chapter 7 concepts and complete the 10-Mark Grand Review Quick Quiz to earn their Term 3 Completion Certificate."
            aid = "Complete 18-Page Workbook, physical Mouse & Keyboard for viva/oral spot-check, stickers."
            wrm = "Team Showdown Quiz (8 min): Mouse Team vs Keyboard Team answering True/False & Picture prompts."
            dev = "Quick recap of high-weight exam points: 4 mouse parts, 3 clicks, Real vs Computer mouse, 5 keyboard key groups, Delete vs Backspace."
            act = "Individual Assessment (15 min): Students complete WB Pg 18 Grand Review Quiz (10 Marks) and sign the Junior Digital Hero Pledge."
            chk = "Grade WB Pg 18 Rubric (100 Marks total) & sign the Official Term 3 Completion Certificate!"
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
        $lt.TopPadding = 3.8; $lt.BottomPadding = 3.8; $lt.LeftPadding = 6; $lt.RightPadding = 6
        $lt.Columns.Item(1).Width = $uwL * 0.22
        $lt.Columns.Item(2).Width = $uwL * 0.78
        for ($r = 1; $r -le 5; $r++) { $lt.Rows.Item($r).AllowBreakAcrossPages = 0 }

        $lt.Cell(1, 1).Merge($lt.Cell(1, 2))
        Style-Cell $lt.Cell(1, 1) $ls.hdr 10.2 1 0 $ls.bg (Rgb 255 255 255)

        Style-Cell $lt.Cell(2, 1) "Objective & Aids" 9.3 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(2, 2) "Objective: $($ls.obj)`nMaterials: $($ls.aid)" 9.3 0 0 (Rgb 255 255 255) $DARK

        Style-Cell $lt.Cell(3, 1) "Warm-Up & Teaching`n(20 min)" 9.3 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(3, 2) "Warm-Up: $($ls.wrm)`nPresentation: $($ls.dev)" 9.3 0 0 $ROW_A $DARK

        Style-Cell $lt.Cell(4, 1) "Practice & Lab`n(10 min)" 9.3 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(4, 2) $ls.act 9.3 0 0 (Rgb 255 255 255) $DARK

        Style-Cell $lt.Cell(5, 1) "Wrap-Up / Check`n(5 min)" 9.3 1 0 $ls.bgL $DARK
        Style-Cell $lt.Cell(5, 2) $ls.chk 9.3 0 0 $ROW_A $DARK

        if ($lIdx -notin @(3, 6, 8, 10)) {
            $er2 = $docL.Content; $er2.Collapse(0); $er2.InsertParagraphAfter()
            $sp = $docL.Content.Paragraphs.Last; $sp.SpaceBefore = 2; $sp.SpaceAfter = 3
            $sp.Range.Font.Size = 3; $sp.Range.Text = ""
        }
    }

    $lpDocx = Join-Path $outDir "P1_IT_Term_3_Lesson_Plans.docx"
    $lpPdf  = Join-Path $outDir "P1_IT_Term_3_Lesson_Plans.pdf"
    $docL.SaveAs2([string]$lpDocx, 16)
    $docL.ExportAsFixedFormat([string]$lpPdf, 17)
    $docL.Close(0)
    Write-Host "Saved P1_IT_Term_3_Lesson_Plans (.docx & .pdf)"
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
