$ErrorActionPreference = "Stop"

$outDir    = "D:\School 26-27\01 - Primary 1\Term 3"
$assetsDir = Join-Path $outDir "assets"

$imgLogo        = Join-Path $assetsDir "logo.png"
$imgCh6Real     = Join-Path $assetsDir "ch6_real_vs_computer_mouse.png"
$imgCh6Ptr      = Join-Path $assetsDir "ch6_mouse_pointer_screen.png"
$imgCh6Parts    = Join-Path $assetsDir "ch6_mouse_parts_labeled.png"
$imgCh6Actions  = Join-Path $assetsDir "ch6_mouse_actions_kids.png"
$icoPad         = Join-Path $assetsDir "icon_mousepad.png"
$icoWired       = Join-Path $assetsDir "icon_wired_mouse.png"
$icoScroll      = Join-Path $assetsDir "icon_scroll_wheel.png"
$icoPtr         = Join-Path $assetsDir "icon_pointer.png"
$icoWireless    = Join-Path $assetsDir "icon_wireless_mouse.png"
$imgNaseem      = Join-Path $assetsDir "ch6_naseem_wrong_labels.png"
$imgCh7Full     = Join-Path $assetsDir "ch7_keyboard_sections_color.png"
$imgCh7Char     = Join-Path $assetsDir "ch7_character_keys.png"
$imgCh7CFN      = Join-Path $assetsDir "ch7_control_func_num.png"
$imgCh7NavDel   = Join-Path $assetsDir "ch7_nav_delete_backspace.png"
$imgCh7BlankKB  = Join-Path $assetsDir "ch7_ex_q3_blank_keyboard.png"

$funCh6Mouse    = Join-Path $assetsDir "fun_p1_ch6_p1_mouse_dots.png"
$funCh6Grid     = Join-Path $assetsDir "fun_p1_ch6_p2_mouse_grid.png"
$funCh7KB       = Join-Path $assetsDir "fun_p1_ch7_p1_keyboard_dots.png"
$funCh7Grid     = Join-Path $assetsDir "fun_p1_ch7_p2_keys_grid.png"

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
$RED_H  = Rgb 148 49 38
$RED_L  = Rgb 253 237 236
$DARK   = Rgb 30 40 48
$GRAY   = Rgb 85 95 105
$ROW_A  = Rgb 248 250 252
$RED_K  = Rgb 169 50 38

function Build-Workbook($isKey) {
    $doc = $word.Documents.Add()
    $sec = $doc.Sections.Item(1)
    $sec.PageSetup.PaperSize = 7 # A4
    $sec.PageSetup.TopMargin = 30
    $sec.PageSetup.BottomMargin = 30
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
    $hTbl.Cell(1, 1).Range.Text = "Singapore School Kinderland · Primary 1 IT (Term 3)"
    $hTbl.Cell(1, 2).Range.Text = if ($isKey) { "TEACHER ANSWER KEY (Ch 6 & Ch 7)" } else { "Comprehensive Study Workbook (Ch 6 & Ch 7)" }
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
    $rF.Text = "Primary 1 • Information Technology & Computer Science • Page "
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
        $t.TopPadding = 5; $t.BottomPadding = 5; $t.LeftPadding = 8; $t.RightPadding = 8
        $c = $t.Cell(1, 1)
        $c.Shading.BackgroundPatternColor = $bg
        $c.Range.Text = [string]$title
        $c.Range.Font.Name = "Calibri"; $c.Range.Font.Size = 11.5; $c.Range.Font.Bold = 1
        $c.Range.Font.Color = (Rgb 255 255 255)
        $c.Range.ParagraphFormat.SpaceBefore = 0; $c.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:Concept($text, $bg, $borderCol) {
        $er = $doc.Content; $er.Collapse(0); $er.InsertParagraphAfter()
        $t = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 1, 1)
        $t.Borders.Enable = 1; $t.Borders.OutsideColor = $borderCol
        $t.PreferredWidthType = 3; $t.PreferredWidth = $uw
        $t.TopPadding = 5; $t.BottomPadding = 5; $t.LeftPadding = 8; $t.RightPadding = 8
        $c = $t.Cell(1, 1)
        $c.Shading.BackgroundPatternColor = $bg
        $c.Range.Text = [string]$text
        $c.Range.Font.Name = "Calibri"; $c.Range.Font.Size = 10.3; $c.Range.Font.Color = $DARK
        $c.Range.ParagraphFormat.SpaceBefore = 0; $c.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:Img($path, $widthPt = 280) {
        $p = P "" 6 0 0 1 3 3
        $sh = $p.Range.InlineShapes.AddPicture($path)
        $sh.LockAspectRatio = -1
        $sh.Width = $widthPt
    }

    function script:Tbl($rows, $cols, $widths, $borderCol, $padV = 4.5) {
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

    function script:CellTxt($cell, $txt, $sz = 10.2, $b = 0, $align = 0, $bg = 0, $col = $DARK) {
        $cell.VerticalAlignment = 1
        if ($bg -ne 0) { $cell.Shading.BackgroundPatternColor = $bg }
        $cell.Range.Text = [string]$txt
        $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = [float]$sz; $cell.Range.Font.Bold = $b
        $cell.Range.Font.Color = $col
        $cell.Range.ParagraphFormat.Alignment = $align
        $cell.Range.ParagraphFormat.SpaceBefore = 0; $cell.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:ImgConceptSplit($imgPath, $imgW, $rightTitle, $rightBullets, $bg, $borderCol) {
        $t = Tbl 1 2 @(0.42, 0.58) $borderCol 5
        $c1 = $t.Cell(1, 1); $c1.VerticalAlignment = 1; $c1.Shading.BackgroundPatternColor = (Rgb 255 255 255)
        $c1.Range.ParagraphFormat.Alignment = 1
        $sh = $c1.Range.InlineShapes.AddPicture($imgPath)
        $sh.LockAspectRatio = -1; $sh.Width = $imgW
        $c2 = $t.Cell(1, 2); $c2.VerticalAlignment = 1; $c2.Shading.BackgroundPatternColor = $bg
        $c2.Range.Text = "$rightTitle`n$rightBullets"
        $c2.Range.Font.Name = "Calibri"; $c2.Range.Font.Size = 10.2; $c2.Range.Font.Color = $DARK
        $c2.Range.ParagraphFormat.SpaceBefore = 1; $c2.Range.ParagraphFormat.SpaceAfter = 2.5
    }

    function script:AnsBlock($items, $borderCol, $padV = 4.5) {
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
                $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = 10; $cell.Range.Font.Bold = 1; $cell.Range.Font.Color = $RED_K
                $cell.Range.ParagraphFormat.SpaceBefore = 2; $cell.Range.ParagraphFormat.SpaceAfter = 3.5
            } else {
                $lineStr = ""
                for ($l = 1; $l -le $lines; $l++) {
                    $lineStr += "`nLine ${l}: $lineBar"
                }
                $cell.Range.Text = "$q$lineStr"
                $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = 10.5; $cell.Range.Font.Bold = 0; $cell.Range.Font.Color = $DARK
                $cell.Range.ParagraphFormat.SpaceBefore = 2.5; $cell.Range.ParagraphFormat.SpaceAfter = 3.5
                $cell.Range.Paragraphs.Item(1).Range.Font.Bold = 1
                $cell.Range.Paragraphs.Item(1).SpaceBefore = 1
                $cell.Range.Paragraphs.Item(1).SpaceAfter = 3.5
            }
        }
    }

    function script:TeacherCheck() {
        $t = Tbl 1 2 @(0.56, 0.44) (Rgb 190 200 210) 4.5
        CellTxt $t.Cell(1, 1) "Teacher's Check:   [  ] Completed    [  ] Good Effort    [  ] Excellent" 9.5 1 0 (Rgb 245 247 250) $GRAY
        CellTxt $t.Cell(1, 2) "Teacher's Sign: __________________   Date: _________" 9.5 1 2 (Rgb 245 247 250) $GRAY
    }

    function script:PageBreak() {
        $er = $doc.Content; $er.Collapse(0); $er.InsertBreak(7)
    }

    # =========================================================================
    # PAGE 1: COVER PAGE & TERM 3 CURRICULUM ROADMAP (ONLY 2 CHAPTERS)
    # =========================================================================
    $pLogo = $doc.Content.Paragraphs.Item(1)
    $pLogo.Alignment = 1; $pLogo.SpaceBefore = 0; $pLogo.SpaceAfter = 4
    $shL = $pLogo.Range.InlineShapes.AddPicture($imgLogo)
    $shL.LockAspectRatio = -1; $shL.Width = 74

    P "SINGAPORE SCHOOL KINDERLAND" 17.5 1 0 1 0 2 $NAVY | Out-Null
    P "PRIMARY SECTION • INFORMATION TECHNOLOGY (IT) DEPARTMENT" 10 1 0 1 0 4 $GRAY | Out-Null
    $titleBanner = if ($isKey) { "PRIMARY 1 • TERM 3 IT WORKBOOK (18 PAGES) — TEACHER ANSWER KEY" } else { "PRIMARY 1 • TERM 3 IT ACTIVITY WORKBOOK & PRACTICE BOOKLET" }
    $bannerCol = if ($isKey) { $RED_K } else { $NAVY }
    Banner $titleBanner $bannerCol
    P "Mouse Skills • Keyboard Keys • Official Textbook Exercises • Trace & Color Fun Zone" 9.8 0 1 1 3 5 $GRAY | Out-Null

    $sp = Tbl 6 2 @(0.30, 0.70) $NAVY 5.5
    CellTxt $sp.Cell(1, 1) "STUDENT INFORMATION PASSPORT" 10.5 1 1 $NAVY (Rgb 255 255 255)
    $sp.Cell(1, 1).Merge($sp.Cell(1, 2))
    $spRows = @(
        @("Student's Full Name:", "__________________________________________________________"),
        @("Grade & Section:", "Primary 1 ( ________ )     Roll Number: ______________"),
        @("Academic Year & Term:", "2026 - 2027  •  Term 3     Subject: Information Technology"),
        @("Subject Teacher:", "________________________     Campus: Singapore School Kinderland"),
        @("Guardian Signature:", "________________________     Issue Date: ____________________")
    )
    for ($r = 0; $r -lt 5; $r++) {
        CellTxt $sp.Cell($r + 2, 1) $spRows[$r][0] 10.2 1 0 (Rgb 245 248 250) $DARK
        CellTxt $sp.Cell($r + 2, 2) $spRows[$r][1] 10.2 0 0 (Rgb 255 255 255) $DARK
    }

    P "TERM 3 CURRICULUM ROADMAP & PROGRESS TRACKER (ONLY 2 CHAPTERS)" 11 1 0 0 7 3 $NAVY | Out-Null

    $rm = Tbl 3 4 @(0.22, 0.50, 0.13, 0.15) $DARK 6
    $rmH = @("Chapter / Module", "Prescribed Topics & Learning Focus", "Pages", "Mastery Status")
    for ($c = 1; $c -le 4; $c++) { CellTxt $rm.Cell(1, $c) $rmH[$c - 1] 10 1 1 $DARK (Rgb 255 255 255) }
    $rmData = @(
        @(
            "Chapter 6`nKnowing the`nComputer Mouse`n(TB Pg 45-52)",
            "• Real Mouse vs Computer Mouse, CPU & Mouse-Pad`n• Mouse-Pointer Arrow & Moving on Screen`n• Parts: Left Button, Right Button, Scroll Wheel, Wire & Wireless Mouse`n• Holding a Mouse, Left/Right/Double Click & Trace/Color Fun Zone",
            "Pages`n2 - 9",
            "[  ] Checked`n[  ] Complete"
        ),
        @(
            "Chapter 7`nKnowing the`nKeyboard`n(TB Pg 53-58)",
            "• Keyboard Overview: Character, Control, Function, Numeric & Navigation Keys`n• Delete Key vs Backspace Key Practical Activity`n• Official Textbook Exercises & Diagram Labeling`n• Connect-the-Dots Keyboard & Special Keys Trace/Color Fun Zone",
            "Pages`n10 - 17",
            "[  ] Checked`n[  ] Complete"
        )
    )
    for ($r = 0; $r -lt 2; $r++) {
        $bg = if ($r -eq 0) { $NAVY_L } else { $PURP_L }
        CellTxt $rm.Cell($r + 2, 1) $rmData[$r][0] 10 1 1 $bg $DARK
        CellTxt $rm.Cell($r + 2, 2) $rmData[$r][1] 9.8 0 0 (Rgb 255 255 255) $DARK
        CellTxt $rm.Cell($r + 2, 3) $rmData[$r][2] 10 1 1 (Rgb 255 255 255) $DARK
        CellTxt $rm.Cell($r + 2, 4) $rmData[$r][3] 9.5 0 1 (Rgb 255 255 255) $DARK
    }

    P "" 3 0 0 0 2 2 | Out-Null
    Concept ("5 GOLDEN RULES FOR PRIMARY 1 TECH STARS (TERM 3):`n" +
             "1. Always keep your Computer Mouse flat and clean on its Mouse-Pad.`n" +
             "2. Handle mouse buttons and keyboard keys gently — never bang or pull wires!`n" +
             "3. Left Click selects an item, Right Click opens options, Double Click opens programs.`n" +
             "4. Use Character keys to type, Backspace to erase LEFT, and Delete to erase RIGHT.`n" +
             "5. Sit straight in the computer lab and enjoy learning every day!") $GOLD_L $GOLD_B
    PageBreak

    # =========================================================================
    # PAGE 2: CH 6 LESSON 1 - WHAT IS A MOUSE & MOUSE-PAD? (TB Pg 45)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 1: KNOWING THE COMPUTER MOUSE & MOUSE-PAD (TB Page 45)" $NAVY
    Concept "One-Line Concept: A computer mouse is a pointing part connected to the CPU. We keep it on a mouse-pad to point or select things on the monitor!" $NAVY_L $NAVY
    Img $imgCh6Real 280

    P "Activity 1 · Fill in the Blanks with the Word Bank:" 11 1 0 0 4 2.5 $NAVY | Out-Null
    P "Word Bank:   CPU   •   monitor   •   mouse-pad   •   point   •   select" 10.3 1 1 0 0 3 $PURPLE | Out-Null
    $t2a = Tbl 5 2 @(0.66, 0.34) $NAVY 4
    $p2a = @(
        @("1. A computer mouse is a part of a __________________.", "computer"),
        @("2. The mouse is connected to the __________________.", "CPU"),
        @("3. A computer mouse is kept on a __________________.", "mouse-pad"),
        @("4. It helps us __________________ or select items on screen.", "point"),
        @("5. It shows things we choose on the __________________.", "monitor")
    )
    # Keep exact Word Bank match for i: point/select/CPU/mouse-pad/monitor
    $p2a[0] = @("1. A mouse helps us __________________ at something on screen.", "point")
    $p2a[3] = @("4. It also helps us __________________ an item on the screen.", "select")
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t2a.Cell($r + 1, 1) $p2a[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p2a[$r][1] } else { "__________________" }
        CellTxt $t2a.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Real Mouse vs Computer Mouse (Write REAL or COMPUTER):" 11 1 0 0 4 2.5 $NAVY | Out-Null
    $t2b = Tbl 4 2 @(0.66, 0.34) $NAVY 4
    $p2b = @(
        @("1. It is a living animal with a furry tail that can run:", "REAL"),
        @("2. It is a machine connected to the CPU of a computer:", "COMPUTER"),
        @("3. It eats cheese and grains and grows bigger:", "REAL"),
        @("4. It sits on a mouse-pad and works when you move it:", "COMPUTER")
    )
    for ($r = 0; $r -lt 4; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t2b.Cell($r + 1, 1) $p2b[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p2b[$r][1] } else { "__________________" }
        CellTxt $t2b.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 3 · Answer in Complete Sentences:" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. Where do we keep a computer mouse?", "We keep a computer mouse on a mouse-pad.", 2),
        @("2. Why do we use a computer mouse?", "We use it to point or select something on the monitor.", 2)
    ) $NAVY 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 3: CH 6 LESSON 2 - MOUSE-POINTER & USING IT ON SCREEN (TB Pg 46)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 2: THE MOUSE-POINTER & USING IT ON SCREEN (TB Page 46)" $NAVY
    Concept "One-Line Concept: The mouse-pointer is a small arrow on the monitor! When you move the mouse on the mouse-pad, the arrow moves on the screen!" $NAVY_L $NAVY
    Img $imgCh6Ptr 350

    P "Activity 1 · Write [ T ] for True or [ F ] for False:" 11 1 0 0 5 3 $NAVY | Out-Null
    $p3tf = @(
        @("1. The mouse-pointer looks like a small arrow on the monitor.", "T"),
        @("2. When we move the mouse on the mouse-pad, the pointer stays still.", "F"),
        @("3. A mouse-pointer helps us select things on the monitor screen.", "T"),
        @("4. The computer mouse should be kept on top of the monitor.", "F"),
        @("5. Moving the mouse moves the pointer arrow in the same direction.", "T")
    )
    foreach ($x in $p3tf) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.3 1 0 0 0 4.5 $RED_K | Out-Null }
        else        { P "[     ]  $($x[0])" 10.3 0 0 0 0 5 $DARK | Out-Null }
    }

    P "Activity 2 · Circle the Correct Word:" 11 1 0 0 5 3 $NAVY | Out-Null
    $mc3 = @(
        @("1. The mouse-pointer looks like a small:   a) arrow   b) ball   c) book", "a) arrow"),
        @("2. We move the mouse smoothly on a:   a) chair   b) mouse-pad   c) keyboard", "b) mouse-pad"),
        @("3. The mouse-pointer is seen on the:   a) monitor   b) printer   c) speakers", "a) monitor")
    )
    foreach ($x in $mc3) {
        P $x[0] 10.2 0 0 0 1 4 $DARK | Out-Null
        if ($isKey) { P "   Answer: $($x[1])" 9.8 1 0 0 0 3 $RED_K | Out-Null }
    }

    P "Activity 3 · Answer in Complete Sentences (Spacious Writing Lines):" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. What is a mouse-pointer?", "The mouse-pointer is a small arrow that moves on the monitor when you move the mouse.", 2),
        @("2. What happens on the screen when you move the mouse on the mouse-pad?", "The mouse-pointer moves on the monitor screen.", 2)
    ) $NAVY 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 4: CH 6 LESSON 3 - PARTS OF A MOUSE & WIRELESS MOUSE (TB Pg 47)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 3: PARTS OF A MOUSE & WIRELESS MOUSE (TB Page 47)" $NAVY
    Concept "One-Line Concept: A wired mouse has 4 main parts — Left Button, Right Button, Scroll Wheel, and Connecting Wire. A wireless mouse has NO wire!" $NAVY_L $NAVY
    Img $imgCh6Parts 365

    P "Activity 1 · Match Each Mouse Part to Its Description:" 11 1 0 0 5 3 $NAVY | Out-Null
    $m4 = Tbl 6 3 @(0.28, 0.52, 0.20) $NAVY 5
    CellTxt $m4.Cell(1, 1) "Mouse Part" 10.2 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $m4.Cell(1, 2) "What It Is" 10.2 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $m4.Cell(1, 3) "Match" 10.2 1 1 $NAVY (Rgb 255 255 255)
    $m4R = @(
        @("1. Left Button",     "a) Connects the mouse to the CPU",            "1 -> c"),
        @("2. Right Button",    "b) Small wheel in between the buttons",        "2 -> d"),
        @("3. Scroll Wheel",    "c) The button on the left side",               "3 -> b"),
        @("4. Connecting Wire", "d) The button on the right side",              "4 -> e"),
        @("5. Wireless Mouse",  "e) Connects to computer without a wire",       "5 -> e")
    )
    # Fix clean 1-to-1 match letters!
    $m4R = @(
        @("1. Left Button",     "a) Small wheel in between the two buttons",    "1 -> c"),
        @("2. Right Button",    "b) Connects mouse to computer without a wire",  "2 -> d"),
        @("3. Scroll Wheel",    "c) The button on the left side of the mouse",   "3 -> a"),
        @("4. Connecting Wire", "d) The button on the right side of the mouse",  "4 -> e"),
        @("5. Wireless Mouse",  "e) Wire that joins the mouse to the CPU",       "5 -> b")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $m4.Cell($r + 2, 1) $m4R[$r][0] 10.2 1 0 $bg $DARK
        CellTxt $m4.Cell($r + 2, 2) $m4R[$r][1] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $m4R[$r][2] } else { "[       ]" }
        CellTxt $m4.Cell($r + 2, 3) $ansTxt 10.2 1 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Answer in Complete Sentences:" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. Name the two buttons and one wheel on a mouse.", "Left Button, Right Button, and Scroll Wheel.", 2),
        @("2. What is a wireless mouse?", "A wireless mouse connects to the computer without any wire.", 2)
    ) $NAVY 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 5: CH 6 LESSON 4 - HOLDING A MOUSE & MOUSE ACTIONS (TB Pg 48-50)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 4: HOLDING A MOUSE & MOUSE ACTIONS (TB Pages 48-50)" $NAVY
    Concept "One-Line Concept: A mouse works for both right-handed and left-handed people! Its three main actions are Left Click, Right Click, and Double Click." $NAVY_L $NAVY
    Img $imgCh6Actions 365

    P "Activity 1 · Write LEFT CLICK, RIGHT CLICK, or DOUBLE CLICK:" 11 1 0 0 5 3 $NAVY | Out-Null
    $t5a = Tbl 5 2 @(0.66, 0.34) $NAVY 5
    $p5a = @(
        @("1. Pressing the left button once to select an icon:", "LEFT CLICK"),
        @("2. Pressing the right button once to open a list of options:", "RIGHT CLICK"),
        @("3. Pressing the left button two times rapidly:", "DOUBLE CLICK"),
        @("4. Clicking once on the Computer icon so it darkens:", "LEFT CLICK"),
        @("5. Action mainly used to open a program or window:", "DOUBLE CLICK")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t5a.Cell($r + 1, 1) $p5a[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p5a[$r][1] } else { "__________________" }
        CellTxt $t5a.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Think & Write (Left-Handed & Right-Handed Friendly):" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. Can both left-handed and right-handed people use a mouse? How?", "Yes! The mouse buttons can be interchanged so both left-handed and right-handed people can use it.", 2),
        @("2. What happens when you right-click on the Computer icon?", "A list with many options (like Open, Properties) appears.", 2)
    ) $NAVY 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 6: CH 6 LESSON 5 - OFFICIAL TEXTBOOK EXERCISE PART 1 (TB Pg 51-52)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 5: OFFICIAL TEXTBOOK EXERCISE — PART 1 (TB Pages 51-52)" $NAVY
    Concept "Chapter 6 Exercise Part 1: Match the mouse pictures (Pg 51), fill in the blanks with bracket words, and mark True or False (Pg 52)!" $NAVY_L $NAVY

    P "Q1 · Match the Pictures with Their Correct Names (Textbook Page 51):" 11 1 0 0 4 2.5 $NAVY | Out-Null
    $q1t = Tbl 6 4 @(0.18, 0.28, 0.34, 0.20) $NAVY 3.5
    CellTxt $q1t.Cell(1, 1) "Picture" 10 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $q1t.Cell(1, 2) "Item" 10 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $q1t.Cell(1, 3) "Option List" 10 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $q1t.Cell(1, 4) "Match" 10 1 1 $NAVY (Rgb 255 255 255)
    $q1Rows = @(
        @($icoPad,      "a. Picture A", "1. Mouse-pointer", "a -> 4"),
        @($icoWired,    "b. Picture B", "2. Wireless Mouse", "b -> 3"),
        @($icoScroll,   "c. Picture C", "3. Mouse (Wired)", "c -> 5"),
        @($icoPtr,      "d. Picture D", "4. Mouse-pad", "d -> 1"),
        @($icoWireless, "e. Picture E", "5. Scroll Wheel", "e -> 2")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        $cPic = $q1t.Cell($r + 2, 1); $cPic.VerticalAlignment = 1; $cPic.Shading.BackgroundPatternColor = $bg
        $cPic.Range.ParagraphFormat.Alignment = 1
        $shI = $cPic.Range.InlineShapes.AddPicture($q1Rows[$r][0]); $shI.LockAspectRatio = -1; $shI.Width = 42
        CellTxt $q1t.Cell($r + 2, 2) $q1Rows[$r][1] 10 1 1 $bg $DARK
        CellTxt $q1t.Cell($r + 2, 3) $q1Rows[$r][2] 10 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $q1Rows[$r][3] } else { "[       ]" }
        CellTxt $q1t.Cell($r + 2, 4) $ansTxt 10 1 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Q2 · Fill in the Blanks with Bracket Words (Textbook Page 52):" 11 1 0 0 5 2.5 $NAVY | Out-Null
    P "Bracket Words:   [   two   |   mouse   |   arrow   |   paint   ]" 10.3 1 1 0 0 3.5 $PURPLE | Out-Null
    $p6q2 = @(
        @("i.   A computer _______________________ is used to point or select something on the monitor.", "mouse"),
        @("ii.  A mouse usually has _______________________ buttons and a scroll wheel.", "two"),
        @("iii. We can _______________________ using the computer mouse.", "paint"),
        @("iv.  The mouse pointer looks like an _______________________.", "arrow")
    )
    foreach ($x in $p6q2) {
        if ($isKey) { P "$($x[0])   [$($x[1])]" 10.2 0 0 0 0 4 $RED_K | Out-Null }
        else        { P $x[0] 10.2 0 0 0 0 4.5 $DARK | Out-Null }
    }

    P "Q3 · Mark the Sentences as True (T) or False (F) (Textbook Page 52):" 11 1 0 0 5 2.5 $NAVY | Out-Null
    $p6q3 = @(
        @("i.   A computer mouse can run.", "F"),
        @("ii.  We use a computer mouse to select anything on the computer monitor.", "T"),
        @("iii. The computer mouse is kept on the computer monitor.", "F"),
        @("iv.  The mouse pointer is used to point things on screen.", "T")
    )
    foreach ($x in $p6q3) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.2 1 0 0 0 3.5 $RED_K | Out-Null }
        else        { P "[     ]  $($x[0])" 10.2 0 0 0 0 4 $DARK | Out-Null }
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 7: CH 6 LESSON 6 - TEXTBOOK EXERCISE PART 2 (NASEEM & MOUSE DIFF)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 6: OFFICIAL TEXTBOOK EXERCISE — PART 2 (TB Page 52 Q4-Q5)" $NAVY
    Concept "Help Naseem! Spot all 4 mistakes Naseem made while labeling the mouse diagram (Q4), and compare a Real Mouse vs Computer Mouse (Q5)!" $NAVY_L $NAVY

    Img $imgNaseem 385

    P "Q4 · Correct Naseem's 4 Label Mistakes Above (Textbook Page 52):" 11 1 0 0 5 3 $NAVY | Out-Null
    $q4t = Tbl 5 3 @(0.34, 0.33, 0.33) $NAVY 5.5
    CellTxt $q4t.Cell(1, 1) "Pointer Arrow on Diagram" 10 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $q4t.Cell(1, 2) "Naseem's Wrong Label" 10 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $q4t.Cell(1, 3) "Correct Part Name" 10 1 1 $NAVY (Rgb 255 255 255)
    $q4R = @(
        @("Arrow A (Wire)",         '"The Left Button"',     "The Connecting Wire"),
        @("Arrow B (Left Button)",  '"The Scroll Wheel"',    "The Left Button"),
        @("Arrow C (Middle Wheel)", '"The Right Button"',    "The Scroll Wheel"),
        @("Arrow D (Right Button)", '"The Connecting Wire"', "The Right Button")
    )
    for ($r = 0; $r -lt 4; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $q4t.Cell($r + 2, 1) $q4R[$r][0] 10 1 0 $bg $DARK
        CellTxt $q4t.Cell($r + 2, 2) $q4R[$r][1] 10 0 1 $bg $GRAY
        $ansTxt = if ($isKey) { $q4R[$r][2] } else { "__________________" }
        CellTxt $q4t.Cell($r + 2, 3) $ansTxt 10 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Q5 · Write Two Differences Between a Real Mouse and a Computer Mouse (TB Page 52):" 11 1 0 0 6 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. Real Mouse (What is it & what does it do?):", "A real mouse is a living animal with a tail. It can run, eat food, and grow.", 2),
        @("2. Computer Mouse (What is it & what does it do?):", "A computer mouse is a man-made machine connected to the CPU. It helps point and select on the monitor.", 2)
    ) $NAVY 5.5
    P "CHAPTER 6 MASTERY BADGE: You are now a Primary 1 Mouse Master!" 11 1 0 1 5 4 $NAVY | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 8: CH 6 FUN ZONE 1 - CONNECT DOTS & TRACE COMPUTER MOUSE
    # =========================================================================
    Banner "CHAPTER 6 · FUN ZONE 1: CONNECT THE DOTS (1-16), TRACE & COLOR — MOUSE" $NAVY
    Concept "Free-Time Creative Activity: Connect dots 1 to 16 around the Computer Mouse, trace all dotted lines & Mouse-Pointer, and color nicely!" $NAVY_L $NAVY

    P "Activity 1 · Connect Dots 1 to 16, Trace the Smiling Mouse & Pointer Arrow:" 10.8 1 0 0 4 2 $NAVY | Out-Null
    Img $funCh6Mouse 420

    P "Activity 2 · Color Guide & Write the Names of the Mouse Parts:" 10.8 1 0 0 5 2 $NAVY | Out-Null
    $t8f = Tbl 2 2 @(0.50, 0.50) $NAVY 6.5
    CellTxt $t8f.Cell(1, 1) "• Left Button: Color RED`n• Scroll Wheel: Color YELLOW" 10 0 0 $NAVY_L $DARK
    CellTxt $t8f.Cell(1, 2) "• Right Button: Color BLUE`n• Pointer & Body: Color LIGHT GREY / GREEN" 10 0 0 $NAVY_L $DARK
    if ($isKey) {
        CellTxt $t8f.Cell(2, 1) "Middle Wheel Name: Scroll Wheel" 10.2 1 0 (Rgb 255 255 255) $RED_K
        CellTxt $t8f.Cell(2, 2) "Small Arrow Name: Mouse-Pointer" 10.2 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $t8f.Cell(2, 1) "Middle Wheel Name: _______________________" 10.2 1 0 (Rgb 255 255 255) $DARK
        CellTxt $t8f.Cell(2, 2) "Small Arrow Name: _______________________" 10.2 1 0 (Rgb 255 255 255) $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 9: CH 6 FUN ZONE 2 - 2x2 GRID MOUSE WORLD TRACE & COLOR
    # =========================================================================
    Banner "CHAPTER 6 · FUN ZONE 2: TRACE & COLOR — MOUSE TOOLS & ACTIONS (2x2 GRID)" $NAVY
    Concept "Free-Time Creative Activity: Trace the dotted lines in all 4 boxes, color each picture neatly, and write its name below!" $NAVY_L $NAVY

    P "Activity 1 · Trace & Color All 4 Mouse Pictures in the 2x2 Grid:" 10.8 1 0 0 4 2 $NAVY | Out-Null
    Img $funCh6Grid 460

    P "Activity 2 · Label Each Box's Name & One Use:" 10.8 1 0 0 5 2 $NAVY | Out-Null
    $t9g = Tbl 2 2 @(0.50, 0.50) $NAVY 6.5
    if ($isKey) {
        CellTxt $t9g.Cell(1, 1) "1. Top-Left: Wired Mouse on Mouse-pad (Points/selects)" 10 1 0 $NAVY_L $RED_K
        CellTxt $t9g.Cell(1, 2) "2. Top-Right: Wireless Mouse (Works without a wire)" 10 1 0 $NAVY_L $RED_K
        CellTxt $t9g.Cell(2, 1) "3. Bottom-Left: Monitor & Pointer Arrow (Shows position)" 10 1 0 (Rgb 255 255 255) $RED_K
        CellTxt $t9g.Cell(2, 2) "4. Bottom-Right: Paint & Draw with Mouse (Draws pictures)" 10 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $t9g.Cell(1, 1) "1. Top-Left Name: __________________________`n    Use: ___________________________________" 10 1 0 $NAVY_L $DARK
        CellTxt $t9g.Cell(1, 2) "2. Top-Right Name: _________________________`n    Use: ___________________________________" 10 1 0 $NAVY_L $DARK
        CellTxt $t9g.Cell(2, 1) "3. Bottom-Left Name: _______________________`n    Use: ___________________________________" 10 1 0 (Rgb 255 255 255) $DARK
        CellTxt $t9g.Cell(2, 2) "4. Bottom-Right Name: ______________________`n    Use: ___________________________________" 10 1 0 (Rgb 255 255 255) $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 10: CH 7 LESSON 1 - KNOWING THE KEYBOARD & 6 SECTIONS (TB Pg 53-54)
    # =========================================================================
    Banner "CHAPTER 7 · LESSON 1: KNOWING THE KEYBOARD & ITS KEY GROUPS (TB Pages 53-54)" $PURPLE
    Concept "One-Line Concept: A keyboard is used for typing! It has 5 main key groups — Character, Control, Function, Numeric Keypad & Navigation Keys — plus Indicator Lights." $PURP_L $PURPLE
    Img $imgCh7Full 440

    P "Activity 1 · Match Each Keyboard Group to Its Location / Examples:" 11 1 0 0 5 3 $PURPLE | Out-Null
    $m10 = Tbl 6 3 @(0.32, 0.48, 0.20) $PURPLE 5
    CellTxt $m10.Cell(1, 1) "Keyboard Group" 10 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $m10.Cell(1, 2) "Examples / Location" 10 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $m10.Cell(1, 3) "Match" 10 1 1 $PURPLE (Rgb 255 255 255)
    $m10R = @(
        @("1. Character Keys",  "a) F1, F2, F3 up to F12 (on the top row)",     "1 -> c"),
        @("2. Control Keys",    "b) Arrow keys, Home, End, Page Up, Delete",      "2 -> d"),
        @("3. Function Keys",   "c) Alphabets, Numbers, Symbols, Enter, Tab",     "3 -> a"),
        @("4. Numeric Keypad",  "d) Ctrl, Alt, Windows key, Esc",                 "4 -> e"),
        @("5. Navigation Keys", "e) Number block on the right (like calculator)", "5 -> b")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $m10.Cell($r + 2, 1) $m10R[$r][0] 10 1 0 $bg $DARK
        CellTxt $m10.Cell($r + 2, 2) $m10R[$r][1] 10 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $m10R[$r][2] } else { "[       ]" }
        CellTxt $m10.Cell($r + 2, 3) $ansTxt 10 1 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Quick Answer:" 11 1 0 0 5 3 $PURPLE | Out-Null
    AnsBlock @(
        @("1. What is a keyboard used for?", "A keyboard is used for typing letters, numbers, and words.", 2)
    ) $PURPLE 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 11: CH 7 LESSON 2 - CHARACTER KEYS / TYPING KEYS (TB Pg 54)
    # =========================================================================
    Banner "CHAPTER 7 · LESSON 2: CHARACTER KEYS / TYPING KEYS (TB Page 54)" $PURPLE
    Concept "One-Line Concept: Character keys (also called Typing keys) include Alphabets, Numbers, Symbols, Enter, Backspace, Tab & Spacebar — used for typing content!" $PURP_L $PURPLE
    Img $imgCh7Char 395

    P "Activity 1 · Fill in the Blanks with the Word Bank:" 11 1 0 0 5 3 $PURPLE | Out-Null
    P "Word Bank:   Typing   •   Alphabets   •   Numbers   •   Symbols   •   Enter" 10.3 1 1 0 0 4 $NAVY | Out-Null
    $t11a = Tbl 5 2 @(0.66, 0.34) $PURPLE 5
    $p11a = @(
        @("1. Character keys are also known as __________________ keys.", "Typing"),
        @("2. Keys A to Z are called __________________ keys.", "Alphabets"),
        @("3. Keys 0 to 9 are called __________________ keys.", "Numbers"),
        @("4. Special signs like @, #, & are called __________________.", "Symbols"),
        @("5. The __________________ key helps move to the next line.", "Enter")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t11a.Cell($r + 1, 1) $p11a[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p11a[$r][1] } else { "__________________" }
        CellTxt $t11a.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Circle the Keys That Belong to Character (Typing) Keys:" 11 1 0 0 5 3 $PURPLE | Out-Null
    $t11c = Tbl 1 4 @(0.25, 0.25, 0.25, 0.25) $PURPLE 5.5
    $chkK = @(
        @("[  ] Letter 'M'", "Letter 'M' (✔)"),
        @("[  ] Key 'F5'", "Key 'F5' (✘ Func)"),
        @("[  ] Symbol '&'", "Symbol '&' (✔)"),
        @("[  ] <Enter> Key", "<Enter> Key (✔)")
    )
    for ($c = 0; $c -lt 4; $c++) {
        $txt = if ($isKey) { $chkK[$c][1] } else { $chkK[$c][0] }
        CellTxt $t11c.Cell(1, $c + 1) $txt 10 $(if ($isKey){1}else{0}) 1 (Rgb 255 255 255) $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 3 · Answer in Complete Sentences:" 11 1 0 0 5 3 $PURPLE | Out-Null
    AnsBlock @(
        @("1. Name any four Character (Typing) keys from your textbook.", "Alphabets, Numbers, Symbols, Enter, Backspace, and Tab.", 2)
    ) $PURPLE 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 12: CH 7 LESSON 3 - CONTROL, FUNCTION & NUMERIC KEYPAD (TB Pg 55)
    # =========================================================================
    Banner "CHAPTER 7 · LESSON 3: CONTROL KEYS, FUNCTION KEYS & NUMERIC KEYPAD (TB Page 55)" $PURPLE
    Concept "One-Line Concept: Control Keys (Ctrl, Alt, Win, Esc) do special actions; Function Keys (F1-F12) sit at the top; Numeric Keypad sits on the right like a calculator!" $PURP_L $PURPLE
    Img $imgCh7CFN 420

    P "Activity 1 · Sort the Key! Write CONTROL, FUNCTION, or NUMERIC:" 11 1 0 0 5 3 $PURPLE | Out-Null
    $t12a = Tbl 6 2 @(0.66, 0.34) $PURPLE 5
    $p12a = @(
        @("1. <Ctrl> key used alone or with another key:", "CONTROL"),
        @("2. F1, F2, F3 ... F12 keys at the top of the keyboard:", "FUNCTION"),
        @("3. Calculator-like number block on the right side:", "NUMERIC"),
        @("4. <Alt> and <Esc> keys:", "CONTROL"),
        @("5. Windows Logo key on the bottom row:", "CONTROL"),
        @("6. Fast number-entry keypad on the right:", "NUMERIC")
    )
    for ($r = 0; $r -lt 6; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t12a.Cell($r + 1, 1) $p12a[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p12a[$r][1] } else { "__________________" }
        CellTxt $t12a.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Answer in Complete Sentences:" 11 1 0 0 5 3 $PURPLE | Out-Null
    AnsBlock @(
        @("1. Where are Function keys found, and how are they labelled?", "Function keys are found on top of the keyboard and labelled F1, F2, F3 up to F12.", 2),
        @("2. Why is the Numeric Keypad useful?", "It helps us type numbers faster like a calculator.", 2)
    ) $PURPLE 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 13: CH 7 LESSON 4 - NAVIGATION KEYS & DELETE vs BACKSPACE (TB Pg 55-56)
    # =========================================================================
    Banner "CHAPTER 7 · LESSON 4: NAVIGATION KEYS & DELETE vs BACKSPACE (TB Pages 55-56)" $PURPLE
    Concept "One-Line Concept: Navigation keys (Arrows, Home, End, PgUp, PgDn, Delete, Insert) move around & edit text. Backspace erases LEFT; Delete erases RIGHT!" $PURP_L $PURPLE
    Img $imgCh7NavDel 420

    P "Activity 1 · Write DELETE KEY or BACKSPACE KEY (Textbook Page 56):" 11 1 0 0 5 3 $PURPLE | Out-Null
    $t13a = Tbl 5 2 @(0.66, 0.34) $PURPLE 5
    $p13a = @(
        @("1. It deletes the character on the RIGHT side of the cursor:", "DELETE KEY"),
        @("2. It deletes the character on the LEFT side of the cursor:", "BACKSPACE KEY"),
        @("3. The cursor does NOT move when you press this key:", "DELETE KEY"),
        @("4. The cursor moves to the LEFT side of the document:", "BACKSPACE KEY"),
        @("5. Stops when cursor reaches beginning of the document:", "BACKSPACE KEY")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t13a.Cell($r + 1, 1) $p13a[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p13a[$r][1] } else { "__________________" }
        CellTxt $t13a.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Activity 2 · Lab Puzzle & Answer (Look at 'COM|PUTER' above):" 11 1 0 0 5 3 $PURPLE | Out-Null
    AnsBlock @(
        @("1. If the cursor is between M and P ('COM|PUTER'), which letter is erased by: (a) Backspace?  (b) Delete?", "(a) Backspace erases 'M' (on the left).  (b) Delete erases 'P' (on the right).", 2),
        @("2. Name any four Navigation keys from your textbook.", "Arrow keys, Home, End, Page Up, Page Down, Delete, Insert.", 2)
    ) $PURPLE 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 14: CH 7 LESSON 5 - OFFICIAL TEXTBOOK EXERCISE PART 1 (TB Pg 57-58)
    # =========================================================================
    Banner "CHAPTER 7 · LESSON 5: OFFICIAL TEXTBOOK EXERCISE — PART 1 (TB Pages 57-58)" $PURPLE
    Concept "Chapter 7 Exercise Part 1: Complete Textbook Q1 (Fill in the Blanks, Pg 57) and Q2 (Name the Type of Key for 10 keys, Pg 58)!" $PURP_L $PURPLE

    P "Q1 · Fill in the Blanks (Textbook Page 57):" 11 1 0 0 5 2.5 $PURPLE | Out-Null
    P "Word Bank:   top   •   right   •   Typing   •   Control   •   Navigation" 10.3 1 1 0 0 3.5 $NAVY | Out-Null
    $p14q1 = @(
        @("i.   Function keys are found on _______________________ of the keyboard.", "top"),
        @("ii.  Numeric keypad is found on the _______________________ side of the keyboard.", "right"),
        @("iii. Character keys are also known as _______________________ keys.", "Typing"),
        @("iv.  _______________________ keys are used alone or with other keys for actions.", "Control"),
        @("v.   _______________________ keys are used for moving around and editing text.", "Navigation")
    )
    foreach ($x in $p14q1) {
        if ($isKey) { P "$($x[0])   [$($x[1])]" 10.2 0 0 0 0 4 $RED_K | Out-Null }
        else        { P $x[0] 10.2 0 0 0 0 4.5 $DARK | Out-Null }
    }

    P "Q2 · Name the Type of Key for Each Key Below (Textbook Page 58):" 11 1 0 0 5 3 $PURPLE | Out-Null
    P "Key Types: Character Key • Control Key • Function Key • Navigation Key" 10 1 1 0 0 3 $GRAY | Out-Null
    $q2t = Tbl 5 4 @(0.18, 0.32, 0.18, 0.32) $PURPLE 5.5
    $q2pairs = @(
        @("i.   8",        "Character Key (Number)",  "vi.   F10",       "Function Key"),
        @("ii.  <Enter>",  "Character Key (Typing)",  "vii.  <alt>",     "Control Key"),
        @("iii. <ctrl>",   "Control Key",             "viii. <Delete>",  "Navigation Key"),
        @("iv.  &",        "Character Key (Symbol)",  "ix.   <Space>",   "Character Key (Spacebar)"),
        @("v.   <Home>",   "Navigation Key",          "x.    <Page up>", "Navigation Key")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $q2t.Cell($r + 1, 1) $q2pairs[$r][0] 10.2 1 0 $bg $DARK
        CellTxt $q2t.Cell($r + 1, 2) $(if ($isKey){$q2pairs[$r][1]}else{"_______________"}) 10 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
        CellTxt $q2t.Cell($r + 1, 3) $q2pairs[$r][2] 10.2 1 0 $bg $DARK
        CellTxt $q2t.Cell($r + 1, 4) $(if ($isKey){$q2pairs[$r][3]}else{"_______________"}) 10 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "Quick Lab Challenge:" 11 1 0 0 5 3 $PURPLE | Out-Null
    AnsBlock @(
        @("Which key on your keyboard moves the cursor straight to the end of a line?", "The <End> key (a Navigation Key).", 1)
    ) $PURPLE 5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 15: CH 7 LESSON 6 - OFFICIAL TEXTBOOK EXERCISE PART 2 (TB Pg 58 Q3)
    # =========================================================================
    Banner "CHAPTER 7 · LESSON 6: OFFICIAL TEXTBOOK EXERCISE — PART 2 (TB Page 58 Q3)" $PURPLE
    Concept "Chapter 7 Exercise Part 2 (TB Pg 58 Q3): Look at the numbered boxes [1] to [6] on the keyboard diagram below and write each section's correct name!" $PURP_L $PURPLE

    Img $imgCh7BlankKB 465

    P "Q3 · Label the 6 Marked Keyboard Parts [1] to [6] (Textbook Page 58):" 11 1 0 0 5 3 $PURPLE | Out-Null
    P "Word Bank:   Control Keys  •  Function Keys  •  Indicator Lights  •  Typing (Character) Keys  •  Navigation Keys  •  Numeric Keypad" 9.8 1 1 0 0 4 $NAVY | Out-Null
    $q3t = Tbl 6 2 @(0.42, 0.58) $PURPLE 6.5
    $q3R = @(
        @("[ 1 ]  Top-Left / Bottom Corner Keys (Esc, Ctrl, Alt):", "Control Keys"),
        @("[ 2 ]  Top Row Keys (F1 to F12):", "Function Keys"),
        @("[ 3 ]  Top-Right 3 Small Lights:", "Indicator Lights"),
        @("[ 4 ]  Main Letter, Number & Spacebar Block:", "Typing (Character) Keys"),
        @("[ 5 ]  Arrows, Home, End & Delete Keys:", "Navigation Keys"),
        @("[ 6 ]  Right-Side Calculator Block:", "Numeric Keypad")
    )
    for ($r = 0; $r -lt 6; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $q3t.Cell($r + 1, 1) $q3R[$r][0] 10.2 1 0 $bg $DARK
        $ansTxt = if ($isKey) { $q3R[$r][1] } else { "________________________________" }
        CellTxt $q3t.Cell($r + 1, 2) $ansTxt 10.2 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }
    P "CHAPTER 7 MASTERY BADGE: You are now a Keyboard Champion!" 11 1 0 1 6 4 $PURPLE | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 16: CH 7 FUN ZONE 1 - CONNECT DOTS & TRACE KEYBOARD
    # =========================================================================
    Banner "CHAPTER 7 · FUN ZONE 1: CONNECT THE DOTS (1-16), TRACE & COLOR — KEYBOARD" $PURPLE
    Concept "Free-Time Creative Activity: Connect dots 1 to 16 around the Keyboard, trace the dotted keys, and color each key section using the Color Guide!" $PURP_L $PURPLE

    P "Activity 1 · Connect Dots 1 to 16, Trace & Color Every Section of the Keyboard:" 10.8 1 0 0 5 3 $PURPLE | Out-Null
    Img $funCh7KB 475

    P "Activity 2 · Color Code Challenge & My Favorite Key:" 10.8 1 0 0 6 3 $PURPLE | Out-Null
    $t16f = Tbl 3 2 @(0.50, 0.50) $PURPLE 6.5
    CellTxt $t16f.Cell(1, 1) "• Control Keys (Esc, Ctrl, Alt): Color RED" 10 0 0 $PURP_L $DARK
    CellTxt $t16f.Cell(1, 2) "• Function Keys (F1-F12): Color PURPLE" 10 0 0 $PURP_L $DARK
    CellTxt $t16f.Cell(2, 1) "• Typing Keys & Spacebar: Color YELLOW" 10 0 0 (Rgb 255 255 255) $DARK
    CellTxt $t16f.Cell(2, 2) "• Arrow Keys: GREEN   |   Numeric 0-9: BLUE" 10 0 0 (Rgb 255 255 255) $DARK
    if ($isKey) {
        CellTxt $t16f.Cell(3, 1) "Longest Key on Keyboard: Spacebar" 10.2 1 0 $PURP_L $RED_K
        CellTxt $t16f.Cell(3, 2) "Total Function Keys (F1-F12): 12 Keys" 10.2 1 0 $PURP_L $RED_K
    } else {
        CellTxt $t16f.Cell(3, 1) "Longest Key Name: _______________________" 10.2 1 0 $PURP_L $DARK
        CellTxt $t16f.Cell(3, 2) "How many Function Keys? _________________" 10.2 1 0 $PURP_L $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 17: CH 7 FUN ZONE 2 - 2x2 GRID SPECIAL KEYS TRACE & COLOR
    # =========================================================================
    Banner "CHAPTER 7 · FUN ZONE 2: TRACE & COLOR — SPECIAL KEYBOARD KEYS (2x2 GRID)" $PURPLE
    Concept "Free-Time Creative Activity: Trace the dotted lines of all 4 key groups below, color each box neatly, and write its name & job!" $PURP_L $PURPLE

    P "Activity 1 · Trace & Color All 4 Special Key Groups in the 2x2 Grid:" 10.8 1 0 0 4 2 $PURPLE | Out-Null
    Img $funCh7Grid 465

    P "Activity 2 · Write the Key Group Name & Job from Each Box:" 10.8 1 0 0 5 2 $PURPLE | Out-Null
    $t17g = Tbl 2 2 @(0.50, 0.50) $PURPLE 6.5
    if ($isKey) {
        CellTxt $t17g.Cell(1, 1) "1. Top-Left: Alphabet Keys A, B, C (Typing letters)" 10 1 0 $PURP_L $RED_K
        CellTxt $t17g.Cell(1, 2) "2. Top-Right: Arrow Navigation Keys (Moving cursor)" 10 1 0 $PURP_L $RED_K
        CellTxt $t17g.Cell(2, 1) "3. Bottom-Left: Numeric Keypad (Fast number typing)" 10 1 0 (Rgb 255 255 255) $RED_K
        CellTxt $t17g.Cell(2, 2) "4. Bottom-Right: Enter & Spacebar (Next line & space)" 10 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $t17g.Cell(1, 1) "1. Top-Left Name: __________________________`n    Job: ___________________________________" 10 1 0 $PURP_L $DARK
        CellTxt $t17g.Cell(1, 2) "2. Top-Right Name: _________________________`n    Job: ___________________________________" 10 1 0 $PURP_L $DARK
        CellTxt $t17g.Cell(2, 1) "3. Bottom-Left Name: _______________________`n    Job: ___________________________________" 10 1 0 (Rgb 255 255 255) $DARK
        CellTxt $t17g.Cell(2, 2) "4. Bottom-Right Name: ______________________`n    Job: ___________________________________" 10 1 0 (Rgb 255 255 255) $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 18: TERM 3 GRAND REVIEW ASSESSMENT & CERTIFICATE
    # =========================================================================
    Banner "TERM 3 GRAND REVIEW ASSESSMENT & JUNIOR IT CERTIFICATE (Chapters 6 & 7)" $GREEN
    Concept "Congratulations on completing both chapters! Answer these 10 Grand Review questions and earn your Junior Tech Star Certificate!" $GRN_L $GREEN

    P "SECTION A · Grand Review Quick Quiz (10 x 1 = 10 Marks):" 11 1 0 0 5 3 $GREEN | Out-Null
    $t18q = Tbl 10 2 @(0.66, 0.34) $GREEN 4.5
    $p18q = @(
        @("1. A computer mouse is placed flat on a:", "Mouse-pad"),
        @("2. The small arrow that moves on the screen is called the:", "Mouse-pointer"),
        @("3. A small wheel in between mouse buttons is the:", "Scroll Wheel"),
        @("4. A mouse connected without any wire is called a:", "Wireless mouse"),
        @("5. Pressing the left mouse button 2 times rapidly is:", "Double Click"),
        @("6. Character keys are also known as:", "Typing keys"),
        @("7. F1 to F12 keys on the top row are called:", "Function keys"),
        @("8. Which keypad sits on the right like a calculator?", "Numeric Keypad"),
        @("9. Key that deletes the letter on the RIGHT of cursor:", "Delete key"),
        @("10. Key that deletes the letter on the LEFT of cursor:", "Backspace key")
    )
    for ($r = 0; $r -lt 10; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t18q.Cell($r + 1, 1) $p18q[$r][0] 10 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p18q[$r][1] } else { "__________________" }
        CellTxt $t18q.Cell($r + 1, 2) $ansTxt 10 $(if ($isKey){1}else{0}) 1 $bg $(if ($isKey){$RED_K}else{$DARK})
    }

    P "" 2 0 0 0 0 0 | Out-Null
    Concept ("JUNIOR LAB HERO PLEDGE:`n" +
             "'I promise to take good care of our computer mouse and keyboard, use gentle clicks, type neatly, and always follow my teacher's lab rules!'`n" +
             "Student's Signature: _____________________________________        Date: ___________________") $NAVY_L $NAVY

    P "SECTION B · Teacher Evaluation & Marks Rubric (100 Marks):" 11 1 0 0 5 3 $GREEN | Out-Null
    $rub = Tbl 5 4 @(0.42, 0.16, 0.18, 0.24) $GREEN 4.5
    $rubH = @("Assessment Area", "Max Marks", "Marks Obtained", "Remarks")
    for ($c = 1; $c -le 4; $c++) { CellTxt $rub.Cell(1, $c) $rubH[$c - 1] 10 1 1 $GREEN (Rgb 255 255 255) }
    $rubR = @(
        @("1. Chapter 6: Knowing the Computer Mouse", "35", "______", "Great clicking!"),
        @("2. Chapter 7: Knowing the Keyboard", "35", "______", "Super typist!"),
        @("3. Workbook & Trace/Color Neatness", "20", "______", "Neat work"),
        @("4. Grand Review Quick Quiz", "10", "______", "Well done!")
    )
    for ($r = 0; $r -lt 4; $r++) {
        CellTxt $rub.Cell($r + 2, 1) $rubR[$r][0] 9.8 0 0 (Rgb 255 255 255) $DARK
        CellTxt $rub.Cell($r + 2, 2) $rubR[$r][1] 9.8 1 1 (Rgb 255 255 255) $DARK
        CellTxt $rub.Cell($r + 2, 3) $rubR[$r][2] 9.8 0 1 (Rgb 255 255 255) $DARK
        CellTxt $rub.Cell($r + 2, 4) $rubR[$r][3] 9.8 0 1 (Rgb 255 255 255) $DARK
    }

    P "" 2 0 0 0 0 0 | Out-Null
    $cert = Tbl 1 1 @(1.0) $GOLD_B 6.5
    $cert.Borders.OutsideColor = $GOLD_B
    $certTxt = "OFFICIAL CERTIFICATE OF COMPLETION — TERM 3`n" +
               "SINGAPORE SCHOOL KINDERLAND • PRIMARY 1 IT DEPARTMENT`n" +
               "This certificate proudly honours: ____________________________________________________`n" +
               "for completing all 18 pages of the Term 3 IT Study Workbook (Chapter 6: Computer Mouse & Chapter 7: Keyboard)!`n" +
               "Teacher's Sign: __________________   Head of Dept: __________________   Date: __________"
    CellTxt $cert.Cell(1, 1) $certTxt 9.8 1 1 $GOLD_L $DARK

    $baseName = if ($isKey) { "P1_IT_Term3_Comprehensive_Workbook_Answer_Key_18Pages" } else { "P1_IT_Term3_Comprehensive_Workbook_18Pages" }
    $docxPath = Join-Path $outDir "$baseName.docx"
    $pdfPath  = Join-Path $outDir "$baseName.pdf"
    $doc.SaveAs2([string]$docxPath, 16)
    $doc.ExportAsFixedFormat([string]$pdfPath, 17)
    $doc.Close(0)
    Write-Host "Saved $baseName (.docx & .pdf)"
}

try {
    Build-Workbook $false
    Build-Workbook $true
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
