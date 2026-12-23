$ErrorActionPreference = "Stop"

$outDir    = "D:\School 26-27\02 - Primary 2\Term 3"
$assetsDir = "D:\School 26-27\02 - Primary 2\Term 3\assets"

$imgLogo    = Join-Path $assetsDir "logo.png"
$imgWorld   = Join-Path $assetsDir "ch5_internet_world.jpg"
$imgAdv     = Join-Path $assetsDir "ch5_advantages.jpg"
$imgDisadv  = Join-Path $assetsDir "ch5_disadvantages.jpg"
$imgBrowser = Join-Path $assetsDir "ch5_browser_search.jpg"
$imgDlUl    = Join-Path $assetsDir "ch5_download_upload.jpg"
$imgSafety  = Join-Path $assetsDir "ch5_online_safety.jpg"
$imgParts   = Join-Path $assetsDir "ch6_robot_parts.jpg"
$imgUses    = Join-Path $assetsDir "ch6_robot_uses.jpg"
$imgDraw    = Join-Path $assetsDir "ch6_robot_drawbacks.jpg"
$imgAmazing = Join-Path $assetsDir "ch6_amazing_robots.jpg"

$funCh5Globe  = Join-Path $assetsDir "fun_ch5_p1_globe_pc.jpg"
$funCh5Mini   = Join-Path $assetsDir "fun_ch5_p1_mini_grid.jpg"
$funCh5Safety = Join-Path $assetsDir "fun_ch5_p2_safety_shield.jpg"
$funCh6Robot  = Join-Path $assetsDir "fun_ch6_p1_robot_dots.png"
$funCh6Grid   = Join-Path $assetsDir "fun_ch6_p2_world_robots_grid.png"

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
    $sec.PageSetup.PaperSize = 7 # A4 (595.3 x 841.9 pt)
    $sec.PageSetup.TopMargin = 30
    $sec.PageSetup.BottomMargin = 30
    $sec.PageSetup.LeftMargin = 36
    $sec.PageSetup.RightMargin = 36
    $sec.PageSetup.HeaderDistance = 14
    $sec.PageSetup.FooterDistance = 14
    $sec.PageSetup.DifferentFirstPageHeaderFooter = -1

    $uw = $sec.PageSetup.PageWidth - $sec.PageSetup.LeftMargin - $sec.PageSetup.RightMargin

    # Running Header & Footer (Pages 2-14)
    $hdr = $sec.Headers.Item(1)
    $hTbl = $hdr.Range.Tables.Add($hdr.Range, 1, 3)
    $hTbl.Borders.Enable = 0
    $hTbl.PreferredWidthType = 3; $hTbl.PreferredWidth = $uw
    $hTbl.Columns.Item(1).Width = $uw * 0.42
    $hTbl.Columns.Item(2).Width = $uw * 0.36
    $hTbl.Columns.Item(3).Width = $uw * 0.22
    $hTbl.Cell(1, 1).Range.Text = "Singapore School Kinderland · Primary 2 IT (Term 3)"
    $hTbl.Cell(1, 2).Range.Text = if ($isKey) { "TEACHER ANSWER KEY (Ch 5 & Ch 6)" } else { "Comprehensive Study Workbook (Ch 5 & Ch 6)" }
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
    $rF.Text = "Primary Section • Information Technology & Computer Science • Page "
    $rF.Collapse(0)
    $doc.Fields.Add($rF, 33) | Out-Null
    $rF2 = $fP.Range; $rF2.Collapse(0); $rF2.Text = " of 18"

    # Helpers
    function script:P($text, $sz = 10, $b = 0, $i = 0, $align = 0, $sb = 0, $sa = 4, $col = $DARK) {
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
        $c.Range.Font.Name = "Calibri"; $c.Range.Font.Size = 10.5; $c.Range.Font.Color = $DARK
        $c.Range.ParagraphFormat.SpaceBefore = 0; $c.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:Img($path, $widthPt = 195) {
        $p = P "" 6 0 0 1 3 3
        $sh = $p.Range.InlineShapes.AddPicture($path)
        $sh.LockAspectRatio = -1
        $sh.Width = $widthPt
    }

    function script:Tbl($rows, $cols, $widths, $borderCol, $padV = 3.5) {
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

    function script:CellTxt($cell, $txt, $sz = 9.5, $b = 0, $align = 0, $bg = 0, $col = $DARK) {
        $cell.VerticalAlignment = 1
        if ($bg -ne 0) { $cell.Shading.BackgroundPatternColor = $bg }
        $cell.Range.Text = [string]$txt
        $cell.Range.Font.Name = "Calibri"; $cell.Range.Font.Size = [float]$sz; $cell.Range.Font.Bold = $b
        $cell.Range.Font.Color = $col
        $cell.Range.ParagraphFormat.Alignment = $align
        $cell.Range.ParagraphFormat.SpaceBefore = 0; $cell.Range.ParagraphFormat.SpaceAfter = 0
    }

    function script:ImgConceptSplit($imgPath, $imgW, $rightTitle, $rightBullets, $bg, $borderCol) {
        $t = Tbl 1 2 @(0.37, 0.63) $borderCol 5.5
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
    $shL.LockAspectRatio = -1; $shL.Width = 76

    P "SINGAPORE SCHOOL KINDERLAND" 17.5 1 0 1 0 2 $NAVY | Out-Null
    P "PRIMARY SECTION • INFORMATION TECHNOLOGY (IT) DEPARTMENT" 10 1 0 1 0 4 $GRAY | Out-Null
    $titleBanner = if ($isKey) { "PRIMARY 2 • TERM 3 IT WORKBOOK (18 PAGES) — TEACHER ANSWER KEY" } else { "PRIMARY 2 • TERM 3 IT ACTIVITY WORKBOOK & PRACTICE BOOKLET" }
    $bannerCol = if ($isKey) { $RED_K } else { $NAVY }
    Banner $titleBanner $bannerCol
    P "Comprehensive Topic-by-Topic Exercises • Custom Illustrations • Textbook Activities & Grand Review" 9.8 0 1 1 3 5 $GRAY | Out-Null

    $sp = Tbl 6 2 @(0.30, 0.70) $NAVY 5.5
    CellTxt $sp.Cell(1, 1) "STUDENT INFORMATION PASSPORT" 10.5 1 1 $NAVY (Rgb 255 255 255)
    $sp.Cell(1, 1).Merge($sp.Cell(1, 2))
    $spRows = @(
        @("Student's Full Name:", "__________________________________________________________"),
        @("Grade & Section:", "Primary 2 ( ________ )     Roll Number: ______________"),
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
            "Chapter 5`nThe Internet`n(TB Pg 51-58)",
            "• 5.1 Introduction & 5.2 What is the Internet?`n• 5.2.1 Advantages & 5.2.2 Disadvantages of the Internet`n• 5.3 Basic Terminology (Webpage, Website, Home Page, Browser, WWW, Download, Upload, Email, Surf, Search Engine)`n• 5.4 Opening a Website, 5.5 Online Safety & Fun Trace/Color Zone",
            "Pages`n2 - 10",
            "[  ] Checked`n[  ] Complete"
        ),
        @(
            "Chapter 6`nAmazing Robots`n(TB Pg 59-64)",
            "• 6.1 Introduction: What is a Robot?`n• 6.2 How are Robots Made — Parts of a Robot`n• 6.3 How are Robots Useful? (Heavy Loads, Cleaning, Doctors, Space)`n• 6.4 Drawbacks & 6.5 World Robots + Fun Trace/Color Zone",
            "Pages`n11 - 17",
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
    Concept ("5 GOLDEN RULES FOR PRIMARY 2 TECH STARS (TERM 3):`n" +
             "1. Stay Safe Online: Never visit unknown websites or share personal details with strangers.`n" +
             "2. Ask an Adult: Always browse the Internet under your parents' or teacher's guidance.`n" +
             "3. Healthy Screen Time: Do not spend too much time playing online games.`n" +
             "4. Smart Explorer: Learn new things by surfing good educational websites and using search engines safely.`n" +
             "5. Future Inventor: Remember that robots are helpful tools created by scientists to serve humans!") $GOLD_L $GOLD_B
    PageBreak

    # =========================================================================
    # PAGE 2: CH 5 LESSON 1 - WHAT IS THE INTERNET? (TB Pg 51-52)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 1: INTRODUCTION & WHAT IS THE INTERNET? (Textbook Pages 51-52)" $NAVY
    Concept "One-Line Concept: The Internet is a huge network of millions of computers all over the world connected together to share information!" $NAVY_L $NAVY
    ImgConceptSplit $imgWorld 150 "Everyday Applications of the Internet (Page 52):" "• Sending emails to friends and relatives`n• Reading the latest news & gathering info`n• Booking Train & Airways tickets online`n• Sharing information among millions of PCs" $NAVY_L $NAVY

    P "Activity 1 · Fill in the Blanks with the Word Bank:" 11 1 0 0 4 3 $NAVY | Out-Null
    P "Word Bank:   millions   •   network   •   share   •   email   •   tickets" 10.5 1 1 0 0 3 $PURPLE | Out-Null
    $t2a = Tbl 5 2 @(0.66, 0.34) $NAVY 4.5
    $p2a1 = @(
        @("1. The Internet is a __________________ of computers all over the world.", "network"),
        @("2. __________________ of computers are connected to the Internet.", "Millions"),
        @("3. Computers on the Internet can __________________ information among them.", "share"),
        @("4. We can send an __________________ to friends and relatives.", "email"),
        @("5. People can book Train and Airways __________________ online.", "tickets")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t2a.Cell($r + 1, 1) $p2a1[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p2a1[$r][1] } else { "➜ _________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t2a.Cell($r + 1, 2) $ansTxt 10.2 $ansBld 1 $bg $ansCol
    }

    P "Activity 2 · Write [ T ] for True or [ F ] for False:" 11 1 0 0 5 3 $NAVY | Out-Null
    $p2a2 = @(
        @("1. Only two computers in the whole world are connected to the Internet.", "F"),
        @("2. The Internet helps us read the latest news and gather information.", "T"),
        @("3. Computers connected to the Internet can share information with each other.", "T"),
        @("4. You cannot use the Internet to book train or aeroplane tickets.", "F")
    )
    foreach ($x in $p2a2) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.2 1 0 0 0 3.5 $RED_K | Out-Null }
        else        { P "[     ]  $($x[0])" 10.2 0 0 0 0 3.5 $DARK | Out-Null }
    }

    P "Activity 3 · Answer in Complete Sentences (Spacious Writing Lines):" 11 1 0 0 4 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. What is the Internet?", "The Internet is a network of millions of computers all over the world.", 2),
        @("2. Write two uses of the Internet from everyday life.", "Sending emails to friends and relatives; gathering information / booking Train & Airways tickets.", 2),
        @("3. Why do computers connect to the Internet?", "Computers connect to the Internet so they can share information among them.", 2)
    ) $NAVY 4
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 3: CH 5 LESSON 2 - ADVANTAGES OF THE INTERNET (TB Pg 52-54)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 2: ADVANTAGES OF THE INTERNET (Textbook Pages 52-54)" $NAVY
    Concept "One-Line Concept: The Internet helps us collect information, communicate worldwide, shop online (e-commerce), book tickets, and find places using maps!" $NAVY_L $NAVY
    ImgConceptSplit $imgAdv 155 "Five Key Advantages (Textbook Pages 52-54):" "1. Collect Info: Read websites like Wikipedia`n2. Communicate: Chat, email & video call`n3. E-Commerce: Buy & sell items online`n4. Ticket Booking: Train & Airways e-tickets`n5. Maps Search: Find places & directions" $NAVY_L $NAVY

    P "Activity 1 · Match Column A with Column B:" 11 1 0 0 5 3 $NAVY | Out-Null
    $m3 = Tbl 6 3 @(0.32, 0.48, 0.20) $NAVY 4.5
    CellTxt $m3.Cell(1, 1) "Internet Activity" 10.2 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $m3.Cell(1, 2) "Purpose" 10.2 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $m3.Cell(1, 3) "Match" 10.2 1 1 $NAVY (Rgb 255 255 255)
    $m3R = @(
        @("1. E-Commerce",       "a) Finding a hospital or school location",      "1 -> c"),
        @("2. Maps",             "b) Talking with friends via video call",        "2 -> a"),
        @("3. Video Conference", "c) Buying and selling items online",            "3 -> b"),
        @("4. Wikipedia",        "d) Reserving a seat on a train or plane",      "4 -> e"),
        @("5. Ticket Booking",   "e) Collecting information from websites",       "5 -> d")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $m3.Cell($r + 2, 1) $m3R[$r][0] 10.2 1 0 $bg $DARK
        CellTxt $m3.Cell($r + 2, 2) $m3R[$r][1] 10.2 0 0 $bg $DARK
        $m3Txt = if ($isKey) { $m3R[$r][2] } else { "[       ]" }
        $m3Col = if ($isKey) { $RED_K } else { $DARK }
        CellTxt $m3.Cell($r + 2, 3) $m3Txt 10.2 1 1 $bg $m3Col
    }

    P "Activity 2 · Circle the Correct Option:" 11 1 0 0 5 3 $NAVY | Out-Null
    $mc3 = @(
        @("1. Buying and selling items over the Internet is called:   a) E-Commerce   b) Maps   c) Virus", "a) E-Commerce"),
        @("2. Which service lets us talk face-to-face over the Internet?   a) Ticket booking   b) Video conferencing   c) Antivirus", "b) Video conferencing"),
        @("3. To search for a place or road direction, we use:   a) Maps   b) Printer   c) Calculator", "a) Maps"),
        @("4. Which website helps us collect information on many topics?   a) Wikipedia   b) Recycle Bin   c) Notepad", "a) Wikipedia")
    )
    foreach ($x in $mc3) {
        P $x[0] 10.2 0 0 0 1 3.5 $DARK | Out-Null
        if ($isKey) { P "   Answer: $($x[1])" 9.8 1 0 0 0 3 $RED_K | Out-Null }
    }

    P "Activity 3 · Short Answer Questions:" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. What is e-commerce?", "Buying and selling items over the Internet is called e-commerce.", 2),
        @("2. Name two ways people communicate using the Internet.", "Chatting, email, and video conferencing.", 2)
    ) $NAVY 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 4: CH 5 LESSON 3 - DISADVANTAGES OF THE INTERNET (TB Pg 54)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 3: DISADVANTAGES OF THE INTERNET (Textbook Page 54)" $NAVY
    Concept "One-Line Concept: Although the Internet is very helpful, it has disadvantages too — it can spread viruses, cause game addiction, and spread rumors!" $NAVY_L $NAVY
    ImgConceptSplit $imgDisadv 158 "Three Disadvantages (Textbook Page 54):" "1. Spread Virus: Harmful programs spoil PCs.`n2. Game Addiction: Too many games waste time.`n3. Spread Rumors: False stories spread fast." $RED_L $RED_H

    P "Activity 1 · Sorting Factory: Write ADVANTAGE or DISADVANTAGE:" 11 1 0 0 5 3 $NAVY | Out-Null
    $t4a = Tbl 6 2 @(0.67, 0.33) $NAVY 5
    $p4a1 = @(
        @("1. Learning science facts from websites around the world:", "ADVANTAGE"),
        @("2. Getting a dangerous computer virus from an unknown link:", "DISADVANTAGE"),
        @("3. Booking train tickets from home without standing in a queue:", "ADVANTAGE"),
        @("4. Playing online games all day and skipping homework:", "DISADVANTAGE"),
        @("5. Finding your friend's house using online maps:", "ADVANTAGE"),
        @("6. Sharing false rumors that hurt people's feelings:", "DISADVANTAGE")
    )
    for ($r = 0; $r -lt 6; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t4a.Cell($r + 1, 1) $p4a1[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p4a1[$r][1] } else { "__________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t4a.Cell($r + 1, 2) $ansTxt 10.2 $ansBld 1 $bg $ansCol
    }

    P "Activity 2 · Write [ T ] for True or [ F ] for False:" 11 1 0 0 5 3 $NAVY | Out-Null
    $p4a2 = @(
        @("1. The Internet has only advantages and zero disadvantages.", "F"),
        @("2. Computer viruses can spread through the Internet.", "T"),
        @("3. Playing too many games on the Internet can cause addiction.", "T"),
        @("4. Everything we read on the Internet is always true.", "F")
    )
    foreach ($x in $p4a2) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.2 1 0 0 0 3.5 $RED_K | Out-Null }
        else        { P "[     ]  $($x[0])" 10.2 0 0 0 0 3.5 $DARK | Out-Null }
    }

    P "Activity 3 · Think & Write in Complete Sentences:" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. List the three disadvantages of the Internet from your textbook.", "1) It can spread virus. 2) It can bring addiction with games. 3) It can spread rumors.", 2),
        @("2. Why should children not spend too much time playing online games?", "Spending too much time causes addiction and takes away time from study, rest, and play.", 2)
    ) $NAVY 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 5: CH 5 LESSON 4 - BASIC TERMINOLOGY PART 1 (TB Pg 55)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 4: BASIC INTERNET TERMINOLOGY — PART 1 (Textbook Page 55)" $NAVY
    Concept "One-Line Concept: Learning key words like Webpage, Website, Home Page, Web Browser, and WWW helps us explore the Internet like a pro!" $NAVY_L $NAVY
    Img $imgBrowser 168

    $t5a = Tbl 6 2 @(0.25, 0.75) $NAVY 4.5
    CellTxt $t5a.Cell(1, 1) "Term" 10.2 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $t5a.Cell(1, 2) "Simple Textbook Definition" 10.2 1 1 $NAVY (Rgb 255 255 255)
    $t5aR = @(
        @("Webpage", "A single page on the Internet containing text, sound, music, or animation."),
        @("Website", "A collection of related Webpages."),
        @("Home Page", "The first page that opens when you open a Website (with links to other pages)."),
        @("Web Browser", "Software that helps open a website (e.g. Google Chrome, Internet Explorer)."),
        @("WWW", "World Wide Web — the network of Websites around the world.")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { $NAVY_L } else { (Rgb 255 255 255) }
        CellTxt $t5a.Cell($r + 2, 1) $t5aR[$r][0] 10.2 1 0 $bg $DARK
        CellTxt $t5a.Cell($r + 2, 2) $t5aR[$r][1] 10.2 0 0 $bg $DARK
    }

    P "Activity 1 · Fill in the Blanks with the Word Bank:" 11 1 0 0 5 3 $NAVY | Out-Null
    P "Word Bank:   Webpage   •   Website   •   Home Page   •   Web Browser   •   World Wide Web" 10.3 1 1 0 0 4 $PURPLE | Out-Null
    $p5a1 = @(
        @("1. A ___________________________ is a collection of related Webpages.", "Website"),
        @("2. The ___________________________ is the first page that opens when you open a Website.", "Home Page"),
        @("3. A ___________________________ can contain text, sound, music, and animation.", "Webpage"),
        @("4. Google Chrome is an example of a ___________________________.", "Web Browser"),
        @("5. The full form of WWW is ___________________________.", "World Wide Web")
    )
    foreach ($x in $p5a1) {
        if ($isKey) { P "$($x[0])   [$($x[1])]" 10.2 0 0 0 0 4.5 $RED_K | Out-Null }
        else        { P $x[0] 10.2 0 0 0 0 5 $DARK | Out-Null }
    }

    P "Activity 2 · Answer in Complete Sentences:" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. Name two examples of Web Browsers.", "Google Chrome and Internet Explorer.", 2),
        @("2. What is the difference between a Webpage and a Website?", "A Webpage is a single page on the Internet; a Website is a collection of related Webpages.", 2)
    ) $NAVY 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 6: CH 5 LESSON 5 - BASIC TERMINOLOGY PART 2 (TB Pg 55)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 5: BASIC INTERNET TERMINOLOGY — PART 2 (Textbook Page 55)" $NAVY
    Concept "One-Line Concept: We Download files to our PC, Upload files to the Internet, send Emails, Surf websites, and search using Search Engines!" $NAVY_L $NAVY
    ImgConceptSplit $imgDlUl 146 "Quick Visual Guide:" "• Download: Internet ➔ Your PC`n• Upload: Your PC ➔ Internet`n• Email: Send digital mail worldwide`n• Surf: Open websites to learn new things`n• Search Engine: Tool to search online (Google.com)" $NAVY_L $NAVY

    $t6a = Tbl 6 2 @(0.25, 0.75) $NAVY 3.8
    CellTxt $t6a.Cell(1, 1) "Term" 10.2 1 1 $NAVY (Rgb 255 255 255)
    CellTxt $t6a.Cell(1, 2) "Simple Textbook Definition" 10.2 1 1 $NAVY (Rgb 255 255 255)
    $t6aR = @(
        @("Download", "Taking information from the Internet and storing it in your personal computer."),
        @("Upload", "Sending information from your personal computer to the Internet."),
        @("Email", "An important service on the Internet to send mail to anyone in the world."),
        @("Surf", "Spending time on the Internet opening different Websites and learning unknown things."),
        @("Search Engine", "A software program that helps search for information over the Internet (e.g. Google.com).")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { $NAVY_L } else { (Rgb 255 255 255) }
        CellTxt $t6a.Cell($r + 2, 1) $t6aR[$r][0] 10 1 0 $bg $DARK
        CellTxt $t6a.Cell($r + 2, 2) $t6aR[$r][1] 10 0 0 $bg $DARK
    }

    P "Activity 1 · Write DOWNLOAD or UPLOAD:" 10.8 1 0 0 3.5 2 $NAVY | Out-Null
    $t6d = Tbl 4 2 @(0.70, 0.30) $NAVY 3.8
    $p6a1 = @(
        @("1. Saving a picture from a website onto your own computer:", "DOWNLOAD"),
        @("2. Sending your school project photo from your computer to a website:", "UPLOAD"),
        @("3. Taking a storybook PDF from the Internet and storing it on your laptop:", "DOWNLOAD"),
        @("4. Putting a video from your personal computer onto the Internet:", "UPLOAD")
    )
    for ($r = 0; $r -lt 4; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t6d.Cell($r + 1, 1) $p6a1[$r][0] 10 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p6a1[$r][1] } else { "_________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t6d.Cell($r + 1, 2) $ansTxt 10 $ansBld 1 $bg $ansCol
    }

    P "Activity 2 · Word Scramble Challenge (Unscramble the Internet Words!):" 10.8 1 0 0 3.5 2 $NAVY | Out-Null
    $t6s = Tbl 2 2 @(0.50, 0.50) $NAVY 3.8
    $scr = @(
        @("1. L I A M E  (Send mail online): _______________", "1. EMAIL"),
        @("2. F U R S    (Explore websites): _______________", "2. SURF"),
        @("3. G O O L G E (Search engine): _________________", "3. GOOGLE"),
        @("4. P U L O A D (PC to Internet): ________________", "4. UPLOAD")
    )
    for ($idx = 0; $idx -lt 4; $idx++) {
        $r = [Math]::Floor($idx / 2) + 1; $c = ($idx % 2) + 1
        $txt = if ($isKey) { $scr[$idx][1] } else { $scr[$idx][0] }
        $scrB = if ($isKey) { 1 } else { 0 }
        $scrC = if ($isKey) { $RED_K } else { $DARK }
        CellTxt $t6s.Cell($r, $c) $txt 10 $scrB 0 (Rgb 255 255 255) $scrC
    }

    P "Activity 3 · Answer in Complete Sentences:" 10.8 1 0 0 3.5 2 $NAVY | Out-Null
    AnsBlock @(
        @("1. What is a Search Engine? Give one example.", "A software program that helps search for information over the Internet (e.g. Google.com).", 2),
        @("2. What does it mean to 'Surf the Internet'?", "Opening different Websites on the Internet to explore and learn unknown things.", 2)
    ) $NAVY 3.8
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 7: CH 5 LESSON 6 - OPENING A WEBSITE & ONLINE SAFETY (TB Pg 56-57)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 6: OPENING A WEBSITE & ONLINE SAFETY (Textbook Pages 56-57)" $NAVY
    Concept "One-Line Concept: We open websites by typing the address in the top bar (or searching a keyword), and we follow Online Safety rules to stay protected!" $NAVY_L $NAVY
    ImgConceptSplit $imgSafety 152 "Six Golden Online Safety Rules (Page 57):" "1. Do not visit unknown websites (may be fraud).`n2. Do not reveal your identity to strangers.`n3. Do not spend too much time online.`n4. Always be under parental guidance online.`n5. Do not get carried away by ads online.`n6. Beware of viruses; use antivirus software." $NAVY_L $NAVY

    P "Activity 1 · Number the Steps to Open a Website in Correct Order (1 to 3):" 11 1 0 0 4 3 $NAVY | Out-Null
    $p7a1 = @(
        @("Press Enter to open the website.", "3"),
        @("Open a Web Browser (such as Google Chrome).", "1"),
        @("Type the web address in the top address bar.", "2")
    )
    foreach ($x in $p7a1) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.2 1 0 0 0 3.5 $RED_K | Out-Null }
        else        { P "[     ]  $($x[0])" 10.2 0 0 0 0 4 $DARK | Out-Null }
    }

    P "Activity 2 · Online Safety Detective: Write SAFE or UNSAFE:" 11 1 0 0 4 3 $NAVY | Out-Null
    $t7a = Tbl 6 2 @(0.70, 0.30) $NAVY 4.8
    $p7a2 = @(
        @("1. Using the Internet under your parents' or teacher's guidance:", "SAFE"),
        @("2. Telling your home address and phone number to a stranger online:", "UNSAFE"),
        @("3. Clicking on unknown websites and flashy prize advertisements:", "UNSAFE"),
        @("4. Installing Antivirus software to protect your computer from viruses:", "SAFE"),
        @("5. Spending balanced, short time online with breaks:", "SAFE"),
        @("6. Clicking a secret link sent by an unknown person:", "UNSAFE")
    )
    for ($r = 0; $r -lt 6; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t7a.Cell($r + 1, 1) $p7a2[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p7a2[$r][1] } else { "_________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t7a.Cell($r + 1, 2) $ansTxt 10.2 $ansBld 1 $bg $ansCol
    }

    P "Activity 3 · Answer in Complete Sentences:" 11 1 0 0 5 3 $NAVY | Out-Null
    AnsBlock @(
        @("1. What is a computer virus, and what software protects us from it?", "A virus is a dangerous program that can spoil your computer; Antivirus software protects us.", 2),
        @("2. Write any two Online Safety rules you must follow.", "Do not go to unknown websites; do not reveal your identity to strangers; always use under parental guidance.", 2)
    ) $NAVY 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 8: CH 5 LESSON 7 - OFFICIAL TEXTBOOK EXERCISE & REVIEW (TB Pg 58)
    # =========================================================================
    Banner "CHAPTER 5 · LESSON 7: CHAPTER 5 OFFICIAL TEXTBOOK EXERCISE (Textbook Page 58)" $NAVY
    Concept "Chapter 5 Milestone: Complete all official Textbook Exercise questions from Page 58!" $NAVY_L $NAVY

    P "Q1 · Fill in the Blanks (Textbook Page 58):" 11 1 0 0 6 3 $NAVY | Out-Null
    P "Word Bank:   Internet   •   search   •   Website   •   first   •   Uploading" 10.5 1 1 0 0 5 $PURPLE | Out-Null
    $p8q1 = @(
        @("i.   The computers connected to the ________________________ can share information among them.", "Internet"),
        @("ii.  Google.com is a ________________________ engine.", "search"),
        @("iii. A ________________________ is a collection of related Webpages.", "Website"),
        @("iv.  The Home Page is the ________________________ page that opens when you open a Website.", "first"),
        @("v.   Sending information from your personal computer to the Internet is called ________________________.", "Uploading")
    )
    foreach ($x in $p8q1) {
        if ($isKey) { P "$($x[0])   [$($x[1])]" 10.2 0 0 0 0 6 $RED_K | Out-Null }
        else        { P $x[0] 10.2 0 0 0 0 7 $DARK | Out-Null }
    }

    P "Q2 · State True or False (Textbook Page 58):" 11 1 0 0 6 3 $NAVY | Out-Null
    $p8q2 = @(
        @("i.   Full form of WWW is World With Web.", "False (World Wide Web)"),
        @("ii.  Email is a software that helps in opening a website.", "False (Web Browser)"),
        @("iii. The Internet is a network of millions of computers all over the world.", "True"),
        @("iv.  Taking info from the Internet and storing it in your computer is called Uploading.", "False (Downloading)"),
        @("v.   A webpage cannot contain animation.", "False")
    )
    foreach ($x in $p8q2) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.2 1 0 0 0 5 $RED_K | Out-Null }
        else        { P "[         ]  $($x[0])" 10.2 0 0 0 0 6 $DARK | Out-Null }
    }

    P "Q3 · Identify and Answer in One / Two Words (Textbook Page 58):" 11 1 0 0 6 4 $NAVY | Out-Null
    $t8q3 = Tbl 5 2 @(0.66, 0.34) $NAVY 6
    $p8q3 = @(
        @("i. A page in which information can be found in the Internet:", "Webpage"),
        @("ii. A person opening different Websites and learning unknown things:", "Surf (Surfing)"),
        @("iii. Service on the Internet by which you can send mail to anyone:", "Email"),
        @("iv. A software that helps in opening a website:", "Web Browser"),
        @("v. A network of millions of computers all over the world:", "Internet")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t8q3.Cell($r + 1, 1) $p8q3[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p8q3[$r][1] } else { "__________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t8q3.Cell($r + 1, 2) $ansTxt 10.2 $ansBld 1 $bg $ansCol
    }

    P "Activity 4 · Quick Safety Check:" 11 1 0 0 6 3 $NAVY | Out-Null
    AnsBlock @(
        @("Why should you never go to unknown websites?", "Unknown websites may be fraud or contain dangerous computer viruses.", 2)
    ) $NAVY 5.5
    P "CHAPTER 5 MASTERY BADGE: You are now a Safe Internet Explorer!" 11 1 0 1 6 4 $NAVY | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 9: CH 5 FUN ZONE 1 - TRACE & COLOR (CONNECTED GLOBE, EMAIL & SEARCH)
    # =========================================================================
    Banner "CHAPTER 5 · FUN ZONE 1: CONNECT THE DOTS, TRACE & COLOR — MY INTERNET WORLD" $NAVY
    Concept "Free-Time Creative Activity: Connect the dots (1 to 15), trace the dotted outlines with your pencil, and color the pictures neatly!" $NAVY_L $NAVY

    P "Activity 1 · Connect Dots 1 to 15, Trace & Color the Computer and Connected Globe:" 10.8 1 0 0 4 2 $NAVY | Out-Null
    Img $funCh5Globe 335

    P "Activity 2 · Trace & Color the Internet Tools (Email & Search Engine) and Write Their Names:" 10.8 1 0 0 5 2 $NAVY | Out-Null
    Img $funCh5Mini 280

    $t9f = Tbl 1 2 @(0.50, 0.50) $NAVY 6
    if ($isKey) {
        CellTxt $t9f.Cell(1, 1) "Left Picture: EMAIL (Sending mail worldwide)" 10.2 1 1 $NAVY_L $RED_K
        CellTxt $t9f.Cell(1, 2) "Right Picture: SEARCH ENGINE (Searching online)" 10.2 1 1 $NAVY_L $RED_K
    } else {
        CellTxt $t9f.Cell(1, 1) "Left Picture Name:`n_________________________" 10.3 1 1 $NAVY_L $DARK
        CellTxt $t9f.Cell(1, 2) "Right Picture Name:`n_________________________" 10.3 1 1 $NAVY_L $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 10: CH 5 FUN ZONE 2 - TRACE & COLOR (ONLINE SAFETY & CLOUD LAPTOP)
    # =========================================================================
    Banner "CHAPTER 5 · FUN ZONE 2: TRACE & COLOR — ONLINE SAFETY SHIELD & CLOUD EXPLORER" $NAVY
    Concept "Free-Time Creative Activity: Trace the dotted lines to complete the Online Safety Shield (Lesson 5.5) and Download/Upload Cloud (Lesson 5.3), then color!" $NAVY_L $NAVY

    P "Activity 1 · Trace the Dotted Lines & Color Both Pictures:" 10.8 1 0 0 5 4 $NAVY | Out-Null
    Img $funCh5Safety 445

    P "Activity 2 · Color Guide & Safety Promise Box:" 10.8 1 0 0 6 4 $NAVY | Out-Null
    $t10f = Tbl 3 2 @(0.36, 0.64) $NAVY 6.5
    CellTxt $t10f.Cell(1, 1) "1. Safety Shield & Padlock:" 10.2 1 0 $NAVY_L $DARK
    CellTxt $t10f.Cell(1, 2) "Color the Shield BLUE and the Padlock GOLD / YELLOW." 10.2 0 0 (Rgb 255 255 255) $DARK
    CellTxt $t10f.Cell(2, 1) "2. Cloud & Laptop Arrows:" 10.2 1 0 $NAVY_L $DARK
    CellTxt $t10f.Cell(2, 2) "Color Download Arrow (down) GREEN and Upload Arrow (up) ORANGE." 10.2 0 0 (Rgb 255 255 255) $DARK
    CellTxt $t10f.Cell(3, 1) "3. Write 1 Online Safety Rule:" 10.2 1 0 $NAVY_L $DARK
    if ($isKey) {
        CellTxt $t10f.Cell(3, 2) "Do not visit unknown websites or share personal details with strangers!" 10.2 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $t10f.Cell(3, 2) "Line 1: _______________________________________________`nLine 2: _______________________________________________" 10.2 0 0 (Rgb 255 255 255) $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 11: CH 6 LESSON 1 - WHAT IS A ROBOT & PARTS OF A ROBOT (TB Pg 59-61)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 1: WHAT IS A ROBOT & PARTS OF A ROBOT (Textbook Pages 59-61)" $PURPLE
    Concept "One-Line Concept: A Robot is a man-made machine created by scientists in factories that can do things automatically and help humans!" $PURP_L $PURPLE
    ImgConceptSplit $imgParts 150 "How Are Robots Made? (Pages 60-61):" "• Created by scientists & produced in factories.`n• Important items needed to make a Robot:`n  1. Plastic    2. Metal      3. Wires`n  4. Cameras  5. Speakers  6. Connectors" $PURP_L $PURPLE

    P "6.2 Six Important Parts / Items Needed to Make a Robot:" 11 1 0 0 4 2.5 $PURPLE | Out-Null
    $rpT = Tbl 2 3 @(0.33, 0.33, 0.34) $PURPLE 4.5
    CellTxt $rpT.Cell(1, 1) "1. Plastic" 10.2 1 1 $PURP_L $DARK
    CellTxt $rpT.Cell(1, 2) "2. Metal" 10.2 1 1 $PURP_L $DARK
    CellTxt $rpT.Cell(1, 3) "3. Wires" 10.2 1 1 $PURP_L $DARK
    CellTxt $rpT.Cell(2, 1) "4. Cameras" 10.2 1 1 (Rgb 255 255 255) $DARK
    CellTxt $rpT.Cell(2, 2) "5. Speakers" 10.2 1 1 (Rgb 255 255 255) $DARK
    CellTxt $rpT.Cell(2, 3) "6. Connectors" 10.2 1 1 (Rgb 255 255 255) $DARK

    P "Activity 1 · Fill in the Blanks with the Word Bank:" 11 1 0 0 5 2.5 $PURPLE | Out-Null
    P "Word Bank:   man-made   •   automatically   •   scientists   •   factories   •   helpful" 10.3 1 1 0 0 3.5 $NAVY | Out-Null
    $p9a1 = @(
        @("1. A Robot is a ___________________________ machine.", "man-made"),
        @("2. Robots can do things ___________________________ without getting tired.", "automatically"),
        @("3. Robots are machines created by ___________________________.", "scientists"),
        @("4. Robots are produced in ___________________________.", "factories"),
        @("5. Robots are very ___________________________ to us.", "helpful")
    )
    foreach ($x in $p9a1) {
        if ($isKey) { P "$($x[0])   [$($x[1])]" 10.2 0 0 0 0 4 $RED_K | Out-Null }
        else        { P $x[0] 10.2 0 0 0 0 4.5 $DARK | Out-Null }
    }

    P "Activity 2 · Tick [ ✔ ] the Items Needed to Make a Robot (Cross [ ✘ ] if Not):" 11 1 0 0 4 2.5 $PURPLE | Out-Null
    $t11c = Tbl 1 4 @(0.25, 0.25, 0.25, 0.25) $PURPLE 4.5
    $chkItems = @(
        @("[    ] Metal & Plastic", "Metal & Plastic (✔)"),
        @("[    ] Banana & Apple", "Banana & Apple (✘)"),
        @("[    ] Wires & Connectors", "Wires & Connectors (✔)"),
        @("[    ] Cameras & Speakers", "Cameras & Speakers (✔)")
    )
    for ($c = 0; $c -lt 4; $c++) {
        $txt = if ($isKey) { $chkItems[$c][1] } else { $chkItems[$c][0] }
        $col = if ($isKey) { $RED_K } else { $DARK }
        $bld = if ($isKey) { 1 } else { 0 }
        CellTxt $t11c.Cell(1, $c + 1) $txt 9.8 $bld 1 (Rgb 255 255 255) $col
    }

    P "Activity 3 · Answer in Complete Sentences:" 11 1 0 0 5 2.5 $PURPLE | Out-Null
    AnsBlock @(
        @("1. What is a Robot?", "A Robot is a man-made machine that can do things automatically.", 2),
        @("2. Where are robots made, and name any four items used to build them.", "Robots are made in factories using plastic, metal, wires, cameras, speakers, and connectors.", 2)
    ) $PURPLE 4.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 12: CH 6 LESSON 2 - HOW ARE ROBOTS USEFUL? (TB Pg 61-62)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 2: HOW ARE ROBOTS USEFUL? (Textbook Pages 61-62)" $PURPLE
    Concept "One-Line Concept: Robots never get tired or bored! They lift heavy loads, clean big factories, assist doctors in operations, and explore space!" $PURP_L $PURPLE
    ImgConceptSplit $imgUses 150 "Four Ways Robots Help Humans (Pages 61-62):" "1. Lift Heavy Loads: Lift heavy cars & parts.`n2. Clean Big Areas: Clean large factory floors.`n3. Doctor's Assistant: Help in operations.`n4. Space Travel: Collect info on other planets." $PURP_L $PURPLE

    P "Activity 1 · Match the Robot Helper to Its Workplace:" 11 1 0 0 4 2.5 $PURPLE | Out-Null
    $m10 = Tbl 5 3 @(0.34, 0.46, 0.20) $PURPLE 4.5
    CellTxt $m10.Cell(1, 1) "Robot Helper" 10.2 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $m10.Cell(1, 2) "Workplace / Job" 10.2 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $m10.Cell(1, 3) "Match" 10.2 1 1 $PURPLE (Rgb 255 255 255)
    $m10R = @(
        @("1. Lifting heavy car",       "a) Hospital (helping a doctor)",          "1 -> c"),
        @("2. Cleaning huge floors",    "b) Space & other planets",                "2 -> d"),
        @("3. Surgical assistant",      "c) Car factory assembly line",            "3 -> a"),
        @("4. Space Rover",             "d) Big factory cleaning job",             "4 -> b")
    )
    for ($r = 0; $r -lt 4; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $m10.Cell($r + 2, 1) $m10R[$r][0] 10 1 0 $bg $DARK
        CellTxt $m10.Cell($r + 2, 2) $m10R[$r][1] 10 0 0 $bg $DARK
        $m10Txt = if ($isKey) { $m10R[$r][2] } else { "[       ]" }
        $m10Col = if ($isKey) { $RED_K } else { $DARK }
        CellTxt $m10.Cell($r + 2, 3) $m10Txt 10 1 1 $bg $m10Col
    }

    P "Activity 2 · Write [ T ] for True or [ F ] for False:" 11 1 0 0 5 2.5 $PURPLE | Out-Null
    $p10a2 = @(
        @("1. Robots get bored very quickly when doing factory work.", "F"),
        @("2. Robots can work as a doctor's assistant during operations.", "T"),
        @("3. Robots can lift very heavy loads that humans cannot lift alone.", "T"),
        @("4. Robots have never been sent outside Earth into space.", "F")
    )
    foreach ($x in $p10a2) {
        if ($isKey) { P "[ $($x[1]) ]  $($x[0])" 10.2 1 0 0 0 3.5 $RED_K | Out-Null }
        else        { P "[     ]  $($x[0])" 10.2 0 0 0 0 3.5 $DARK | Out-Null }
    }

    P "Activity 3 · Answer in Complete Sentences (Spacious Writing Lines):" 11 1 0 0 4 2.5 $PURPLE | Out-Null
    AnsBlock @(
        @("1. How are Robots useful to Doctors?", "Robots work as a doctor's assistant and perform operations perfectly.", 2),
        @("2. How are Robots useful to Space Scientists?", "Robots are sent out of Earth to collect information about space, other planets, and satellites.", 2),
        @("3. Why can robots work much longer than humans?", "Robots do not get tired or bored like humans.", 2)
    ) $PURPLE 4
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 13: CH 6 LESSON 3 - DRAWBACKS OF USING ROBOTS (TB Pg 63)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 3: DRAWBACKS OF USING ROBOTS (Textbook Page 63)" $PURPLE
    Concept "One-Line Concept: Although robots are very helpful, they have four drawbacks: they are expensive, have no emotion, can make humans lazy, and can get stuck!" $PURP_L $PURPLE
    ImgConceptSplit $imgDraw 175 "Four Drawbacks of Robots (Page 63):" "1. They are expensive.`n2. They have no emotion.`n3. They can make humans lazy.`n4. They can get stuck in machine problems." $RED_L $RED_H

    P "Activity 1 · Sorting Factory: Write USEFUL or DRAWBACK:" 11 1 0 0 6 4 $PURPLE | Out-Null
    $t11a = Tbl 6 2 @(0.67, 0.33) $PURPLE 6.5
    $p11a1 = @(
        @("1. Robots can lift very heavy car parts without getting tired:", "USEFUL"),
        @("2. Robots cost a lot of money to build and repair:", "DRAWBACK"),
        @("3. Robots have no feelings or emotions:", "DRAWBACK"),
        @("4. Robots can explore dangerous planets in space:", "USEFUL"),
        @("5. Robots can make people lazy if they do all our chores:", "DRAWBACK"),
        @("6. Robots can get stuck if there is a machine problem:", "DRAWBACK")
    )
    for ($r = 0; $r -lt 6; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t11a.Cell($r + 1, 1) $p11a1[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p11a1[$r][1] } else { "__________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t11a.Cell($r + 1, 2) $ansTxt 10.2 $ansBld 1 $bg $ansCol
    }

    P "Activity 2 · Circle the Best Answer:" 11 1 0 0 6 4 $PURPLE | Out-Null
    $mc11 = @(
        @("1. Can a robot feel happy or sad like a human?   a) Yes, always   b) No, robots have no emotion", "b) No, robots have no emotion"),
        @("2. What can happen if a robot has a machine problem?   a) It can get stuck   b) It grows taller", "a) It can get stuck"),
        @("3. Why can't everyone buy a robot at home?   a) They are expensive   b) They are made of paper", "a) They are expensive")
    )
    foreach ($x in $mc11) {
        P $x[0] 10.2 0 0 0 2 5 $DARK | Out-Null
        if ($isKey) { P "   Answer: $($x[1])" 9.8 1 0 0 0 4 $RED_K | Out-Null }
    }

    P "Activity 3 · Think & Write in Complete Sentences:" 11 1 0 0 6 4 $PURPLE | Out-Null
    AnsBlock @(
        @("1. Write any two drawbacks of Robots.", "1) Robots are expensive.  2) They have no emotion / can make humans lazy / can get stuck.", 2),
        @("2. Why is it good for humans to still do exercise and chores ourselves?", "So we stay active, healthy, and do not become lazy.", 2)
    ) $PURPLE 5.5
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 14: CH 6 LESSON 4 - INTERESTING ROBOTS OF THE WORLD (TB Pg 63)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 4: A FEW INTERESTING ROBOTS OF THE WORLD (Textbook Page 63)" $PURPLE
    Concept "One-Line Concept: From tiny Nanorobots inside the body to Chill-tolerant robots in Antarctica, Robot Waiters, and Factory Robots — robots work everywhere!" $PURP_L $PURPLE
    Img $imgAmazing 215

    $wT = Tbl 5 2 @(0.30, 0.70) $PURPLE 5
    CellTxt $wT.Cell(1, 1) "Interesting Robot" 10.2 1 1 $PURPLE (Rgb 255 255 255)
    CellTxt $wT.Cell(1, 2) "Where It Works & What It Does" 10.2 1 1 $PURPLE (Rgb 255 255 255)
    $wR = @(
        @("1. Nanorobots", "Very small robots sent inside human/animal bodies to inspect internal working."),
        @("2. Chill-Tolerant Robots", "Sent to freezing Ice belts (Antarctica / Arctic) to collect information."),
        @("3. Robot Waiters", "Serve food to customers in some hotels and restaurants."),
        @("4. Factory Robots", "Work on factory assembly lines to build items quickly and neatly.")
    )
    for ($r = 0; $r -lt 4; $r++) {
        $bg = if ($r % 2 -eq 0) { $PURP_L } else { (Rgb 255 255 255) }
        CellTxt $wT.Cell($r + 2, 1) $wR[$r][0] 10.2 1 0 $bg $DARK
        CellTxt $wT.Cell($r + 2, 2) $wR[$r][1] 10.2 0 0 $bg $DARK
    }

    P "Activity 1 · Who Am I? Guess the Interesting Robot:" 11 1 0 0 5 3 $PURPLE | Out-Null
    $t14w = Tbl 4 2 @(0.66, 0.34) $PURPLE 5.5
    $p12a1 = @(
        @("1. I am tiny and can go inside a human body to check how it works:", "Nanorobot"),
        @("2. I work in freezing Antarctica and the Arctic region to collect info:", "Chill-tolerant robot"),
        @("3. I carry trays and serve food to guests in hotels:", "Robot waiter"),
        @("4. I work as a helper on big factory machines:", "Factory robot")
    )
    for ($r = 0; $r -lt 4; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t14w.Cell($r + 1, 1) $p12a1[$r][0] 10.2 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p12a1[$r][1] } else { "__________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t14w.Cell($r + 1, 2) $ansTxt 10.2 $ansBld 1 $bg $ansCol
    }

    P "Activity 2 · Creative Inventor Corner: Design & Name Your Own Helpful Robot!" 11 1 0 0 5 3 $PURPLE | Out-Null
    $box12 = Tbl 2 1 @(1.0) $GOLD_B 6
    CellTxt $box12.Cell(1, 1) "MY DREAM ROBOT DESIGN & DESCRIPTION BOX" 10.3 1 1 $GOLD_L $DARK
    if ($isKey) {
        CellTxt $box12.Cell(2, 1) "Sample Answer: Name — StudyBuddy Bot. Parts: Metal, Plastic, Camera, Speaker. Job: Helps organize my school books and reminds me to finish homework on time!" 10.2 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $box12.Cell(2, 1) "Robot Name: ___________________________    Parts Used: ___________________________________`n`n[ Draw your robot in this space or describe what helpful job it will do for school or home! ]`n`nLine 1: __________________________________________________________________________________`nLine 2: __________________________________________________________________________________" 10.2 0 0 (Rgb 255 255 255) $GRAY
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 15: CH 6 LESSON 5 - OFFICIAL TEXTBOOK EXERCISE (TB Pg 64)
    # =========================================================================
    Banner "CHAPTER 6 · LESSON 5: CHAPTER 6 OFFICIAL TEXTBOOK EXERCISE (Textbook Page 64)" $PURPLE
    Concept "Chapter 6 Milestone: Solve all official Textbook Exercise questions from Page 64 to earn your Chapter 6 Robot Inventor Badge!" $PURP_L $PURPLE

    P "Q1 · State True or False (Textbook Page 64):" 11 1 0 0 6 4 $PURPLE | Out-Null
    $t13q1 = Tbl 5 2 @(0.75, 0.25) $PURPLE 6.5
    $p13q1 = @(
        @("i.   Robots have emotions.", "False"),
        @("ii.  Robots are more efficient than humans.", "True"),
        @("iii. Robots may get stuck while working.", "True"),
        @("iv.  Robots are man-made.", "True"),
        @("v.   Robots can grow like humans.", "False")
    )
    for ($r = 0; $r -lt 5; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t13q1.Cell($r + 1, 1) $p13q1[$r][0] 10.3 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p13q1[$r][1] } else { "[          ]" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t13q1.Cell($r + 1, 2) $ansTxt 10.3 $ansBld 1 $bg $ansCol
    }

    P "Q2 · Answer the Following Questions (Textbook Page 64):" 11 1 0 0 8 4 $PURPLE | Out-Null
    AnsBlock @(
        @("i. Name two items needed to make a Robot.", "Plastic, Metal (or Wires, Cameras, Speakers, Connectors).", 2),
        @("ii. Write two drawbacks of Robots.", "1) They are expensive.  2) They have no emotion (or make humans lazy / can get stuck).", 2),
        @("iii. How are Robots useful to Doctors?", "Robots work as a doctor's assistant and perform operations perfectly (and nanorobots inspect inside the body).", 2),
        @("iv. How are Robots useful to Space Scientists?", "Robots are sent out of Earth to collect information about space, other planets, and satellites.", 2),
        @("v. How do you think Robots can be of help to humans?", "Robots lift heavy loads, clean big factories, assist doctors, serve food, and work without getting tired.", 2)
    ) $PURPLE 6
    P "CHAPTER 6 MASTERY BADGE: You are now a Junior Robot Scientist!" 11 1 0 1 7 5 $PURPLE | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 16: CH 6 FUN ZONE 1 - CONNECT THE DOTS & TRACE FRIENDLY ROBOT
    # =========================================================================
    Banner "CHAPTER 6 · FUN ZONE 1: CONNECT THE DOTS & TRACE — BUILD YOUR FRIENDLY ROBOT" $PURPLE
    Concept "Free-Time Creative Activity: Connect dots 1 to 20 around the Robot, trace every dotted part (Camera eyes, Speakers, Wires, Connectors), and color!" $PURP_L $PURPLE

    P "Activity 1 · Connect Dots 1 to 20, Trace All Dotted Parts & Color Your Robot:" 10.8 1 0 0 5 3 $PURPLE | Out-Null
    Img $funCh6Robot 445

    P "Activity 2 · Robot Color Guide & Name Tag:" 10.8 1 0 0 5 3 $PURPLE | Out-Null
    $t16f = Tbl 2 2 @(0.50, 0.50) $PURPLE 7
    CellTxt $t16f.Cell(1, 1) "• Head & Body (Metal): Silver / Light Grey`n• Camera Eyes: Bright Blue" 10 0 0 $PURP_L $DARK
    CellTxt $t16f.Cell(1, 2) "• Ear Speakers & Chest Panel: Orange / Yellow`n• Arms, Connectors & Boots: Red / Green" 10 0 0 $PURP_L $DARK
    if ($isKey) {
        CellTxt $t16f.Cell(2, 1) "Sample Robot Name: RoboHelper 2000" 10.2 1 0 (Rgb 255 255 255) $RED_K
        CellTxt $t16f.Cell(2, 2) "One Robot Part I Traced: Camera Eyes / Speakers / Wires" 10.2 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $t16f.Cell(2, 1) "My Robot's Name:`n_____________________________" 10.2 1 0 (Rgb 255 255 255) $DARK
        CellTxt $t16f.Cell(2, 2) "One Robot Part I Traced:`n_____________________________" 10.2 1 0 (Rgb 255 255 255) $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 17: CH 6 FUN ZONE 2 - 2x2 GRID AMAZING ROBOTS TRACE & COLOR
    # =========================================================================
    Banner "CHAPTER 6 · FUN ZONE 2: TRACE & COLOR — AMAZING ROBOTS OF THE WORLD (2x2 GRID)" $PURPLE
    Concept "Free-Time Creative Activity: Trace the dotted lines of all 4 amazing robots (Lessons 6.3 & 6.5), color each box neatly, and label each robot below!" $PURP_L $PURPLE

    P "Activity 1 · Trace & Color All 4 World Robots in the 2x2 Grid:" 10.8 1 0 0 4 3 $PURPLE | Out-Null
    Img $funCh6Grid 470

    P "Activity 2 · Write the Name & Job of Each Robot from the 2x2 Grid:" 10.8 1 0 0 6 3 $PURPLE | Out-Null
    $t17f = Tbl 2 2 @(0.50, 0.50) $PURPLE 7.5
    if ($isKey) {
        CellTxt $t17f.Cell(1, 1) "1. Top-Left: Space Rover Robot (Explores space & planets)" 10.2 1 0 $PURP_L $RED_K
        CellTxt $t17f.Cell(1, 2) "2. Top-Right: Robot Waiter (Serves food in hotels)" 10.2 1 0 $PURP_L $RED_K
        CellTxt $t17f.Cell(2, 1) "3. Bottom-Left: Cleaning & Factory Robot (Cleans & builds)" 10.2 1 0 (Rgb 255 255 255) $RED_K
        CellTxt $t17f.Cell(2, 2) "4. Bottom-Right: Doctor's Helper Robot (Assists in hospital)" 10.2 1 0 (Rgb 255 255 255) $RED_K
    } else {
        CellTxt $t17f.Cell(1, 1) "1. Top-Left Name: __________________________`n    Job: ___________________________________" 10.2 1 0 $PURP_L $DARK
        CellTxt $t17f.Cell(1, 2) "2. Top-Right Name: _________________________`n    Job: ___________________________________" 10.2 1 0 $PURP_L $DARK
        CellTxt $t17f.Cell(2, 1) "3. Bottom-Left Name: _______________________`n    Job: ___________________________________" 10.2 1 0 (Rgb 255 255 255) $DARK
        CellTxt $t17f.Cell(2, 2) "4. Bottom-Right Name: ______________________`n    Job: ___________________________________" 10.2 1 0 (Rgb 255 255 255) $DARK
    }
    P "" 2 0 0 0 0 0 | Out-Null
    TeacherCheck
    PageBreak

    # =========================================================================
    # PAGE 18: TERM 3 GRAND REVIEW ASSESSMENT & CERTIFICATE
    # =========================================================================
    Banner "TERM 3 GRAND REVIEW ASSESSMENT & JUNIOR IT CERTIFICATE (Chapters 5 & 6)" $GREEN
    Concept "Congratulations on completing both chapters! Answer these 10 Grand Review questions and complete the Digital Citizen Pledge!" $GRN_L $GREEN

    P "SECTION A · Grand Review Quick Quiz (10 x 1 = 10 Marks):" 11 1 0 0 5 3 $GREEN | Out-Null
    $t14q = Tbl 10 2 @(0.66, 0.34) $GREEN 4.5
    $p14q = @(
        @("1. A network of millions of computers around the world is called the:", "Internet"),
        @("2. Buying and selling items over the Internet is called:", "E-Commerce"),
        @("3. The first page that opens when you open a Website is the:", "Home Page"),
        @("4. Full form of WWW is:", "World Wide Web"),
        @("5. Saving a file from the Internet onto your computer is called:", "Downloading"),
        @("6. Software that protects your computer from viruses is called:", "Antivirus"),
        @("7. A man-made machine that works automatically is called a:", "Robot"),
        @("8. Name one material used to build a Robot (Plastic / Metal / ________):", "Wires / Cameras"),
        @("9. Tiny robots sent inside the human body are called:", "Nanorobots"),
        @("10. Robots sent to icy Antarctica or Arctic regions are called:", "Chill-tolerant robots")
    )
    for ($r = 0; $r -lt 10; $r++) {
        $bg = if ($r % 2 -eq 0) { (Rgb 255 255 255) } else { $ROW_A }
        CellTxt $t14q.Cell($r + 1, 1) $p14q[$r][0] 10 0 0 $bg $DARK
        $ansTxt = if ($isKey) { $p14q[$r][1] } else { "__________________" }
        $ansCol = if ($isKey) { $RED_K } else { $DARK }
        $ansBld = if ($isKey) { 1 } else { 0 }
        CellTxt $t14q.Cell($r + 1, 2) $ansTxt 10 $ansBld 1 $bg $ansCol
    }

    P "" 2 0 0 0 0 0 | Out-Null
    Concept ("JUNIOR DIGITAL CITIZEN PLEDGE:`n" +
             "'I promise to use the Internet safely under my parents' and teachers' guidance, protect my personal details, avoid strangers online, and keep learning about amazing technology and robots!'`n" +
             "Student's Signature: _____________________________________        Date: ___________________") $NAVY_L $NAVY

    P "SECTION B · Teacher Evaluation & Marks Rubric (100 Marks):" 11 1 0 0 5 3 $GREEN | Out-Null
    $rub = Tbl 5 4 @(0.42, 0.16, 0.18, 0.24) $GREEN 4.5
    $rubH = @("Assessment Area", "Max Marks", "Marks Obtained", "Remarks")
    for ($c = 1; $c -le 4; $c++) { CellTxt $rub.Cell(1, $c) $rubH[$c - 1] 10 1 1 $GREEN (Rgb 255 255 255) }
    $rubR = @(
        @("1. Chapter 5: The Internet & Safety", "35", "______", "Great understanding"),
        @("2. Chapter 6: Amazing Robots", "35", "______", "Creative thinker"),
        @("3. Workbook Neatness & Completion", "20", "______", "Neat work"),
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
               "SINGAPORE SCHOOL KINDERLAND • PRIMARY 2 IT DEPARTMENT`n" +
               "This certificate proudly honours: ____________________________________________________`n" +
               "for completing all 18 pages of the Term 3 IT Study Workbook (Chapter 5: The Internet & Chapter 6: Amazing Robots)!`n" +
               "Teacher's Sign: __________________   Head of Dept: __________________   Date: __________"
    CellTxt $cert.Cell(1, 1) $certTxt 9.8 1 1 $GOLD_L $DARK

    $baseName = if ($isKey) { "P2_IT_Term3_Comprehensive_Workbook_Answer_Key_18Pages" } else { "P2_IT_Term3_Comprehensive_Workbook_18Pages" }
    $docxPath = Join-Path $outDir "$baseName.docx"
    $pdfPath  = Join-Path $outDir "$baseName.pdf"
    foreach ($p in @($docxPath, $pdfPath)) {
        if (Test-Path $p) {
            try { $fs = [System.IO.File]::Open($p, 'Open', 'ReadWrite', 'None'); $fs.Close() }
            catch { $baseName = "${baseName}_v2"; $docxPath = Join-Path $outDir "$baseName.docx"; $pdfPath = Join-Path $outDir "$baseName.pdf"; break }
        }
    }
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
