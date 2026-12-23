$ErrorActionPreference = "Stop"

$logoPath = "C:\Users\CS\.gemini\antigravity\brain\08125400-0bbe-4206-95f4-413793772330\scratch\logo.png"
$outDir   = "D:\School 26-27\07 - Secondary 2 (Sec 2)\SA1 Exam Papers (Part 1 & Part 2 - 35+35=70 Marks)"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function New-BaseExamDoc($partLabel, $isAnswerKey) {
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

    function script:Add-Para($text, $size = 11.5, $bold = 0, $underline = 0, $align = 0, $spaceBefore = 0, $spaceAfter = 6, $color = 0) {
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
    Add-Para "Semestral Assessment 1" 15 0 0 1 0 8 | Out-Null
    Add-Para "Secondary 2" 14 1 0 1 0 8 | Out-Null
    Add-Para "Computer Science" 14 0 0 1 0 2 | Out-Null
    $subTitle = if ($isAnswerKey) { "$partLabel — Answer Key" } else { $partLabel }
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
    Add-Para "$([char]0x2022) Start answering the questions on time." 12 0 0 0 0 3 | Out-Null
    Add-Para "$([char]0x2022) Follow all instructions carefully." 12 0 0 0 0 3 | Out-Null
    Add-Para "$([char]0x2022) Answer all questions." 12 0 0 0 0 18 | Out-Null

    # Marks Table (Total 35 = Part 1/2 30 + HW 5)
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

    # Header & Footer for pages 2+
    $hdr = $sec.Headers.Item(1)
    $hdrTable = $hdr.Range.Tables.Add($hdr.Range, 1, 3)
    $hdrTable.Borders.Enable = 0
    $hdrTable.PreferredWidthType = 3
    $hdrTable.PreferredWidth = $usableWidth
    $hdrTable.Columns.Item(1).Width = $usableWidth * 0.25
    $hdrTable.Columns.Item(2).Width = $usableWidth * 0.50
    $hdrTable.Columns.Item(3).Width = $usableWidth * 0.25

    $hdrTable.Cell(1, 1).Range.Text = "Sec 2"
    $hdrTable.Cell(1, 1).Range.Font.Name = "Times New Roman"; $hdrTable.Cell(1, 1).Range.Font.Size = 10.5
    $hdrTable.Cell(1, 2).Range.Text = "Computer Science ($partLabel)"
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
    $endRange = $doc.Content
    $endRange.Collapse(0)
    $endRange.InsertBreak(7)

    return @{ Doc = $doc; UsableWidth = $usableWidth }
}

function Add-MCQ($qText, $opts, $ansIdx = -1, $isKey = $false) {
    $pq = Add-Para $qText 11 1 0 0 5 2
    $pq.KeepWithNext = -1
    $labels = @("i.", "ii.", "iii.", "iv.")
    for ($k = 0; $k -lt 4; $k++) {
        $txt = "    $($labels[$k])  $($opts[$k])"
        $sa = if ($k -eq 3) { 4 } else { 1.5 }
        if ($isKey -and $k -eq $ansIdx) {
            $po = Add-Para "$txt   [CORRECT]" 10.5 1 0 0 0 $sa 8388608
        } else {
            $po = Add-Para $txt 10.5 0 0 0 0 $sa
        }
        if ($k -lt 3) { $po.KeepWithNext = -1 }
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
    # 1. PART 1 (Question Paper & Answer Key)
    # ==========================================================
    foreach ($isKey in @($false, $true)) {
        $ctx = New-BaseExamDoc "Part 1" $isKey
        $doc = $ctx.Doc
        $uw  = $ctx.UsableWidth

        Add-Para "Section A: Multiple Choice Questions (10 x 1 = 10 marks)" 12 1 1 0 4 4 | Out-Null
        Add-Para "For questions 1-10, four options are given. Circle the correct option i, ii, iii or iv." 11 0 0 0 0 6 | Out-Null

        Add-MCQ "1. What is the typical size of the Payload inside a data packet?" @("1 bit to 8 bits", "1 KB to 1.5 KB", "10 MB to 50 MB", "1 GB to 2 GB") 1 $isKey
        Add-MCQ "2. Which item in the Packet Trailer signals that the packet is complete?" @("Packet sequence number", "Destination IP address", "End-of-packet marker", "Source IP address") 2 $isKey
        Add-MCQ "3. Which of the following is an example of Simplex data transmission?" @("Keyboard to CPU", "Walkie-talkie (Push-to-Talk)", "Telephone call", "Video conferencing") 0 $isKey
        Add-MCQ "4. How does data travel in Half-Duplex transmission?" @("In one direction only", "In both directions simultaneously", "In both directions, one direction at a time", "Only along parallel ribbon cables") 2 $isKey
        Add-MCQ "5. Which transmission method is commonly used for internal computer buses and older IDE ribbon cables?" @("Serial transmission", "Parallel transmission", "USB transmission", "Fibre optic transmission") 1 $isKey
        Add-MCQ "6. What are the two data wires inside a standard 4-wire USB cable called?" @("+5V and Ground", "Tx and Rx", "Data+ and Data-", "Odd and Even") 2 $isKey
        Add-MCQ "7. What is the maximum length of a standard USB cable without an active booster?" @("About 1 meter", "About 5 meters", "About 50 meters", "About 100 meters") 1 $isKey
        Add-MCQ "8. Using Odd Parity, what parity bit must be added to the 7-bit data _ 0 1 1 1 0 0 0?" @("0", "1", "3", "7") 0 $isKey
        Add-MCQ "9. Which error detection method calculates a numerical summary value using an agreed algorithm and sends it at the end of a data block?" @("Echo Check", "Checksum", "Check Digit", "Parity Bit") 1 $isKey
        Add-MCQ "10. In encryption, what is the original, readable message before encryption called?" @("Ciphertext", "Plaintext", "Encryption Key", "Algorithm") 1 $isKey

        Add-Para "Section B: True or False (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        $tfItems = @(
            @("1. In packet switching, if one packet is corrupted, the entire file must always be resent.", "False"),
            @("2. Broadband Internet connections and video conferencing use Full-Duplex transmission.", "True"),
            @("3. Parallel data transmission is cheaper than Serial transmission because it uses fewer wires.", "False"),
            @("4. A 2D parity block locates a single corrupted bit at the intersection of the faulty row and column.", "True"),
            @("5. Modern symmetric encryption systems use 256-bit keys to make guessing nearly impossible.", "True")
        )
        foreach ($item in $tfItems) {
            if ($isKey) {
                Add-Para "$($item[0])  [Answer: $($item[1])]" 11 0 0 0 2 4 8388608 | Out-Null
            } else {
                Add-Para "$($item[0])  [________]" 11 0 0 0 2 5 | Out-Null
            }
        }

        Add-Para "Section C: Fill in the Blanks (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        Add-Para "Use the word bank:   [  routers   |   differential   |   eavesdroppers   |   driver   |   Simplex  ]" 11 1 0 0 0 6 | Out-Null
        $fitb = @(
            @("1. During packet switching, each packet travels independently across the network via ______________________.", "routers"),
            @("2. In ______________________ mode, data travels in one direction only and cannot return on the same channel.", "Simplex"),
            @("3. USB data wires (Data+ and Data-) use ______________________ signaling to cancel noise.", "differential"),
            @("4. When a USB device is plugged in, the OS loads the appropriate device ______________________ and assigns an address.", "driver"),
            @("5. Hackers who intercept data sent over the internet or Wi-Fi are called ______________________.", "eavesdroppers")
        )
        foreach ($item in $fitb) {
            Add-Para $item[0] 11 0 0 0 2 4 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 10.5 1 0 0 0 4 8388608 | Out-Null }
        }

        Add-Para "Section D: Short Answer Questions (10 marks)" 12 1 1 0 10 6 | Out-Null

        Add-Para "1. Describe three key steps in how Packet Switching transmits a file across a network. (3 marks)" 11 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - The original file is split into numbered packets; each packet travels independently via routers." 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Packets may take different routes and arrive out of order." 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - The receiver checks for errors (checksum), reassembles packets using sequence numbers, and requests retransmission of any missing/corrupted packet." 10.5 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  3) ________________________________________________________________________________" 11 0 0 0 2 8 | Out-Null
        }

        Add-Para "2. State two disadvantages or limitations of USB technology. (2 marks)" 11 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Any two of: Standard cable length limited to ~5m without an active booster; slower than dedicated internal buses like PCIe; older USB 2.0 (480 Mbps) is slow compared to Gigabit networks." 10.5 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11 0 0 0 2 8 | Out-Null
        }

        Add-Para "3. Explain the three steps of how a Checksum detects errors during transmission. (3 marks)" 11 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Sender calculates a checksum from the data block using an agreed algorithm and sends it at the end of the block." 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Receiver recalculates the checksum from the received block using the exact same algorithm." 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Receiver compares both checksums: if they match, no error occurred; if they differ, retransmission is requested." 10.5 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  3) ________________________________________________________________________________" 11 0 0 0 2 8 | Out-Null
        }

        Add-Para "4. Name two types of human data-entry errors detected by check digits and give an example of each. (2 marks)" 11 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Any two of: Incorrect digit (5327 vs 5307), Transposition error (5037 vs 5307), Omitted/extra digit (537 vs 5307), Phonetic error (13 vs 30)." 10.5 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
        }

        $name = if ($isKey) { "Sec2_Computer_Science_SA1_Part_1_Answer_Key" } else { "Sec2_Computer_Science_SA1_Part_1_Question_Paper" }
        Save-DocAndPdf $doc $name
    }

    # ==========================================================
    # 2. PART 2 (Question Paper & Answer Key)
    # ==========================================================
    foreach ($isKey in @($false, $true)) {
        $ctx = New-BaseExamDoc "Part 2" $isKey
        $doc = $ctx.Doc
        $uw  = $ctx.UsableWidth

        Add-Para "Section A: Multiple Choice Questions (6 x 1 = 6 marks)" 12 1 1 0 4 4 | Out-Null
        Add-Para "For questions 1-6, four options are given. Circle the correct option i, ii, iii or iv." 11 0 0 0 0 6 | Out-Null

        Add-MCQ "1. What is the main purpose of breaking large files into data packets before transmission?" @("To increase file size", "To prevent network congestion and allow reliable transmission", "To convert serial data into parallel data", "To remove the need for routers") 1 $isKey
        Add-MCQ "2. Which term describes electromagnetic interference between adjacent wires in a parallel cable?" @("Bit skew", "Crosstalk", "Echo error", "Checksum") 1 $isKey
        Add-MCQ "3. Why are USB connections described as 'Plug and Play'?" @("They require external power supplies", "Devices are automatically detected and configured by the computer", "They only work with monitors and printers", "They use 8 parallel wires") 1 $isKey
        Add-MCQ "4. What is a key limitation of a simple single-byte parity check?" @("It cannot detect single-bit errors", "It misses even-numbered bit flips and cannot locate the faulty bit", "It can only check odd numbers", "It requires a check digit at the end") 1 $isKey
        Add-MCQ "5. When verifying a 13-digit ISBN, how do you confirm the ISBN is valid?" @("The total divided by 10 leaves a remainder of 1", "The total divided by 10 leaves a remainder of 0", "The total divided by 11 leaves a remainder of 10", "All digits are even numbers") 1 $isKey
        Add-MCQ "6. In Asymmetric Encryption, which key is used to lock (encrypt) a message?" @("The sender's Private Key", "The receiver's Public Key", "A shared 256-bit symmetric key", "The receiver's Private Key") 1 $isKey

        Add-Para "Section B: Parity Checking & 2D Parity Block (10 marks)" 12 1 1 0 10 4 | Out-Null
        Add-Para "1. Check each received 8-bit byte against its agreed parity rule and write 'No Error' or 'ERROR DETECTED'. (4 x 1 = 4 marks)" 11 1 0 0 2 6 | Out-Null

        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $pTbl = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 5, 3)
        $pTbl.Borders.Enable = 1
        $pTbl.Columns.Item(1).Width = $uw * 0.36
        $pTbl.Columns.Item(2).Width = $uw * 0.24
        $pTbl.Columns.Item(3).Width = $uw * 0.40

        $pHeaders = @("Received 8-Bit Byte", "Agreed Parity", "Result (No Error / ERROR DETECTED)")
        for ($c = 1; $c -le 3; $c++) {
            $cell = $pTbl.Cell(1, $c).Range
            $cell.Text = $pHeaders[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5; $cell.Font.Bold = 1
            $cell.ParagraphFormat.Alignment = 1
        }
        $pRows = @(
            @("1 1 1 0 1 1 0 1", "Even", "No Error (6 ones)"),
            @("0 1 0 0 1 1 1 1", "Even", "ERROR DETECTED (5 ones)"),
            @("1 1 0 1 1 0 1 1", "Odd",  "ERROR DETECTED (6 ones)"),
            @("1 1 1 0 0 0 1 1", "Odd",  "No Error (5 ones)")
        )
        for ($r = 0; $r -lt 4; $r++) {
            $pTbl.Cell($r + 2, 1).Range.Text = $pRows[$r][0]
            $pTbl.Cell($r + 2, 2).Range.Text = $pRows[$r][1]
            $pTbl.Cell($r + 2, 3).Range.Text = if ($isKey) { $pRows[$r][2] } else { "" }
            for ($c = 1; $c -le 3; $c++) {
                $cell = $pTbl.Cell($r + 2, $c).Range
                $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5
                $cell.ParagraphFormat.Alignment = 1
                if ($isKey -and $c -eq 3) { $cell.Font.Bold = 1; $cell.Font.Color = 8388608 }
            }
        }

        Add-Para "2. The parity block below was transmitted using Odd Parity. One bit was corrupted during transmission. (6 marks)" 11 1 0 0 10 6 | Out-Null

        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $bTbl = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 6, 9)
        $bTbl.Borders.Enable = 1
        $bTbl.Columns.Item(1).Width = $uw * 0.20
        for ($c = 2; $c -le 9; $c++) { $bTbl.Columns.Item($c).Width = $uw * 0.10 }

        $bHeaders = @("Row / Byte", "Parity Bit", "Bit 2", "Bit 3", "Bit 4", "Bit 5", "Bit 6", "Bit 7", "Bit 8")
        for ($c = 1; $c -le 9; $c++) {
            $cell = $bTbl.Cell(1, $c).Range
            $cell.Text = $bHeaders[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5; $cell.Font.Bold = 1
            $cell.ParagraphFormat.Alignment = 1
        }
        $bData = @(
            @("Byte 1",      "1","0","1","0","1","0","0","0"),
            @("Byte 2",      "0","1","1","1","0","0","1","0"),
            @("Byte 3",      "1","1","0","1","0","0","0","0"),
            @("Byte 4",      "0","0","1","1","1","0","0","0"),
            @("Parity Byte", "1","1","0","0","1","0","0","1")
        )
        for ($r = 0; $r -lt 5; $r++) {
            for ($c = 1; $c -le 9; $c++) {
                $cell = $bTbl.Cell($r + 2, $c).Range
                $cell.Text = $bData[$r][$c - 1]
                $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5
                if ($c -eq 1) { $cell.Font.Bold = 1 }
                $cell.ParagraphFormat.Alignment = 1
            }
        }

        if ($isKey) {
            Add-Para "  a) Faulty Row: Byte 2 — it has four 1-bits (even), breaking the Odd Parity rule. (2 marks)" 10.5 0 0 0 6 2 8388608 | Out-Null
            Add-Para "  b) Faulty Column: Bit 6 — it has zero 1-bits (even), breaking the Odd Parity rule. (2 marks)" 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  c) Corrupted Bit: Byte 2, Bit 6 (currently 0). Corrected Byte 2: 0 1 1 1 0 1 1 0. (2 marks)" 10.5 1 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  a) Identify the faulty Row (Byte) and explain why. (2 marks)" 11 0 0 0 6 2 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
            Add-Para "  b) Identify the faulty Column (Bit) and explain why. (2 marks)" 11 0 0 0 2 2 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
            Add-Para "  c) State the corrupted bit position and write the corrected byte. (2 marks)" 11 0 0 0 2 2 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
        }

        Add-Para "Section C: Modulo-11 Check Digit & Encryption (14 marks)" 12 1 1 0 10 4 | Out-Null

        Add-Para "1. Using the Modulo-11 method (weights 8 down to 2), calculate the 8th check digit for the 7-digit number: 4 1 5 6 7 1 0. Show all steps clearly. (5 marks)" 11 1 0 0 2 4 | Out-Null
        if ($isKey) {
            Add-Para "  Step 1 (Weighted sum): (8x4)+(7x1)+(6x5)+(5x6)+(4x7)+(3x1)+(2x0) = 32+7+30+30+28+3+0 = 130  (2 marks)" 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  Step 2 (Divide by 11): 130 / 11 = 11 remainder 9  (1 mark)" 10.5 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  Step 3 (Check digit & final code): 11 - 9 = 2  ->  Final 8-digit number: 4 1 5 6 7 1 0 2  (2 marks)" 10.5 1 0 0 0 8 8388608 | Out-Null
        } else {
            Add-Para "  Step 1 (Weighted sum): ____________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  Step 2 (Divide by 11): ____________________________________________________________" 11 0 0 0 2 6 | Out-Null
            Add-Para "  Step 3 (Check digit & final 8-digit number): ______________________________________" 11 0 0 0 2 8 | Out-Null
        }

        Add-Para "2. Shift Cipher & Key Risk (Symmetric Encryption): (4 marks)" 11 1 0 0 4 4 | Out-Null
        Add-Para "  a) A receiver receives the ciphertext J F O M Q encrypted with the key 2 1 3 1 2. Decrypt it back to plaintext by reversing each shift. (3 marks)" 11 0 0 0 0 4 | Out-Null
        if ($isKey) {
            Add-Para "     J(-2)=H, F(-1)=E, O(-3)=L, M(-1)=L, Q(-2)=O  ->  Plaintext: H E L L O  (3 marks)" 10.5 1 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 3 6 | Out-Null
        }
        Add-Para "  b) Explain what 'Key Distribution Risk' means in symmetric encryption. (1 mark)" 11 0 0 0 0 4 | Out-Null
        if ($isKey) {
            Add-Para "     Both parties need the same secret key; if a hacker intercepts the key while it is sent, they can unlock and read everything.  (1 mark)" 10.5 0 0 0 0 8 8388608 | Out-Null
        } else {
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 2 8 | Out-Null
        }

        Add-Para "3. Asymmetric Encryption (Tom & Jane Scenario): (5 marks)" 11 1 0 0 4 4 | Out-Null
        Add-Para "  a) Describe the 4 steps Tom and Jane follow so Tom can send an encrypted document to Jane. (3 marks)" 11 0 0 0 0 4 | Out-Null
        if ($isKey) {
            Add-Para "     1. Jane generates a matching Public Key and Private Key.  2. Jane sends her Public Key to Tom.  3. Tom uses Jane's Public Key to encrypt his document into ciphertext and sends it.  4. Jane uses her secret Private Key to decrypt and read Tom's document.  (3 marks)" 10.5 0 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para "     1) _____________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
            Add-Para "     2) _____________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
            Add-Para "     3) _____________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
            Add-Para "     4) _____________________________________________________________________________" 11 0 0 0 2 6 | Out-Null
        }
        Add-Para "  b) State two differences between a Public Key and a Private Key. (2 marks)" 11 0 0 0 2 4 | Out-Null
        if ($isKey) {
            Add-Para "     - Public Key is shared openly with everyone and only locks (encrypts); Private Key is kept completely secret by the owner and only unlocks (decrypts).  (2 marks)" 10.5 0 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11 0 0 0 2 5 | Out-Null
        }

        $name = if ($isKey) { "Sec2_Computer_Science_SA1_Part_2_Answer_Key" } else { "Sec2_Computer_Science_SA1_Part_2_Question_Paper" }
        Save-DocAndPdf $doc $name
    }
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
