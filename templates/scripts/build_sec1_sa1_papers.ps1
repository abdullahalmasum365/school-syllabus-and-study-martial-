$ErrorActionPreference = "Stop"

$logoPath = "C:\Users\CS\.gemini\antigravity\brain\08125400-0bbe-4206-95f4-413793772330\scratch\logo.png"
$outDir   = "D:\School 26-27\06 - Secondary 1 (Sec 1)\SA1 Exam Papers (Part 1 & Part 2 - 35+35=70 Marks)"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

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
    Add-Para "Secondary 1" 14 1 0 1 0 8 | Out-Null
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

    $hdrTable.Cell(1, 1).Range.Text = "Sec 1"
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

        Add-MCQ "1. Which part of a data packet contains the sender's IP address, receiver's IP address, and packet sequence number?" @("Payload", "Packet Header", "Packet Trailer", "Checksum") 1 $isKey
        Add-MCQ "2. What is the main purpose of the Packet Trailer?" @("To deliver the actual user data", "To store the destination IP address", "To mark the end of the packet and provide error detection data", "To route the packet across different networks") 2 $isKey
        Add-MCQ "3. During packet switching, why may packets arrive out of order at the receiving computer?" @("Packets travel independently along different routes via routers", "Packets are always sent using parallel cables", "The packet header is removed before transmission", "Routers encrypt each packet with a different key") 0 $isKey
        Add-MCQ "4. A walkie-talkie (Push-to-Talk) allows communication in both directions, but only one direction at a time. Which mode is this?" @("Simplex", "Half-Duplex", "Full-Duplex", "Parallel") 1 $isKey
        Add-MCQ "5. Which of the following is an example of Full-Duplex data transmission?" @("Keyboard to CPU", "Computer to Printer", "Telephone or Mobile call", "CB radio communication") 2 $isKey
        Add-MCQ "6. Which issue occurs in parallel transmission when bits arrive at slightly different times due to minor wire variations?" @("Packet loss", "Bit skew", "Echo error", "Key distribution risk") 1 $isKey
        Add-MCQ "7. How many wires does a standard USB cable contain?" @("2 wires (1 power, 1 data)", "4 wires (2 power, 2 data)", "6 wires (2 power, 4 data)", "8 wires (4 power, 4 data)") 1 $isKey
        Add-MCQ "8. Using Even Parity, what parity bit must be added to the 7-bit data _ 1 1 0 1 1 0 0?" @("0", "1", "2", "8") 0 $isKey
        Add-MCQ "9. In which error detection method does the receiver send an exact copy of the received data back to the sender?" @("Parity Check", "Checksum", "Check Digit", "Echo Check") 3 $isKey
        Add-MCQ "10. In encryption, what is the scrambled, unreadable message produced after applying the encryption key called?" @("Plaintext", "Algorithm", "Ciphertext", "Parity Byte") 2 $isKey

        Add-Para "Section B: True or False (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        $tfItems = @(
            @("1. In Simplex transmission, data travels in both directions simultaneously.", "False"),
            @("2. Serial data transmission is ideal for long distances because it has no risk of bit skew.", "True"),
            @("3. A simple single-byte parity check can always detect when two bits in the same byte flip.", "False"),
            @("4. Check digits are designed to detect human data-entry errors or barcode mis-scanning.", "True"),
            @("5. In symmetric encryption, the exact same key is used to both encrypt and decrypt a message.", "True")
        )
        foreach ($item in $tfItems) {
            if ($isKey) {
                Add-Para "$($item[0])   [Answer: $($item[1])]" 11.5 0 0 0 2 6 8388608 | Out-Null
            } else {
                Add-Para "$($item[0])  [________]" 11 0 0 0 2 5 | Out-Null
            }
        }

        Add-Para "Section C: Fill in the Blanks (5 x 1 = 5 marks)" 12 1 1 0 10 4 | Out-Null
        Add-Para "Use the word bank:   [  Private   |   crosstalk   |   data packets   |   checksum   |   check digit  ]" 11 1 0 0 0 8 | Out-Null
        $fitb = @(
            @("1. Large files sent over the Internet are broken down into smaller chunks called ______________________.", "data packets"),
            @("2. Electromagnetic interference between adjacent wires in a parallel cable is called ______________________.", "crosstalk"),
            @("3. A ______________________ is a numerical summary value sent at the end of a data block to detect alteration.", "checksum"),
            @("4. A ______________________ is an extra final digit added to an identification code such as an ISBN or VIN.", "check digit"),
            @("5. In asymmetric encryption, the ______________________ key is kept completely secret by the owner to decrypt messages.", "Private")
        )
        foreach ($item in $fitb) {
            Add-Para $item[0] 11.5 0 0 0 2 4 | Out-Null
            if ($isKey) { Add-Para "    Answer: $($item[1])" 11 1 0 0 0 4 8388608 | Out-Null }
        }

        Add-Para "Section D: Short Answer Questions (10 marks)" 12 1 1 0 10 6 | Out-Null

        Add-Para "1. Name the three core parts of a data packet and state one purpose or item inside each. (3 marks)" 11.5 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Packet Header: Contains source/destination IP, sequence number, and packet size; ensures delivery and reassembly." 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Payload: Contains the actual chunk of user data being transmitted (1 KB to 1.5 KB)." 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Packet Trailer: Contains end-of-packet marker and error detection data (Checksum/CRC) to verify integrity." 11 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  a) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  b) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  c) ________________________________________________________________________________" 11.5 0 0 0 2 8 | Out-Null
        }

        Add-Para "2. State three differences between Serial and Parallel data transmission. (3 marks)" 11.5 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Serial sends 1 bit at a time on a single wire; Parallel sends multiple bits (e.g., 8 bits) simultaneously on multiple wires." 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Serial is ideal for long distances; Parallel is only suitable for short distances." 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  - Serial has no bit skew and very low crosstalk; Parallel has high risk of bit skew and crosstalk (and higher cost)." 11 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  3) ________________________________________________________________________________" 11.5 0 0 0 2 8 | Out-Null
        }

        Add-Para "3. State two advantages of using USB (Universal Serial Bus) to connect devices. (2 marks)" 11.5 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Plug and Play (automatically detected and configured) / Provides +5V power / Backward compatible / Universal standard." 11 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11.5 0 0 0 2 8 | Out-Null
        }

        Add-Para "4. Name two main causes of data transmission errors. (2 marks)" 11.5 1 0 0 4 4 | Out-Null
        if ($isKey) {
            Add-Para "  - Any two of: Electrical/electromagnetic interference, problems during packet switching, or skewing of data." 11 0 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  1) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  2) ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
        }

        $name = if ($isKey) { "Sec1_Computer_Science_SA1_Part_1_Answer_Key" } else { "Sec1_Computer_Science_SA1_Part_1_Question_Paper" }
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

        Add-MCQ "1. Typing 5037 instead of 5307 (swapping two adjacent digits) is an example of which data-entry error?" @("Phonetic error", "Transposition error", "Omitted digit", "Bit skew") 1 $isKey
        Add-MCQ "2. Mishearing a spoken number and typing 13 instead of 30 is an example of a:" @("Phonetic error", "Transposition error", "Parity error", "Crosstalk error") 0 $isKey
        Add-MCQ "3. How does a 2D Parity Block locate the exact corrupted bit?" @("By re-sending the entire file twice", "At the intersection of the faulty row and faulty column", "By checking the ISBN-13 remainder", "By comparing the returned copy with the original") 1 $isKey
        Add-MCQ "4. What is the key limitation of an Echo Check?" @("It only works on parallel cables", "It cannot tell whether the error occurred on the outward or return journey", "It cannot detect single-bit errors", "It requires a 256-bit private key") 1 $isKey
        Add-MCQ "5. In the Modulo-11 check digit method, what is used as the check digit if the calculated result is 10?" @("0", "1", "X", "10") 2 $isKey
        Add-MCQ "6. What is the main security risk of Symmetric Encryption?" @("Public keys cannot be shared", "Key distribution risk: if the shared key is intercepted, a hacker can read the data", "Only numbers can be encrypted", "It uses two different keys") 1 $isKey

        Add-Para "Section B: Parity Bit & Parity Block Calculations (10 marks)" 12 1 1 0 10 4 | Out-Null
        Add-Para "1. Determine the required leftmost parity bit (0 or 1) and write the completed 8-bit byte. (4 x 1 = 4 marks)" 11.5 1 0 0 2 6 | Out-Null

        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $pTbl = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 5, 4)
        $pTbl.Borders.Enable = 1
        $pTbl.Columns.Item(1).Width = $uw * 0.30
        $pTbl.Columns.Item(2).Width = $uw * 0.18
        $pTbl.Columns.Item(3).Width = $uw * 0.22
        $pTbl.Columns.Item(4).Width = $uw * 0.30

        $pHeaders = @("7-Bit Data", "Parity Type", "Parity Bit", "Completed 8-Bit Byte")
        for ($c = 1; $c -le 4; $c++) {
            $cell = $pTbl.Cell(1, $c).Range
            $cell.Text = $pHeaders[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 11; $cell.Font.Bold = 1
            $cell.ParagraphFormat.Alignment = 1
        }
        $pRows = @(
            @("_ 1 1 0 1 1 0 1", "Even", "1", "1 1 1 0 1 1 0 1"),
            @("_ 0 0 0 1 1 1 1", "Even", "0", "0 0 0 0 1 1 1 1"),
            @("_ 1 1 1 0 1 0 0", "Odd",  "1", "1 1 1 1 0 1 0 0"),
            @("_ 1 0 1 1 0 1 1", "Odd",  "0", "0 1 0 1 1 0 1 1")
        )
        for ($r = 0; $r -lt 4; $r++) {
            $pTbl.Cell($r + 2, 1).Range.Text = $pRows[$r][0]
            $pTbl.Cell($r + 2, 2).Range.Text = $pRows[$r][1]
            $pTbl.Cell($r + 2, 3).Range.Text = if ($isKey) { $pRows[$r][2] } else { "" }
            $pTbl.Cell($r + 2, 4).Range.Text = if ($isKey) { $pRows[$r][3] } else { "" }
            for ($c = 1; $c -le 4; $c++) {
                $cell = $pTbl.Cell($r + 2, $c).Range
                $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 11
                $cell.ParagraphFormat.Alignment = 1
                if ($isKey -and $c -ge 3) { $cell.Font.Bold = 1; $cell.Font.Color = 8388608 }
            }
        }

        Add-Para "2. The parity block below was transmitted using Even Parity. One bit was corrupted during transmission. (6 marks)" 11.5 1 0 0 10 6 | Out-Null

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
            @("Byte 1",      "1","0","1","1","0","1","0","0"),
            @("Byte 2",      "0","1","1","0","1","0","1","0"),
            @("Byte 3",      "1","1","0","0","1","0","0","0"),
            @("Byte 4",      "0","0","1","0","1","1","1","0"),
            @("Parity Byte", "0","0","1","0","1","0","0","0")
        )
        for ($r = 0; $r -lt 5; $r++) {
            for ($c = 1; $c -le 9; $c++) {
                $cell = $bTbl.Cell($r + 2, $c).Range
                $cell.Text = $bData[$r][$c - 1]
                $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 11
                if ($c -eq 1) { $cell.Font.Bold = 1 }
                $cell.ParagraphFormat.Alignment = 1
            }
        }

        if ($isKey) {
            Add-Para "  a) Faulty Row: Byte 3 — it has three 1-bits (odd), breaking the Even Parity rule. (2 marks)" 11 0 0 0 6 3 8388608 | Out-Null
            Add-Para "  b) Faulty Column: Bit 4 — it has one 1-bit (odd), breaking the Even Parity rule. (2 marks)" 11 0 0 0 0 3 8388608 | Out-Null
            Add-Para "  c) Corrupted Bit: Byte 3, Bit 4 (currently 0). Corrected Byte 3: 1 1 0 1 1 0 0 0. (2 marks)" 11 1 0 0 0 6 8388608 | Out-Null
        } else {
            Add-Para "  a) Identify the faulty Row (Byte) and explain why. (2 marks)" 11.5 0 0 0 6 2 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  b) Identify the faulty Column (Bit) and explain why. (2 marks)" 11.5 0 0 0 2 2 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
            Add-Para "  c) State the corrupted bit position and write the corrected byte. (2 marks)" 11.5 0 0 0 2 2 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
        }

        Add-Para "Section C: Check Digits & Encryption (14 marks)" 12 1 1 0 10 4 | Out-Null

        Add-Para "1. Using the ISBN-13 method, calculate the 13th check digit for the 12-digit code: 9 7 8 0 3 4 0 9 8 3 8 2. Show all 4 steps clearly. (5 marks)" 11.5 1 0 0 2 6 | Out-Null
        if ($isKey) {
            Add-Para "  Step 1 (Odd positions): 9 + 8 + 3 + 0 + 8 + 8 = 36  (1 mark)" 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  Step 2 (Even positions x 3): 3 x (7 + 0 + 4 + 9 + 3 + 2) = 3 x 25 = 75  (1 mark)" 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  Step 3 (Sum & mod 10): (36 + 75) / 10 = 111 / 10 = 11 remainder 1  (2 marks)" 11 0 0 0 0 2 8388608 | Out-Null
            Add-Para "  Step 4 (Check digit): 10 - 1 = 9  (Full ISBN: 9780340983829)  (1 mark)" 11 1 0 0 0 8 8388608 | Out-Null
        } else {
            Add-Para "  Step 1: ___________________________________________________________________________" 11.5 0 0 0 2 8 | Out-Null
            Add-Para "  Step 2: ___________________________________________________________________________" 11.5 0 0 0 2 8 | Out-Null
            Add-Para "  Step 3: ___________________________________________________________________________" 11.5 0 0 0 2 8 | Out-Null
            Add-Para "  Step 4 (Final Check Digit): _______________________________________________________" 11.5 0 0 0 2 10 | Out-Null
        }

        Add-Para "2. Shift Cipher (Symmetric Encryption): (4 marks)" 11.5 1 0 0 4 4 | Out-Null
        Add-Para "  a) Encrypt the word HELLO by shifting each letter forward using the key  2  1  3  1  2. Show each letter's shift. (3 marks)" 11.5 0 0 0 0 4 | Out-Null
        if ($isKey) {
            Add-Para "     H(+2)=J, E(+1)=F, L(+3)=O, L(+1)=M, O(+2)=Q  ->  Ciphertext: J F O M Q  (3 marks)" 11 1 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 4 8 | Out-Null
        }
        Add-Para "  b) What shifts must the receiver apply to decrypt the ciphertext back to HELLO? (1 mark)" 11.5 0 0 0 0 4 | Out-Null
        if ($isKey) {
            Add-Para "     Reverse the shifts: -2, -1, -3, -1, -2 (shift backward).  (1 mark)" 11 0 0 0 0 8 8388608 | Out-Null
        } else {
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 2 10 | Out-Null
        }

        Add-Para "3. Symmetric vs. Asymmetric Encryption: (5 marks)" 11.5 1 0 0 4 4 | Out-Null
        Add-Para "  a) Complete the comparison table below. (3 marks)" 11.5 0 0 0 0 6 | Out-Null

        $endR = $doc.Content; $endR.Collapse(0); $endR.InsertParagraphAfter()
        $eTbl = $doc.Tables.Add($doc.Content.Paragraphs.Last.Range, 4, 3)
        $eTbl.Borders.Enable = 1
        $eTbl.Columns.Item(1).Width = $uw * 0.28
        $eTbl.Columns.Item(2).Width = $uw * 0.36
        $eTbl.Columns.Item(3).Width = $uw * 0.36

        $eHeaders = @("Feature", "Symmetric Encryption", "Asymmetric Encryption")
        for ($c = 1; $c -le 3; $c++) {
            $cell = $eTbl.Cell(1, $c).Range
            $cell.Text = $eHeaders[$c - 1]
            $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 11; $cell.Font.Bold = 1
            $cell.ParagraphFormat.Alignment = 1
        }
        $eRows = @(
            @("Number of Keys", "1 shared key", "2 keys (Public Key + Private Key)"),
            @("Encryption & Decryption", "Same key locks and unlocks", "Public key locks; Private key unlocks"),
            @("Key Sharing Risk", "High (key can be intercepted)", "Low (Private key is never shared)")
        )
        for ($r = 0; $r -lt 3; $r++) {
            $eTbl.Cell($r + 2, 1).Range.Text = $eRows[$r][0]
            $eTbl.Cell($r + 2, 1).Range.Font.Name = "Times New Roman"; $eTbl.Cell($r + 2, 1).Range.Font.Size = 11; $eTbl.Cell($r + 2, 1).Range.Font.Bold = 1
            if ($isKey) {
                $eTbl.Cell($r + 2, 2).Range.Text = $eRows[$r][1]
                $eTbl.Cell($r + 2, 3).Range.Text = $eRows[$r][2]
                for ($c = 2; $c -le 3; $c++) {
                    $cell = $eTbl.Cell($r + 2, $c).Range
                    $cell.Font.Name = "Times New Roman"; $cell.Font.Size = 10.5; $cell.Font.Color = 8388608
                }
            } else {
                $eTbl.Cell($r + 2, 2).Range.ParagraphFormat.SpaceAfter = 14
                $eTbl.Cell($r + 2, 3).Range.ParagraphFormat.SpaceAfter = 14
            }
        }

        Add-Para "  b) Using the Open Padlock analogy, explain why Jane's Public Key can be shared openly without compromising her Private Key. (2 marks)" 11.5 0 0 0 8 4 | Out-Null
        if ($isKey) {
            Add-Para "     Jane sends an open padlock (Public Key) so Tom can lock (encrypt) his message; once locked, even Tom cannot open it. Only Jane holds the secret Private Key needed to unlock (decrypt) it, and the Private Key is never shared." 11 0 0 0 0 4 8388608 | Out-Null
        } else {
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 4 8 | Out-Null
            Add-Para "     ________________________________________________________________________________" 11.5 0 0 0 2 6 | Out-Null
        }

        $name = if ($isKey) { "Sec1_Computer_Science_SA1_Part_2_Answer_Key" } else { "Sec1_Computer_Science_SA1_Part_2_Question_Paper" }
        Save-DocAndPdf $doc $name
    }
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
