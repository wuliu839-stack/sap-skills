param(
    [Parameter(Mandatory=$true)]
    [string]$InputFile,

    [Parameter(Mandatory=$true)]
    [string]$OutputFile,

    [string[]]$Screenshots = @()
)

$content = Get-Content -Path $InputFile -Raw -Encoding UTF8

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Add()
$selection = $word.Selection

# ─── Page Setup ───
$sec = $doc.Sections.Item(1)
$sec.PageSetup.TopMargin = 72
$sec.PageSetup.BottomMargin = 72
$sec.PageSetup.LeftMargin = 72
$sec.PageSetup.RightMargin = 72

# ─── Configure Built-in Styles ───

# Heading 1: Section titles (14pt Aptos Bold, dark blue)
$h1 = $doc.Styles.Item("Heading 1")
$h1.Font.Name = "Aptos"
$h1.Font.Size = 14
$h1.Font.Bold = $true
$h1.Font.Color = 0x6E2C00
$h1.ParagraphFormat.SpaceBefore = 24
$h1.ParagraphFormat.SpaceAfter = 8
$h1.ParagraphFormat.LineSpacingRule = 5  # wdLineSpaceMultiple
$h1.ParagraphFormat.LineSpacing = 15     # 1.25 lines at 12pt

# Heading 2: Sub-sections (12pt Aptos Bold)
$h2 = $doc.Styles.Item("Heading 2")
$h2.Font.Name = "Aptos"
$h2.Font.Size = 12
$h2.Font.Bold = $true
$h2.Font.Color = 0x6E2C00
$h2.ParagraphFormat.SpaceBefore = 18
$h2.ParagraphFormat.SpaceAfter = 6
$h2.ParagraphFormat.LineSpacingRule = 5
$h2.ParagraphFormat.LineSpacing = 15

# Heading 3: Finding titles (11pt Aptos Bold)
$h3 = $doc.Styles.Item("Heading 3")
$h3.Font.Name = "Aptos"
$h3.Font.Size = 11
$h3.Font.Bold = $true
$h3.Font.Color = 0x333333
$h3.ParagraphFormat.SpaceBefore = 14
$h3.ParagraphFormat.SpaceAfter = 4
$h3.ParagraphFormat.LineSpacingRule = 5
$h3.ParagraphFormat.LineSpacing = 15

# Normal: Body text (11pt Aptos, 1.3 line spacing)
$normal = $doc.Styles.Item("Normal")
$normal.Font.Name = "Aptos"
$normal.Font.Size = 11
$normal.Font.Bold = $false
$normal.Font.Color = 0x1A1A1A
$normal.ParagraphFormat.SpaceBefore = 0
$normal.ParagraphFormat.SpaceAfter = 8
$normal.ParagraphFormat.LineSpacingRule = 5
$normal.ParagraphFormat.LineSpacing = 16  # ~1.3x line spacing

# ─── Helper Functions ───

function Write-Heading1 {
    param([string]$Text)
    $selection.Style = $doc.Styles.Item("Heading 1")
    $selection.TypeText($Text)
    $selection.TypeParagraph()
}

function Write-Heading2 {
    param([string]$Text)
    $selection.Style = $doc.Styles.Item("Heading 2")
    $selection.TypeText($Text)
    $selection.TypeParagraph()
}

function Write-Heading3 {
    param([string]$Text)
    $selection.Style = $doc.Styles.Item("Heading 3")
    $selection.TypeText($Text)
    $selection.TypeParagraph()
}

function Write-BodyRich {
    param([string]$Text)
    $selection.Style = $doc.Styles.Item("Normal")

    # Split on bold markers and render inline bold properly
    $segments = [regex]::Split($Text, '(\*\*.+?\*\*)')
    foreach ($seg in $segments) {
        if ($seg -match '^\*\*(.+)\*\*$') {
            $selection.Font.Bold = $true
            $selection.TypeText($Matches[1])
            $selection.Font.Bold = $false
        } elseif ($seg -ne '') {
            $selection.Font.Bold = $false
            $selection.TypeText($seg)
        }
    }
    $selection.TypeParagraph()
}

function Write-BoldLabel {
    param([string]$Label, [string]$Text)
    $selection.Style = $doc.Styles.Item("Normal")
    $selection.ParagraphFormat.SpaceBefore = 6
    $selection.Font.Bold = $true
    $selection.TypeText($Label)
    $selection.Font.Bold = $false
    $selection.TypeText(" $Text")
    $selection.TypeParagraph()
    $selection.ParagraphFormat.SpaceBefore = 0
}

function Write-BulletRich {
    param([string]$Text)
    $selection.Style = $doc.Styles.Item("Normal")
    $selection.ParagraphFormat.LeftIndent = 28
    $selection.ParagraphFormat.FirstLineIndent = -14
    $selection.ParagraphFormat.SpaceAfter = 4

    $selection.TypeText([char]0x2022 + " ")

    $segments = [regex]::Split($Text, '(\*\*.+?\*\*)')
    foreach ($seg in $segments) {
        if ($seg -match '^\*\*(.+)\*\*$') {
            $selection.Font.Bold = $true
            $selection.TypeText($Matches[1])
            $selection.Font.Bold = $false
        } elseif ($seg -ne '') {
            $selection.Font.Bold = $false
            $selection.TypeText($seg)
        }
    }
    $selection.TypeParagraph()

    # Reset indent
    $selection.ParagraphFormat.LeftIndent = 0
    $selection.ParagraphFormat.FirstLineIndent = 0
    $selection.ParagraphFormat.SpaceAfter = 8
}

function Write-NumberedItem {
    param([string]$Num, [string]$Text)
    $selection.Style = $doc.Styles.Item("Normal")
    $selection.ParagraphFormat.LeftIndent = 28
    $selection.ParagraphFormat.FirstLineIndent = -14
    $selection.ParagraphFormat.SpaceAfter = 4

    $selection.TypeText("$Num. ")

    $segments = [regex]::Split($Text, '(\*\*.+?\*\*)')
    foreach ($seg in $segments) {
        if ($seg -match '^\*\*(.+)\*\*$') {
            $selection.Font.Bold = $true
            $selection.TypeText($Matches[1])
            $selection.Font.Bold = $false
        } elseif ($seg -ne '') {
            $selection.Font.Bold = $false
            $selection.TypeText($seg)
        }
    }
    $selection.TypeParagraph()

    $selection.ParagraphFormat.LeftIndent = 0
    $selection.ParagraphFormat.FirstLineIndent = 0
    $selection.ParagraphFormat.SpaceAfter = 8
}

function Write-CodeBlock {
    param([string]$Code)
    $selection.Style = $doc.Styles.Item("Normal")
    $selection.ParagraphFormat.LeftIndent = 28
    $selection.ParagraphFormat.SpaceBefore = 4
    $selection.ParagraphFormat.SpaceAfter = 4

    $codeLines = $Code.TrimEnd() -split "`n"
    foreach ($line in $codeLines) {
        $selection.Font.Name = "Consolas"
        $selection.Font.Size = 9
        $selection.Font.Color = 0x2D2D2D
        $selection.Font.Bold = $false
        $selection.ParagraphFormat.LineSpacingRule = 5
        $selection.ParagraphFormat.LineSpacing = 13
        $selection.TypeText($line)
        $selection.TypeParagraph()
    }

    # Reset
    $selection.ParagraphFormat.LeftIndent = 0
    $selection.ParagraphFormat.SpaceBefore = 0
    $selection.ParagraphFormat.SpaceAfter = 8
    $selection.Font.Name = "Aptos"
    $selection.Font.Size = 11
    $selection.Font.Color = 0x1A1A1A
    $selection.ParagraphFormat.LineSpacingRule = 5
    $selection.ParagraphFormat.LineSpacing = 16
}

function Add-Screenshot {
    param([string]$ImagePath)
    if (Test-Path $ImagePath) {
        $selection.Style = $doc.Styles.Item("Normal")
        $selection.ParagraphFormat.SpaceBefore = 10
        $selection.ParagraphFormat.SpaceAfter = 10
        $selection.ParagraphFormat.Alignment = 1  # Center

        $shape = $selection.InlineShapes.AddPicture($ImagePath, $false, $true)
        $maxWidth = 460
        if ($shape.Width -gt $maxWidth) {
            $ratio = $maxWidth / $shape.Width
            $shape.Width = $maxWidth
            $shape.Height = $shape.Height * $ratio
        }
        $selection.TypeParagraph()

        # Caption
        $selection.Font.Size = 9
        $selection.Font.Color = 0x666666
        $selection.Font.Italic = $true
        $selection.TypeText("Figure: ST12 ABAP Trace Per Call view")
        $selection.TypeParagraph()
        $selection.Font.Italic = $false

        $selection.ParagraphFormat.Alignment = 0
        $selection.ParagraphFormat.SpaceBefore = 0
        $selection.ParagraphFormat.SpaceAfter = 8
        $selection.Font.Size = 11
        $selection.Font.Color = 0x1A1A1A
    }
}

function Add-Table {
    param([string[]]$Lines)

    try {
        $headers = $Lines[0].Trim('|').Split('|') | ForEach-Object { $_.Trim() }
        $numCols = $headers.Count

        $dataRows = @()
        for ($idx = 2; $idx -lt $Lines.Count; $idx++) {
            $trimmed = $Lines[$idx].Trim()
            if ($trimmed -ne '' -and $trimmed -match '^\|') {
                $cells = $trimmed.Trim('|').Split('|') | ForEach-Object { $_.Trim() }
                $dataRows += ,@($cells)
            }
        }

        $numRows = $dataRows.Count + 1
        if ($numRows -lt 2 -or $numCols -lt 2) { return }

        # Ensure cursor is at end of document on a new line
        $selection.EndKey(6) | Out-Null  # wdStory - move to end
        $selection.TypeParagraph()
        $selection.Style = $doc.Styles.Item("Normal")

        $range = $selection.Range
        $table = $doc.Tables.Add($range, $numRows, $numCols)

        # Clean table style
        try {
            $table.Style = "Grid Table 4 - Accent 1"
        } catch {
            $table.Borders.InsideLineStyle = 1
            $table.Borders.OutsideLineStyle = 1
        }

        # Header
        for ($c = 0; $c -lt $numCols; $c++) {
            $cell = $table.Cell(1, $c + 1)
            $cell.Range.Text = $headers[$c]
            $cell.Range.Font.Name = "Aptos"
            $cell.Range.Font.Size = 10
            $cell.Range.Font.Bold = $true
            $cell.Range.ParagraphFormat.SpaceAfter = 2
            $cell.Range.ParagraphFormat.SpaceBefore = 2
        }

        # Data
        for ($r = 0; $r -lt $dataRows.Count; $r++) {
            for ($c = 0; $c -lt [Math]::Min($dataRows[$r].Count, $numCols); $c++) {
                $cell = $table.Cell($r + 2, $c + 1)
                $cellText = $dataRows[$r][$c] -replace '\*\*(.+?)\*\*', '$1'
                $cell.Range.Text = $cellText
                $cell.Range.Font.Name = "Aptos"
                $cell.Range.Font.Size = 10
                $cell.Range.Font.Bold = $false
                $cell.Range.ParagraphFormat.SpaceAfter = 2
                $cell.Range.ParagraphFormat.SpaceBefore = 2
            }
        }

        $table.AutoFitBehavior(1)

        # Move cursor after table
        $selection.EndKey(6) | Out-Null  # wdStory
        $selection.TypeParagraph()
    } catch {
        Write-Host "Warning: Table rendering error: $_"
    }
}

# ─── Main: Parse Markdown ───

$lines = $content -split "`r?`n"
$i = 0
$inCode = $false
$codeBuf = ""
$tableBuf = @()
$inTable = $false
$screenshotDone = $false
$firstH2Done = $false

while ($i -lt $lines.Count) {
    $line = $lines[$i]

    # Code blocks
    if ($line.StartsWith('```')) {
        if ($inCode) {
            Write-CodeBlock -Code $codeBuf
            $codeBuf = ""
            $inCode = $false
        } else {
            if ($inTable -and $tableBuf.Count -gt 0) {
                Add-Table -Lines $tableBuf
                $tableBuf = @()
                $inTable = $false
            }
            $inCode = $true
        }
        $i++
        continue
    }
    if ($inCode) {
        $codeBuf += $line + "`n"
        $i++
        continue
    }

    # Tables: pipe-delimited lines are table rows; blank lines inside a table are skipped
    if ($line -match '^\|.*\|') {
        $inTable = $true
        $tableBuf += $line
        $i++
        continue
    }
    # If we were in a table and hit a non-table, non-blank line, flush the table
    if ($inTable -and $line.Trim() -ne '') {
        if ($tableBuf.Count -gt 0) {
            Add-Table -Lines $tableBuf
            $tableBuf = @()
        }
        $inTable = $false
    }
    # Skip blank lines while inside a table (don't flush)
    if ($inTable -and $line.Trim() -eq '') {
        $i++
        continue
    }

    # H1
    if ($line -match '^# (.+)$') {
        Write-Heading1 -Text $Matches[1]
    }
    # H2
    elseif ($line -match '^## (.+)$') {
        Write-Heading2 -Text $Matches[1]

        # Insert screenshots after first H2 (after document info table)
        if (-not $firstH2Done) {
            $firstH2Done = $true
        } elseif (-not $screenshotDone -and $Screenshots.Count -gt 0) {
            foreach ($img in $Screenshots) {
                Add-Screenshot -ImagePath $img
            }
            $screenshotDone = $true
        }
    }
    # H3
    elseif ($line -match '^### (.+)$') {
        Write-Heading3 -Text $Matches[1]
    }
    # H4: treated as bold labeled paragraph
    elseif ($line -match '^#### (.+)$') {
        Write-Heading3 -Text $Matches[1]
    }
    # Bold-label paragraph: **Label:** text
    elseif ($line -match '^\*\*(.+?):\*\*\s*(.+)$') {
        Write-BoldLabel -Label "$($Matches[1]):" -Text $Matches[2]
    }
    # Bullet
    elseif ($line -match '^\s*[-*]\s+(.+)$') {
        Write-BulletRich -Text $Matches[1]
    }
    # Numbered list
    elseif ($line -match '^\s*(\d+)\.\s+(.+)$') {
        Write-NumberedItem -Num $Matches[1] -Text $Matches[2]
    }
    # Blank line: skip entirely (spacing is handled by SpaceBefore/SpaceAfter on each paragraph)
    elseif ($line.Trim() -eq '') {
        $i++
        continue
    }
    # Body text
    elseif ($line.Trim() -ne '') {
        Write-BodyRich -Text $line
    }

    $i++
}

# Flush remaining table
if ($inTable -and $tableBuf.Count -gt 0) {
    Add-Table -Lines $tableBuf
}

# ─── Header & Footer ───
$hdr = $doc.Sections.Item(1).Headers.Item(1).Range
$hdr.Font.Name = "Aptos"
$hdr.Font.Size = 8
$hdr.Font.Color = 0x999999
$hdr.Text = "CONFIDENTIAL  -  SAP Performance Root Cause Analysis"
$hdr.ParagraphFormat.Alignment = 1
$hdr.ParagraphFormat.Borders.Item(4).LineStyle = 1  # Bottom border
$hdr.ParagraphFormat.Borders.Item(4).Color = 0xCCCCCC

$ftr = $doc.Sections.Item(1).Footers.Item(1).Range
$ftr.Font.Name = "Aptos"
$ftr.Font.Size = 8
$ftr.Font.Color = 0x999999
$ftr.Text = "Generated by Claude AI Performance Analyzer  |  Page "
$ftr.ParagraphFormat.Alignment = 1
$ftr.Collapse(0)
$ftr.Fields.Add($ftr, -1, "PAGE", $false) | Out-Null

# ─── Save ───
$outputPath = $OutputFile
if (-not [System.IO.Path]::IsPathRooted($OutputFile)) {
    $outputPath = (Resolve-Path ".").Path + "\" + $OutputFile
}

$doc.SaveAs([ref]$outputPath, [ref]16)
$doc.Close()
$word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null

Write-Output "RCA Report generated: $outputPath"
