# build_presentation.ps1 - Converts infa_skill_presentation.md to PowerPoint
$MdFile  = "C:\users\sxinaganti\claud_infa\infa_skill_presentation.md"
$OutFile = "C:\users\sxinaganti\claud_infa\infa_skill_presentation.pptx"

# ── Color helper (PowerPoint RGB = R + G*256 + B*65536) ──────────────────────
function rgb($r,$g,$b){ $r + ($g*256) + ($b*65536) }
$C_NAVY  = rgb  31  56 100   # #1F3864
$C_BLUE  = rgb   0  70 127   # #00467F
$C_ORNG  = rgb 255 102   0   # #FF6600
$C_WHITE = rgb 255 255 255
$C_LGRAY = rgb 248 248 248
$C_DGRAY = rgb  51  51  51
$C_MGRAY = rgb 153 153 153
$C_CODE  = rgb  20  20  20
$C_ROWH  = rgb 220 230 242   # light blue header row

# ── Parse markdown into slide structures ─────────────────────────────────────
$lines   = [System.IO.File]::ReadAllLines($MdFile,[System.Text.Encoding]::UTF8)
$slides  = [System.Collections.Generic.List[hashtable]]::new()
$cur     = $null
$inCode  = $false
$codeBuf = [System.Collections.Generic.List[string]]::new()

foreach ($line in $lines) {
    if ($line -match '^## Slide \d+') {
        if ($cur) { $slides.Add($cur) }
        $emd = [char]0x2014
        $idx = $line.IndexOf($emd)
        if ($idx -ge 0) { $title = $line.Substring($idx + 1).Trim() }
        else { $title = ($line -replace '^##\s+Slide\s+\d+\s*-+\s*','').Trim() }
        $cur   = @{ Title=$title; Blocks=[System.Collections.Generic.List[hashtable]]::new() }
        $inCode = $false; $codeBuf = [System.Collections.Generic.List[string]]::new()
    } elseif ($cur) {
        $lt = $line.Trim()
        if ($lt -match '^```') {
            if ($inCode) {
                $cur.Blocks.Add(@{K='code'; T=($codeBuf -join "`n")})
                $codeBuf=[System.Collections.Generic.List[string]]::new(); $inCode=$false
            } else { $inCode=$true }
        } elseif ($inCode) { $codeBuf.Add($line)
        } elseif ($line -match '^\|') {
            if ($line -notmatch '^\|[\s\-:]+\|') {
                $cells = $line.Trim().Trim('|') -split '\|' | ForEach-Object { $_.Trim() }
                $cur.Blocks.Add(@{K='trow'; Cells=$cells})
            }
        } elseif ($lt -match '^### ') { $cur.Blocks.Add(@{K='h3';    T=($lt -replace '^###\s+','')})
        } elseif ($lt -match '^- ')   { $cur.Blocks.Add(@{K='bullet';T=($lt -replace '^-\s+','')})
        } elseif ($lt -ne '' -and $lt -ne '---') { $cur.Blocks.Add(@{K='para'; T=$lt}) }
    }
}
if ($cur) { $slides.Add($cur) }
Write-Host "Parsed $($slides.Count) slides"

# ── Strip markdown inline markers ────────────────────────────────────────────
function Sm([string]$s) {
    $s = $s -replace '\*\*([^*]+)\*\*','$1' -replace '\*([^*]+)\*','$1'
    $s = $s -replace '`([^`]+)`','$1' -replace '\[([^\]]+)\]\([^\)]+\)','$1'
    return $s
}

# ── Build text segments from blocks ──────────────────────────────────────────
function Make-Segs([object[]]$blocks) {
    $segs = [System.Collections.Generic.List[hashtable]]::new()
    $first = $true
    foreach ($b in $blocks) {
        switch ($b.K) {
            'h3' {
                if (-not $first) { $segs.Add(@{T='';  S=4; B=0; F='Calibri';    C=$C_DGRAY}) }
                $segs.Add(@{T=(Sm $b.T).ToUpper(); S=13; B=1; F='Calibri';    C=$C_NAVY})
                $first = $false
            }
            'bullet' {
                $segs.Add(@{T="  - $(Sm $b.T)"; S=11; B=0; F='Calibri';    C=$C_DGRAY})
                $first = $false
            }
            'trow' {
                $row = ($b.Cells | ForEach-Object { (Sm $_).PadRight(24) }) -join '  '
                $segs.Add(@{T=$row; S=9; B=0; F='Courier New'; C=$C_DGRAY})
                $first = $false
            }
            'code' {
                $clines = $b.T -split "`n"
                foreach ($cl in $clines) {
                    $segs.Add(@{T=$cl; S=9; B=0; F='Courier New'; C=$C_CODE})
                }
                $first = $false
            }
            'para' {
                $t = Sm $b.T
                if ($t) {
                    $segs.Add(@{T=$t; S=11; B=0; F='Calibri'; C=$C_DGRAY})
                    $first = $false
                }
            }
        }
    }
    return ,$segs
}

# ── Launch PowerPoint ─────────────────────────────────────────────────────────
Write-Host "Starting PowerPoint..."
$ppt  = New-Object -ComObject PowerPoint.Application
$ppt.Visible = 1
$pres = $ppt.Presentations.Add(1)
$pres.PageSetup.SlideWidth  = 720   # 10 in at 72 dpi
$pres.PageSetup.SlideHeight = 405   # 5.625 in

$total  = $slides.Count
$sIdx   = 0

foreach ($sd in $slides) {
    $sIdx++
    $slide = $pres.Slides.Add($sIdx, 12)   # 12 = ppLayoutBlank

    # ── Navy header bar ──────────────────────────────────────────────
    $hdr = $slide.Shapes.AddShape(1, 0, 0, 720, 66)
    $hdr.Fill.Solid(); $hdr.Fill.ForeColor.RGB = $C_NAVY; $hdr.Line.Visible = 0

    # Orange accent line below header
    $acc = $slide.Shapes.AddShape(1, 0, 66, 720, 4)
    $acc.Fill.Solid(); $acc.Fill.ForeColor.RGB = $C_ORNG; $acc.Line.Visible = 0

    # White content background
    $cbg = $slide.Shapes.AddShape(1, 0, 70, 720, 335)
    $cbg.Fill.Solid(); $cbg.Fill.ForeColor.RGB = $C_WHITE; $cbg.Line.Visible = 0

    # Slide number strip at bottom
    $foot = $slide.Shapes.AddShape(1, 0, 390, 720, 15)
    $foot.Fill.Solid(); $foot.Fill.ForeColor.RGB = $C_LGRAY; $foot.Line.Visible = 0

    # ── Title text ───────────────────────────────────────────────────
    $ttb = $slide.Shapes.AddTextbox(1, 18, 6, 684, 58)
    $ttb.TextFrame.TextRange.Text = $sd.Title
    $ttb.TextFrame.TextRange.Font.Name  = "Calibri"
    $ttb.TextFrame.TextRange.Font.Bold  = -1
    $ttb.TextFrame.TextRange.Font.Size  = if ($sIdx -eq 1) { 30 } else { 24 }
    $ttb.TextFrame.TextRange.Font.Color.RGB = $C_WHITE
    $ttb.TextFrame.WordWrap = 0
    $ttb.TextFrame.AutoSize = 0

    # ── Slide number (bottom right) ──────────────────────────────────
    $pgn = $slide.Shapes.AddTextbox(1, 660, 388, 56, 14)
    $pgn.TextFrame.TextRange.Text = "$sIdx / $total"
    $pgn.TextFrame.TextRange.Font.Size = 8
    $pgn.TextFrame.TextRange.Font.Color.RGB = $C_MGRAY
    $pgn.TextFrame.TextRange.ParagraphFormat.Alignment = 2   # ppAlignRight

    # ── Title slide special layout ───────────────────────────────────
    if ($sIdx -eq 1) {
        $sub = $slide.Shapes.AddTextbox(1, 18, 130, 684, 80)
        $sub.TextFrame.TextRange.Text = "Cox Automotive | ETL Engineering"
        $sub.TextFrame.TextRange.Font.Name  = "Calibri"
        $sub.TextFrame.TextRange.Font.Size  = 20
        $sub.TextFrame.TextRange.Font.Color.RGB = $C_BLUE

        $tag = $slide.Shapes.AddTextbox(1, 18, 220, 684, 40)
        $tag.TextFrame.TextRange.Text = "PowerCenter Automation -- Export  Import  Document  Build  Publish"
        $tag.TextFrame.TextRange.Font.Name  = "Calibri"
        $tag.TextFrame.TextRange.Font.Size  = 14
        $tag.TextFrame.TextRange.Font.Color.RGB = $C_ORNG

        Write-Host "  Slide $sIdx done : $($sd.Title)"
        continue
    }

    # ── Content text box ─────────────────────────────────────────────
    $ctb = $slide.Shapes.AddTextbox(1, 18, 76, 684, 310)
    $ctb.TextFrame.WordWrap  = 1
    $ctb.TextFrame.AutoSize  = 0

    $segs = @(Make-Segs $sd.Blocks)

    if ($segs.Count -eq 0) {
        $ctb.TextFrame.TextRange.Text = "(no content)"
    } else {
        # Set all text at once then format per-segment by character position
        $allText = ($segs | ForEach-Object { $_.T }) -join "`r"
        $ctb.TextFrame.TextRange.Text = $allText

        $pos = 1
        foreach ($seg in $segs) {
            $len = $seg.T.Length
            if ($len -gt 0) {
                try {
                    $run = $ctb.TextFrame.TextRange.Characters($pos, $len)
                    $run.Font.Name      = $seg.F
                    $run.Font.Size      = $seg.S
                    $run.Font.Bold      = if ($seg.B) { -1 } else { 0 }
                    $run.Font.Color.RGB = $seg.C
                } catch { <# skip formatting errors silently #> }
            }
            $pos += $len + 1   # +1 for the CR paragraph separator
        }
    }

    # Code slides: add light gray code background box
    $hasCode = $sd.Blocks | Where-Object { $_.K -eq 'code' }
    if ($hasCode) {
        $codeBg = $slide.Shapes.AddShape(1, 16, 74, 688, 312)
        $codeBg.Fill.Solid(); $codeBg.Fill.ForeColor.RGB = $C_LGRAY
        $codeBg.Line.ForeColor.RGB = $C_MGRAY
        $codeBg.Line.Weight = 0.5
        $codeBg.ZOrder(1)   # send behind text box
    }

    Write-Host "  Slide $sIdx done : $($sd.Title)"
}

# ── Save ──────────────────────────────────────────────────────────────────────
Write-Host "Saving $OutFile ..."
$pres.SaveAs($OutFile)
Write-Host "Saved: $OutFile" -ForegroundColor Green
$pres.Close()
$ppt.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)  | Out-Null
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
Write-Host "Done." -ForegroundColor Green
