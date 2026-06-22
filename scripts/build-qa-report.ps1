# Builds a polished QA Technical Assessment Report for VectorShift
# Output: c:\Users\Aniket.Karkade\Downloads\Shubham_Meshram_Technical_Assessment_Report.docx

$ErrorActionPreference = 'Stop'

$outPath = 'c:\Users\Aniket.Karkade\Downloads\Shubham_Meshram_Technical_Assessment_Report.docx'
if (Test-Path $outPath) {
    try { Remove-Item $outPath -Force -ErrorAction Stop }
    catch {
        $outPath = 'c:\Users\Aniket.Karkade\Downloads\Shubham_Meshram_Technical_Assessment_Report_v2.docx'
        if (Test-Path $outPath) { Remove-Item $outPath -Force }
        Write-Warning "Original report is open in Word. Saving as $outPath instead."
    }
}

# Image source folder (extracted from original docx)
$imgDir = "$env:TEMP\docx_extract2\word\media"
if (-not (Test-Path $imgDir)) {
    $tmp = "$env:TEMP\docx_extract2"
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::ExtractToDirectory(
        'c:\Users\Aniket.Karkade\Downloads\Shubham_Meshram_Technical_Assessment.docx', $tmp)
}

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Add()

# --- Theme colors ---
$navy   = 0x4B2A1F   # BGR: dark navy = RGB(31,42,75) -> 0x4B2A1F
$navy   = [int]([Convert]::ToInt32('1F2A4B',16)) # store as hex RGB then convert
function RGB([int]$r,[int]$g,[int]$b){ return ($b -shl 16) -bor ($g -shl 8) -bor $r }
$cNavy   = RGB 31 42 75
$cAccent = RGB 0 120 212
$cGreen  = RGB 16 124 16
$cAmber  = RGB 200 120 0
$cRed    = RGB 196 30 58
$cGray   = RGB 90 90 90
$cLight  = RGB 240 244 250
$cBorder = RGB 200 210 225

# --- Page setup ---
$ps = $doc.PageSetup
$ps.TopMargin = $word.InchesToPoints(0.7)
$ps.BottomMargin = $word.InchesToPoints(0.7)
$ps.LeftMargin = $word.InchesToPoints(0.8)
$ps.RightMargin = $word.InchesToPoints(0.8)

# Default font
$doc.Content.Font.Name = 'Calibri'
$doc.Content.Font.Size = 11

$sel = $word.Selection

function Add-Para {
    param([string]$text,[int]$size=11,[bool]$bold=$false,[int]$color=$null,[string]$align='left',[int]$spaceAfter=6,[string]$font='Calibri')
    $sel.Font.Name = $font
    $sel.Font.Size = $size
    $sel.Font.Bold = [int]$bold
    if ($color -ne $null) { $sel.Font.Color = $color } else { $sel.Font.Color = 0 }
    switch ($align) {
        'center' { $sel.ParagraphFormat.Alignment = 1 }
        'right'  { $sel.ParagraphFormat.Alignment = 2 }
        'justify'{ $sel.ParagraphFormat.Alignment = 3 }
        default  { $sel.ParagraphFormat.Alignment = 0 }
    }
    $sel.ParagraphFormat.SpaceAfter = $spaceAfter
    $sel.ParagraphFormat.SpaceBefore = 0
    $sel.TypeText($text)
    $sel.TypeParagraph()
}

function Add-Heading {
    param([string]$text,[int]$level=1)
    $size = switch ($level) { 1 {18} 2 {14} default {12} }
    $sel.ParagraphFormat.SpaceBefore = 12
    Add-Para -text $text -size $size -bold $true -color $cNavy -spaceAfter 6
    # underline bar
    $sel.ParagraphFormat.SpaceBefore = 0
}

function Add-Bullet {
    param([string]$text)
    $sel.Range.ListFormat.ApplyBulletDefault()
    $sel.Font.Bold = 0
    $sel.Font.Size = 11
    $sel.Font.Color = 0
    $sel.TypeText($text)
    $sel.TypeParagraph()
    $sel.Range.ListFormat.RemoveNumbers()
}

# ===================== COVER =====================
$sel.ParagraphFormat.Alignment = 1
$sel.Font.Size = 10
$sel.Font.Color = $cGray
$sel.TypeText('QA TECHNICAL ASSESSMENT REPORT')
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Size = 30
$sel.Font.Bold = 1
$sel.Font.Color = $cNavy
$sel.TypeText('VectorShift Website')
$sel.TypeParagraph()
$sel.Font.Size = 22
$sel.Font.Color = $cAccent
$sel.TypeText('Quality Assurance Findings & Bug Report')
$sel.TypeParagraph()
$sel.TypeParagraph()

# Divider line via bordered empty paragraph
$sel.Font.Size = 1
$sel.TypeText(' ')
$rng = $sel.Range
$rng.Borders.Item(-3).LineStyle = 1   # wdBorderBottom
$rng.Borders.Item(-3).LineWidth = 12  # 3pt
$rng.Borders.Item(-3).Color = $cAccent
$sel.TypeParagraph()
$sel.Font.Size = 11
$sel.TypeParagraph()

# Cover summary table
$tbl = $doc.Tables.Add($sel.Range, 6, 2)
$tbl.Borders.Enable = $false
$tbl.Range.Font.Size = 11
$tbl.AllowAutoFit = $true
$tbl.Columns.Item(1).PreferredWidth = 140
$tbl.Columns.Item(2).PreferredWidth = 320

$rows = @(
    @('Candidate Name',  'Shubham Meshram'),
    @('Role Applied For','QA Engineer'),
    @('Website Tested',  'VectorShift Public Website'),
    @('Website URL',     'https://vectorshift.ai'),
    @('Testing Date',    '14 June 2026'),
    @('Screen Recording','Shubham_Meshram_Screen_Recording')
)
for ($i=0; $i -lt $rows.Count; $i++) {
    $c1 = $tbl.Cell($i+1,1).Range
    $c1.Text = $rows[$i][0]
    $c1.Font.Bold = 1
    $c1.Font.Color = $cNavy
    $c1.Shading.BackgroundPatternColor = $cLight
    $c2 = $tbl.Cell($i+1,2).Range
    $c2.Text = $rows[$i][1]
    $c2.Font.Bold = 0
    $c2.Font.Color = 0
}
# Move below table
$word.Selection.EndKey(6) | Out-Null  # wdStory=6
$sel.TypeParagraph()
$sel.TypeParagraph()

# Page break
$sel.InsertBreak(7)  # wdPageBreak

# ===================== EXECUTIVE SUMMARY =====================
$sel.ParagraphFormat.Alignment = 0
Add-Heading 'Executive Summary' 1
Add-Para 'A comprehensive manual QA assessment was performed on the VectorShift public website covering functional, UI, responsive, and form validation testing. The testing identified 5 reproducible defects, including 1 Critical issue impacting the primary business conversion flow (Request Demo) and 2 High severity issues affecting subscription and mobile navigation. All defects are documented below with steps to reproduce, evidence links, and recommended actions.' -align 'justify'

# Stats table
Add-Heading 'Defect Summary' 2
$stats = $doc.Tables.Add($sel.Range, 2, 5)
$stats.Borders.Enable = $true
$stats.Borders.OutsideLineStyle = 1
$stats.Borders.InsideLineStyle = 1
$stats.Borders.OutsideColor = $cBorder
$stats.Borders.InsideColor = $cBorder
$stats.Range.ParagraphFormat.Alignment = 1

$headers = @('Total Defects','Critical','High','Medium-High','Medium')
$values  = @('5','1','2','1','1')
$colors  = @($cNavy,$cRed,$cAmber,$cAmber,$cAccent)
for ($i=0;$i -lt 5;$i++){
    $h = $stats.Cell(1,$i+1).Range
    $h.Text = $headers[$i]
    $h.Font.Bold = 1
    $h.Font.Size = 10
    $h.Font.Color = 0xFFFFFF
    $stats.Cell(1,$i+1).Shading.BackgroundPatternColor = $cNavy
    $v = $stats.Cell(2,$i+1).Range
    $v.Text = $values[$i]
    $v.Font.Bold = 1
    $v.Font.Size = 18
    $v.Font.Color = $colors[$i]
}
$word.Selection.EndKey(6) | Out-Null
$sel.TypeParagraph()

# ===================== OBJECTIVE =====================
Add-Heading 'Objective' 1
Add-Para 'The objective of this assessment was to perform functional, UI, responsive, and validation testing on the VectorShift public website and to identify defects affecting website functionality and the overall user experience.' -align 'justify'

# ===================== TEST ENVIRONMENT =====================
Add-Heading 'Test Environment' 1

$envT = $doc.Tables.Add($sel.Range, 4, 2)
$envT.Borders.Enable = $true
$envT.Borders.OutsideColor = $cBorder
$envT.Borders.InsideColor = $cBorder
$envT.Columns.Item(1).PreferredWidth = 160
$envT.Columns.Item(2).PreferredWidth = 320

$envRows = @(
    @('Operating System','Windows 11'),
    @('Browser','Google Chrome (Latest Version)'),
    @('Testing Type','Manual Testing'),
    @('Additional Tools','Chrome Developer Tools (Responsive Testing)')
)
for ($i=0;$i -lt $envRows.Count;$i++){
    $c1 = $envT.Cell($i+1,1).Range
    $c1.Text = $envRows[$i][0]
    $c1.Font.Bold = 1
    $c1.Font.Color = $cNavy
    $c1.Shading.BackgroundPatternColor = $cLight
    $envT.Cell($i+1,2).Range.Text = $envRows[$i][1]
}
$word.Selection.EndKey(6) | Out-Null
$sel.TypeParagraph()

Add-Heading 'Testing Scope' 2
$scope = @(
    'Functional Testing',
    'UI Testing',
    'Responsive Testing',
    'Form Validation Testing',
    'Navigation Testing',
    'User Authentication Flow Testing'
)
foreach ($s in $scope) { Add-Bullet $s }

# ===================== DEFECT INDEX =====================
$sel.InsertBreak(7)
Add-Heading 'Defect Index' 1

$idx = $doc.Tables.Add($sel.Range, 6, 4)
$idx.Borders.Enable = $true
$idx.Borders.OutsideColor = $cBorder
$idx.Borders.InsideColor = $cBorder
$idx.Range.Font.Size = 10

$idxHeaders = @('ID','Title','Severity','Priority')
for ($i=0;$i -lt 4;$i++){
    $h = $idx.Cell(1,$i+1).Range
    $h.Text = $idxHeaders[$i]
    $h.Font.Bold = 1
    $h.Font.Color = 0xFFFFFF
    $idx.Cell(1,$i+1).Shading.BackgroundPatternColor = $cNavy
}
$idx.Columns.Item(1).PreferredWidth = 50
$idx.Columns.Item(2).PreferredWidth = 290
$idx.Columns.Item(3).PreferredWidth = 75
$idx.Columns.Item(4).PreferredWidth = 65

$bugIndex = @(
    @('BUG-01','Request Demo Button Fails to Open Consistently Across Website Navigation','Critical','High',$cRed),
    @('BUG-02','Subscribe Button Does Not Perform Any Action After Email Submission','High','High',$cAmber),
    @('BUG-03','Navigation Bar Disappears In Mobile Responsive View','High','High',$cAmber),
    @('BUG-04','Login Form Accepts Invalid Email Format Without Proper Validation','Medium-High','High',$cAmber),
    @('BUG-05','Login Page Does Not Provide Registration / Sign Up Option for New Users','Medium','Medium-High',$cAccent)
)
for ($i=0;$i -lt $bugIndex.Count;$i++){
    $r = $i+2
    $idx.Cell($r,1).Range.Text = $bugIndex[$i][0]
    $idx.Cell($r,1).Range.Font.Bold = 1
    $idx.Cell($r,2).Range.Text = $bugIndex[$i][1]
    $sevCell = $idx.Cell($r,3).Range
    $sevCell.Text = $bugIndex[$i][2]
    $sevCell.Font.Bold = 1
    $sevCell.Font.Color = $bugIndex[$i][4]
    $idx.Cell($r,4).Range.Text = $bugIndex[$i][3]
}
$word.Selection.EndKey(6) | Out-Null
$sel.TypeParagraph()

# ===================== DETAILED BUG REPORTS =====================
function Add-Bug {
    param(
        [string]$id,
        [string]$title,
        [string]$severity,
        [int]$severityColor,
        [string]$priority,
        [string[]]$steps,
        [string]$actual,
        [string]$expected,
        [string]$impact,
        [string]$repro,
        [string[]]$evidence,
        [string[]]$screenshots = @()
    )
    $sel.InsertBreak(7)
    # Header bar
    $hdr = $doc.Tables.Add($sel.Range, 1, 1)
    $hdr.Borders.Enable = $false
    $hdr.Cell(1,1).Shading.BackgroundPatternColor = $cNavy
    $hdrR = $hdr.Cell(1,1).Range
    $hdrR.Font.Color = 0xFFFFFF
    $hdrR.Font.Bold = 1
    $hdrR.Font.Size = 14
    $hdrR.Text = "$id  -  $title"
    $hdrR.ParagraphFormat.SpaceBefore = 4
    $hdrR.ParagraphFormat.SpaceAfter = 4
    $word.Selection.EndKey(6) | Out-Null
    $sel.TypeParagraph()

    # Meta table
    $meta = $doc.Tables.Add($sel.Range, 1, 4)
    $meta.Borders.Enable = $true
    $meta.Borders.OutsideColor = $cBorder
    $meta.Borders.InsideColor = $cBorder
    $meta.Range.Font.Size = 10

    $meta.Cell(1,1).Range.Text = 'Severity'
    $meta.Cell(1,1).Range.Font.Bold = 1
    $meta.Cell(1,1).Shading.BackgroundPatternColor = $cLight
    $sevR = $meta.Cell(1,2).Range
    $sevR.Text = $severity
    $sevR.Font.Bold = 1
    $sevR.Font.Color = $severityColor

    $meta.Cell(1,3).Range.Text = 'Priority'
    $meta.Cell(1,3).Range.Font.Bold = 1
    $meta.Cell(1,3).Shading.BackgroundPatternColor = $cLight
    $meta.Cell(1,4).Range.Text = $priority
    $meta.Cell(1,4).Range.Font.Bold = 1
    $word.Selection.EndKey(6) | Out-Null
    $sel.TypeParagraph()

    Add-Para 'Steps to Reproduce' 12 $true $cNavy 'left' 4
    $sel.Range.ListFormat.ApplyNumberDefault()
    foreach ($st in $steps) {
        $sel.Font.Bold = 0; $sel.Font.Size = 11; $sel.Font.Color = 0
        $sel.TypeText($st)
        $sel.TypeParagraph()
    }
    $sel.Range.ListFormat.RemoveNumbers()

    # Detail table
    $det = $doc.Tables.Add($sel.Range, 4, 2)
    $det.Borders.Enable = $true
    $det.Borders.OutsideColor = $cBorder
    $det.Borders.InsideColor = $cBorder
    $det.Columns.Item(1).PreferredWidth = 130
    $det.Columns.Item(2).PreferredWidth = 360
    $det.Range.Font.Size = 11

    $detRows = @(
        @('Actual Result',  $actual,  $cRed),
        @('Expected Result',$expected,$cGreen),
        @('Impact',         $impact,  $cAmber),
        @('Reproducibility',$repro,   $cNavy)
    )
    for ($i=0;$i -lt $detRows.Count;$i++){
        $r = $i+1
        $c1 = $det.Cell($r,1).Range
        $c1.Text = $detRows[$i][0]
        $c1.Font.Bold = 1
        $c1.Font.Color = $detRows[$i][2]
        $c1.Shading.BackgroundPatternColor = $cLight
        $det.Cell($r,2).Range.Text = $detRows[$i][1]
    }
    $word.Selection.EndKey(6) | Out-Null
    $sel.TypeParagraph()

    Add-Para 'Evidence' 12 $true $cNavy 'left' 4
    $hasLinks = -not ($evidence.Count -eq 0 -or ($evidence.Count -eq 1 -and [string]::IsNullOrWhiteSpace($evidence[0])))
    $hasShots = $screenshots.Count -gt 0

    if (-not $hasLinks -and -not $hasShots) {
        $sel.Font.Italic = 1; $sel.Font.Color = $cGray; $sel.Font.Size = 11; $sel.Font.Bold = 0
        $sel.TypeText('No evidence attached for this defect.')
        $sel.Font.Italic = 0; $sel.Font.Color = 0
        $sel.TypeParagraph()
    }

    if ($hasLinks) {
        foreach ($ev in $evidence) {
            if ([string]::IsNullOrWhiteSpace($ev)) { continue }
            $sel.Range.ListFormat.ApplyBulletDefault()
            $sel.Font.Bold = 0; $sel.Font.Size = 10; $sel.Font.Color = $cAccent
            $sel.TypeText($ev)
            $sel.TypeParagraph()
            $sel.Range.ListFormat.RemoveNumbers()
        }
        $sel.Font.Color = 0
    }

    if ($hasShots) {
        for ($si = 0; $si -lt $screenshots.Count; $si++) {
            $imgPath = $screenshots[$si]
            if (-not (Test-Path $imgPath)) { continue }
            $sel.ParagraphFormat.Alignment = 1   # center
            $sel.ParagraphFormat.SpaceBefore = 6
            $sel.ParagraphFormat.SpaceAfter = 2
            $shape = $sel.InlineShapes.AddPicture($imgPath, $false, $true)
            # Constrain width to ~6.0in (page = ~6.9in usable); preserve aspect ratio
            $maxW = $word.InchesToPoints(6.0)
            if ($shape.Width -gt $maxW) {
                $ratio = $shape.Height / $shape.Width
                $shape.Width = $maxW
                $shape.Height = $maxW * $ratio
            }
            $sel.TypeParagraph()
            # Caption
            $sel.Font.Italic = 1; $sel.Font.Size = 9; $sel.Font.Color = $cGray; $sel.Font.Bold = 0
            $sel.ParagraphFormat.Alignment = 1
            $sel.TypeText("Figure: $id - Screenshot $($si + 1)")
            $sel.Font.Italic = 0; $sel.Font.Color = 0
            $sel.TypeParagraph()
            $sel.ParagraphFormat.Alignment = 0
        }
    }
}

Add-Bug -id 'BUG-01' `
    -title 'Request Demo Button Fails to Open Consistently Across Website Navigation' `
    -severity 'Critical' -severityColor $cRed -priority 'High' `
    -steps @(
        'Open the homepage.',
        'Click the Request Demo button - the modal opens successfully.',
        'Close the modal.',
        'Navigate to another page using navbar or footer links.',
        'Click Request Demo again on the new page.'
    ) `
    -actual 'Request Demo works correctly on the homepage initially, but after navigating to other pages the modal stops opening. In some cases it opens only once and fails on repeated clicks.' `
    -expected 'The Request Demo modal should open consistently every time the user clicks the button, regardless of the current page or number of clicks.' `
    -impact 'Primary business conversion flow is affected; users are blocked from requesting a demo, which directly impacts lead generation.' `
    -repro 'Frequently reproducible' `
    -evidence @(
        'https://drive.google.com/file/d/1Lj3k9DC_fhzo8yfXSK1mSKfpijr2rT3t/view?usp=sharing',
        'https://drive.google.com/file/d/1zkPX7HkNsiZbCrc6PgY3YBlsIn694p2H/view?usp=sharing'
    ) `
    -screenshots @("$imgDir\image1.png")

Add-Bug -id 'BUG-02' `
    -title 'Subscribe Button Does Not Perform Any Action After Email Submission' `
    -severity 'High' -severityColor $cAmber -priority 'High' `
    -steps @(
        'Open the homepage.',
        'Navigate to the Resources page.',
        'Scroll to the Subscribe section.',
        'Enter a valid email address.',
        'Click the Subscribe button.'
    ) `
    -actual 'The Subscribe button is clickable but no action is triggered. No confirmation message, loading state, or error response is displayed to the user.' `
    -expected 'System should process the subscription request and display a success confirmation or an appropriate error message.' `
    -impact 'Users cannot subscribe successfully, directly affecting customer engagement and the marketing/newsletter funnel.' `
    -repro '100% reproducible' `
    -evidence @('https://drive.google.com/file/d/1e7t7rXfv2tEMcWyXverfdYwSPAC9UrUH/view?usp=sharing') `
    -screenshots @("$imgDir\image2.png")

Add-Bug -id 'BUG-03' `
    -title 'Navigation Bar Disappears In Mobile Responsive View' `
    -severity 'High' -severityColor $cAmber -priority 'High' `
    -steps @(
        'Open the homepage.',
        'Open browser developer tools.',
        'Switch to mobile responsive mode.',
        'Select a mobile viewport (e.g. iPhone, Pixel).',
        'Observe the navigation bar.'
    ) `
    -actual 'The navigation bar disappears completely in mobile responsive mode and no hamburger menu is rendered.' `
    -expected 'Website should display a responsive navigation bar or a hamburger menu that exposes all primary navigation links on mobile devices.' `
    -impact 'Mobile users cannot navigate the website, causing major usability issues and potential loss of mobile traffic.' `
    -repro '100% reproducible' `
    -evidence @('https://drive.google.com/file/d/1IXK5Laz78Ag6MUdFqc2mB9QCV8UiiHur/view?usp=sharing') `
    -screenshots @("$imgDir\image3.png", "$imgDir\image4.png")

Add-Bug -id 'BUG-04' `
    -title 'Login Form Accepts Invalid Email Format Without Proper Validation' `
    -severity 'Medium-High' -severityColor $cAmber -priority 'High' `
    -steps @(
        'Open the website.',
        'Click the Log In button.',
        'Enter an invalid email format such as test@gmail (missing TLD).',
        'Click Continue.'
    ) `
    -actual 'System accepts the invalid email format and allows the user to proceed without surfacing any validation error.' `
    -expected 'System should validate the email format on the client side and prevent the user from proceeding with invalid input, displaying a clear inline error message.' `
    -impact 'Improper validation affects authentication flow reliability, allows incorrect data submission, and may cause downstream errors.' `
    -repro '100% reproducible' `
    -evidence @('https://drive.google.com/file/d/1SNFuHyUsk3BArh2xzes5lOh66-EcybET/view?usp=sharing') `
    -screenshots @("$imgDir\image5.png", "$imgDir\image6.png")

Add-Bug -id 'BUG-05' `
    -title 'Login Page Does Not Provide Registration or Sign Up Option for New Users' `
    -severity 'Medium' -severityColor $cAccent -priority 'Medium-High' `
    -steps @(
        'Open the website.',
        'Click the Log In button.',
        'Observe the login page interface.'
    ) `
    -actual 'Login page only provides sign-in options: Email input field, Continue button, Continue with Google, and Continue with GitHub. There is no visible Sign Up, Register, or Create Account option for new users.' `
    -expected 'Login page should provide a registration or sign-up option for new users. If account creation is restricted (invite-only/B2B), the website should clearly communicate that.' `
    -impact 'New users may not understand how to create an account, causing onboarding confusion and a poor first-time user experience.' `
    -repro '100% reproducible' `
    -evidence @('') `
    -screenshots @("$imgDir\image5.png")

# ===================== CONCLUSION =====================
$sel.InsertBreak(7)
Add-Heading 'Conclusion' 1
Add-Para 'During testing, multiple issues were identified that affect website functionality, responsive behavior, form validation, and user onboarding experience.' -align 'justify'
Add-Para 'The most critical issue identified is the inconsistent Request Demo functionality, which directly impacts the primary user conversion flow and should be prioritized for an immediate fix. The Subscribe action and missing mobile navigation also significantly degrade user engagement and accessibility.' -align 'justify'
Add-Para 'All reported issues are reproducible with the steps and evidence provided. Addressing these defects will measurably improve the website''s usability, reliability, and overall user experience.' -align 'justify'

Add-Heading 'Recommendations' 2
foreach ($r in @(
    'Prioritize BUG-01 (Request Demo) as a P0 hotfix - it blocks the primary conversion path.',
    'Implement client- and server-side validation for the Subscribe and Login forms.',
    'Introduce a responsive hamburger menu and validate breakpoints on real mobile devices.',
    'Add a clearly visible Sign Up / Create Account flow, or explicit messaging if access is restricted.',
    'Add automated regression coverage (e.g. Playwright) for the demo modal and authentication flows.'
)) { Add-Bullet $r }

Add-Para '' 11 $false 0 'left' 12
Add-Para '— End of Report —' 11 $true $cGray 'center' 6

# Save
$wdFormatDocumentDefault = 16
$doc.SaveAs([ref]$outPath, [ref]$wdFormatDocumentDefault)
$doc.Close()
$word.Quit()

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($sel) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
[GC]::Collect(); [GC]::WaitForPendingFinalizers()

Write-Output "Report generated: $outPath"
