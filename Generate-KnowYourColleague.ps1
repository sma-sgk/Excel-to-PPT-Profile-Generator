<#
.SYNOPSIS
  Populate a PowerPoint template from an Excel table and images (PowerShell script).

.PARAMETER ExcelPath
  Path to the Excel workbook (e.g. "C:\path\Know Your Colleague.xlsx").

.PARAMETER TableName
  Name of the Excel Table (ListObject) to read (required).

.PARAMETER TemplatePptPath
  Path to the PowerPoint template (e.g. "C:\path\GCC_AssociateInfo_Template.pptx").

.PARAMETER ImagesFolder
  Folder containing associate images (filenames include the associate Full Name).

.PARAMETER OutputPptPath
  (Optional) Output path for the generated PPTX. If omitted, creates next to template with suffix "_Generated.pptx".

.PARAMETER TemplateSlideIndex
  (Optional) Slide index in the template to duplicate for each associate (default 1).

.EXAMPLE
  .\Generate-KnowYourColleague.ps1 -ExcelPath "C:\Data\Know Your Colleague.xlsx" -TableName "AssociatesTable" -TemplatePptPath "C:\Templates\GCC_AssociateInfo_Template.pptx" -ImagesFolder "C:\Images" -OutputPptPath "C:\Output\KYC.pptx"
#>

param(
    [Parameter(Mandatory=$true)] [string]$ExcelPath,
    [Parameter(Mandatory=$true)] [string]$TableName,
    [Parameter(Mandatory=$true)] [string]$TemplatePptPath,
    [Parameter(Mandatory=$true)] [string]$ImagesFolder,
    [string]$OutputPptPath = "",
    [int]$TemplateSlideIndex = 1,
    [switch]$DumpTemplateShapes
)

function Normalize-ForMatch {
    param([string]$s)
    if ($null -eq $s) { return "" }
    $s = $s.ToLowerInvariant()
    # remove diacritics and non-alphanumeric
    $s = $s -replace '\p{M}',''   # combine marks
    $s = $s -replace '[^a-z0-9]',''
    return $s
}

# mapping between placeholder names and Excel headers
$mapping = @{
    "Text Placeholder 1"   = "Full Name"
    "Text Placeholder 3"    = "Full Name"
    "Text Placeholder 4" = "Designation / Role"
    "Text Placeholder 5"     = "SMA Experience"
    "Text Placeholder 6"     = "Overall Career Experience"
    "Text Placeholder 7"   = "Educational Qualification"
    "Text Placeholder 8"   = "Key Technical / Functional Skills"
    "Text Placeholder 9"  = "Soft Skills"
    "Text Placeholder 10" = "Areas of Interest"
    "Text Placeholder 11"  = "Key Achievements"
}

# image matching extensions
$imageExts = @("*.jpg","*.jpeg","*.png","*.bmp","*.gif","*.tiff","*.webp")

if ([string]::IsNullOrWhiteSpace($OutputPptPath)) {
    $dir = Split-Path -Path $TemplatePptPath -Parent
    $base = [IO.Path]::GetFileNameWithoutExtension($TemplatePptPath)
    $OutputPptPath = Join-Path $dir ("{0}_Generated.pptx" -f $base)
}

# Core helper functions (inserted early so they're available before any usage)
function Get-ShapesRecursive {
    param($shapes)
    $result = @()
    foreach ($shape in $shapes) {
        $result += $shape
        try {
            if ($shape.Type -eq 6) { # msoGroup
                $childShapes = Get-ShapesRecursive -shapes $shape.GroupItems
                if ($childShapes) { $result += $childShapes }
            }
        } catch {}
    }
    return $result
}

$slideShapesCache = @{}
function Get-CachedSlideShapes {
    param($slide)
    try { $sid = $slide.SlideID } catch { $sid = [string][guid]::NewGuid() }
    if ($slideShapesCache.ContainsKey($sid)) { return $slideShapesCache[$sid] }
    $shapes = Get-ShapesRecursive -shapes $slide.Shapes
    $slideShapesCache[$sid] = $shapes
    return $shapes
}

function Find-ImagePlaceholder {
    param($slide)
    foreach ($shape in Get-CachedSlideShapes -slide $slide) {
        try {
            $ptype = $null
            try { $ptype = $shape.PlaceholderFormat.Type } catch {}
            if ($ptype -eq 18) { return $shape }
        } catch {}
        try {
            if (-not $shape.HasTextFrame -or -not $shape.TextFrame.HasText) {
                if ($shape.Type -in 13,1,14,11) { return $shape }
            }
        } catch {}
    }
    return $null
}

function Find-ShapeForKey {
    param($slide, $key)
    if (-not $key) { return $null }
    $ph = $key.ToString(); $phLower = $ph.ToLowerInvariant()
    $braced1 = ("{{" + $ph + "}}").ToLowerInvariant(); $braced2 = ("{{ " + $ph + " }}").ToLowerInvariant()
    $shapes = Get-CachedSlideShapes -slide $slide
    foreach ($shape in $shapes) {
        try { if ($shape.Name -and $shape.Name.ToString().ToLowerInvariant().Contains($phLower)) { return $shape } } catch {}
        try { if ($shape.AlternativeText -and $shape.AlternativeText.ToString().ToLowerInvariant().Contains($phLower)) { return $shape } } catch {}
        try { if ($shape.HasTextFrame -and $shape.TextFrame -ne $null -and $shape.TextFrame.HasText) { $txt = $shape.TextFrame.TextRange.Text.ToString().ToLowerInvariant(); if ($txt.Contains($phLower) -or $txt.Contains($braced1) -or $txt.Contains($braced2)) { return $shape } } } catch {}
        try { $tagVal = $shape.Tags.Item($key) 2>$null; if ($tagVal) { return $shape } } catch {}
    }
    return $null
}

function Find-ImageFile {
    param([string]$fullName)
    if ([string]::IsNullOrWhiteSpace($fullName)) { return $null }
    $nFull = Normalize-ForMatch $fullName
    # try cached global list if exists
    try { if ($imageCandidates -and $imageCandidates.Count -gt 0) { $candidates = $imageCandidates } else { $candidates = @(); foreach ($ext in $imageExts) { $candidates += Get-ChildItem -Path $ImagesFolder -Filter $ext -File -ErrorAction SilentlyContinue } } } catch { $candidates = @(); foreach ($ext in $imageExts) { $candidates += Get-ChildItem -Path $ImagesFolder -Filter $ext -File -ErrorAction SilentlyContinue } }
    if ($candidates.Count -eq 0) { return $null }
    foreach ($f in $candidates) { if ((Normalize-ForMatch $f.BaseName) -like "*$nFull*") { return $f.FullName } }
    $parts = $fullName -split '\s+' | Where-Object {$_ -ne ""}
    foreach ($p in $parts) { $np = Normalize-ForMatch $p; foreach ($f in $candidates) { if ((Normalize-ForMatch $f.BaseName) -like "*$np*") { return $f.FullName } } }
    return $candidates[0].FullName
}

# Start Excel COM
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$wb = $xl.Workbooks.Open((Resolve-Path $ExcelPath).Path)

# find the named table (ListObject) across worksheets
$lo = $null
$wsWithTable = $null
foreach ($sheet in $wb.Worksheets) {
    try {
        foreach ($t in $sheet.ListObjects) {
            if ($t.Name -eq $TableName) { $lo = $t; $wsWithTable = $sheet; break }
        }
    } catch {}
    if ($lo) { break }
}

if (-not $lo) {
    Write-Error "Table '$TableName' not found in workbook. Ensure the table name is correct and the workbook contains a table with that name."
    $wb.Close($false)
    $xl.Quit()
    exit 1
}

# build header map from the table's ListColumns
$headerMap = @{}
for ($i = 1; $i -le $lo.ListColumns.Count; $i++) {
    $colName = $lo.ListColumns.Item($i).Name
    if (-not [string]::IsNullOrWhiteSpace($colName)) {
        $headerMap[$colName] = $i
    }
}

# get DataBodyRange and counts
$dataRange = $lo.DataBodyRange
if ($dataRange -eq $null) {
    Write-Output "Table '$TableName' contains no data. Nothing to do."
    $wb.Close($false)
    $xl.Quit()
    exit 0
}
$rowCount = $dataRange.Rows.Count
$colCount = $dataRange.Columns.Count

# Start PowerPoint COM
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$pres = $ppt.Presentations.Open((Resolve-Path $TemplatePptPath).Path, [Microsoft.Office.Core.MsoTriState]::msoFalse, $true, $true)

# If the user wants to dump template shapes for inspection, list them and exit
function Dump-TemplateSlideShapes {
    param($slide)
    $i = 0
    foreach ($s in Get-ShapesRecursive -shapes $slide.Shapes) {
        $i++
        $name = ""; $alt = ""; $text = ""
        try { $name = $s.Name } catch {}
        try { $alt = $s.AlternativeText } catch {}
        try { if ($s.HasTextFrame -and $s.TextFrame.HasText) { $text = $s.TextFrame.TextRange.Text } } catch {}
        Write-Output "[$i] Name: '$name' | AltText: '$alt' | TextPreview: '$(([string]$text).Substring(0,[math]::Min(60,$text.Length)))' | Type: $($s.Type)"
    }
}

# If the template has no slides (only masters/layouts), create a slide from the first custom layout so we can duplicate it
if ($pres.Slides.Count -eq 0) {
    try {
        $layout = $pres.SlideMaster.CustomLayouts.Item(1)
        $pres.Slides.AddSlide(1, $layout) | Out-Null
    } catch {
        Write-Error "Template has no slides and no usable custom layout. Add a slide to the template or choose a different template."
        $pres.Close()
        $ppt.Quit()
        $wb.Close($false)
        $xl.Quit()
        exit 1
    }
}

# If requested, dump shapes of the template slide and exit so user can map placeholders
if ($DumpTemplateShapes) {
    $templateSlide = $pres.Slides.Item($TemplateSlideIndex)
    Write-Output "Dumping shapes for template slide $TemplateSlideIndex..."
    Dump-TemplateSlideShapes -slide $templateSlide
    $pres.Close()
    $ppt.Quit()
    $wb.Close($false)
    $xl.Quit()
    exit 0
}

# Ensure TemplateSlideIndex is within bounds
if ($TemplateSlideIndex -lt 1 -or $TemplateSlideIndex -gt $pres.Slides.Count) {
    Write-Verbose "TemplateSlideIndex $TemplateSlideIndex out of range, defaulting to 1"
    $TemplateSlideIndex = 1
}

# precompute image candidates and token list
$imageCandidates = @()
foreach ($ext in $imageExts) { $imageCandidates += Get-ChildItem -Path $ImagesFolder -Filter $ext -File -ErrorAction SilentlyContinue }
$mappingKeys = $mapping.Keys
$tokens = @()
foreach ($k in $mappingKeys) {
    $tokens += $k.ToLowerInvariant()
    $tokens += ("{{" + $k + "}}").ToLowerInvariant()
    $tokens += ("{{ " + $k + " }}").ToLowerInvariant()
}

# optimized Find-ShapeForKey using cached slide shapes
function Find-ShapeForKey {
    param($slide, $key)
    if (-not $key) { return $null }
    $ph = $key.ToString()
    $phLower = $ph.ToLowerInvariant()
    $braced1 = ("{{" + $ph + "}}").ToLowerInvariant()
    $braced2 = ("{{ " + $ph + " }}").ToLowerInvariant()

    function Search-InShapesArray {
        param($shapesArray)
        foreach ($shape in $shapesArray) {
            try { if ($shape.Name -and $shape.Name.ToString().ToLowerInvariant().Contains($phLower)) { return $shape } } catch {}
            try { if ($shape.AlternativeText -and $shape.AlternativeText.ToString().ToLowerInvariant() -match "($phLower|$braced1|$braced2)") { return $shape } } catch {}
            try { if ($shape.HasTextFrame -and $shape.TextFrame -ne $null -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text.ToString().ToLowerInvariant() -match "($phLower|$braced1|$braced2)") { return $shape } } catch {}
            try { $tagVal = $shape.Tags.Item($key) 2>$null; if ($tagVal) { return $shape } } catch {}
        }
        return $null
    }

    $slideShapes = Get-CachedSlideShapes -slide $slide
    $found = Search-InShapesArray -shapesArray $slideShapes
    if ($found) { return $found }

    try { if ($slide.CustomLayout -ne $null) { $found = Search-InShapesArray -shapesArray (Get-ShapesRecursive -shapes $slide.CustomLayout.Shapes); if ($found) { return $found } } } catch {}
    try { foreach ($cl in $pres.SlideMaster.CustomLayouts) { $found = Search-InShapesArray -shapesArray (Get-ShapesRecursive -shapes $cl.Shapes); if ($found) { return $found } } } catch {}
    try { $found = Search-InShapesArray -shapesArray (Get-ShapesRecursive -shapes $pres.SlideMaster.Shapes); if ($found) { return $found } } catch {}
    return $null
}

# optimized Find-ImageFile using cached candidates
function Find-ImageFile {
    param([string]$fullName)
    if ([string]::IsNullOrWhiteSpace($fullName)) { return $null }
    $nFull = Normalize-ForMatch $fullName
    # try cached global list if exists
    try { if ($imageCandidates -and $imageCandidates.Count -gt 0) { $candidates = $imageCandidates } else { $candidates = @(); foreach ($ext in $imageExts) { $candidates += Get-ChildItem -Path $ImagesFolder -Filter $ext -File -ErrorAction SilentlyContinue } } } catch { $candidates = @(); foreach ($ext in $imageExts) { $candidates += Get-ChildItem -Path $ImagesFolder -Filter $ext -File -ErrorAction SilentlyContinue } }
    if ($candidates.Count -eq 0) { return $null }
    foreach ($f in $candidates) { if ((Normalize-ForMatch $f.BaseName) -like "*$nFull*") { return $f.FullName } }
    $parts = $fullName -split '\s+' | Where-Object {$_ -ne ""}
    foreach ($p in $parts) { $np = Normalize-ForMatch $p; foreach ($f in $candidates) { if ((Normalize-ForMatch $f.BaseName) -like "*$np*") { return $f.FullName } } }
    return $candidates[0].FullName
}

# iterate table rows
for ($r = 1; $r -le $rowCount; $r++) {
    $rowData = @{}
    foreach ($h in $headerMap.Keys) {
        $c = $headerMap[$h]
        # DataBodyRange is 1-based for rows and columns
        $val = $dataRange.Item($r, $c).Value2
        if ($null -eq $val) { $val = "" }
        $rowData[$h] = $val
    }

    $fullName = $null
    if ($rowData.ContainsKey("Full Name")) { $fullName = $rowData["Full Name"] }
    if ([string]::IsNullOrWhiteSpace($fullName)) { continue }

    # duplicate template slide
    $srcSlide = $pres.Slides.Item($TemplateSlideIndex)
    $dupRange = $srcSlide.Duplicate()
    $newSlide = $dupRange.Item(1)

    # track which placeholders we filled
    $filled = @()
    $missing = @()

    # populate text placeholders
    foreach ($ph in $mapping.Keys) {
        $header = $mapping[$ph]
        $value = ""
        if ($rowData.ContainsKey($header)) { $value = $rowData[$header] }
        $value = [string]$value
        $shape = Find-ShapeForKey -slide $newSlide -key $ph
        if ($shape -ne $null) {
            try {
                if ($shape.HasTextFrame -and $shape.TextFrame -ne $null) {
                    $shape.TextFrame.TextRange.Text = $value
                    $filled += $ph
                } else {
                    try { $shape.AlternativeText = $value; $filled += $ph } catch { $missing += $ph }
                }
            } catch { $missing += $ph }
        } else {
            $foundViaContent = $false
            foreach ($s in Get-ShapesRecursive -shapes $newSlide.Shapes) {
                try {
                    if ($s.HasTextFrame -and $s.TextFrame.HasText) {
                        $txt = $s.TextFrame.TextRange.Text
                        if ($txt -and $txt.ToString().ToLowerInvariant().Contains($ph.ToLowerInvariant())) {
                            $s.TextFrame.TextRange.Text = $value
                            $foundViaContent = $true
                            $filled += $ph
                            break
                        }
                    }
                } catch {}
            }
            if (-not $foundViaContent) { $missing += $ph }
        }
    }

    # handle image insertion
    $imagePlaceholder = Find-ImagePlaceholder -slide $newSlide
    if ($imagePlaceholder -ne $null) {
        $imgFile = Find-ImageFile -fullName $fullName
        if ($imgFile) {
            try {
                $left = $imagePlaceholder.Left
                $top = $imagePlaceholder.Top
                $width = $imagePlaceholder.Width
                $height = $imagePlaceholder.Height
                $imagePlaceholder.Delete()
                $newSlide.Shapes.AddPicture($imgFile, $false, $true, $left, $top, $width, $height) | Out-Null
            } catch {
                try { $imagePlaceholder.Fill.UserPicture($imgFile) } catch {}
            }
        }
    } else {
        $altCandidate = Find-ShapeForKey -slide $newSlide -key "Upload your photo"
        if ($altCandidate -ne $null) {
            $imgFile = Find-ImageFile -fullName $fullName
            if ($imgFile) {
                try {
                    $left = $altCandidate.Left; $top = $altCandidate.Top; $width = $altCandidate.Width; $height = $altCandidate.Height
                    $altCandidate.Delete()
                    $newSlide.Shapes.AddPicture($imgFile, $false, $true, $left, $top, $width, $height) | Out-Null
                } catch {}
            }
        }
    }

    # output summary for this row
    Write-Output "Row $r (`$FullName: $fullName): Filled placeholders: $($filled -join ', ')"
    if ($missing.Count -gt 0) { Write-Output "Row $r Missing placeholders: $($missing -join ', ')" }
}

# save and cleanup
# ensure output directory exists
$outDir = Split-Path -Path $OutputPptPath -Parent
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$pres.SaveAs($OutputPptPath)
$pres.Close()
$ppt.Quit()

$wb.Close($false)
$xl.Quit()

# release COM objects
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($dataRange) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($lo) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($wsWithTable) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
[GC]::Collect(); [GC]::WaitForPendingFinalizers()

Write-Output "Presentation generated at: $OutputPptPath"
