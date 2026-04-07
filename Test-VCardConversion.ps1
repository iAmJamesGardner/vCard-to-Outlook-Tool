#Requires -Version 5.1
# =============================================================================
# Test-VCardConversion.ps1
# Automated test suite for VCardCore.ps1 against samples.vcf
# Run:  powershell.exe -NoProfile -File "Test-VCardConversion.ps1"
# =============================================================================

$ErrorActionPreference = 'Stop'

# ── Load core ─────────────────────────────────────────────────────────────────
$corePath = Join-Path $PSScriptRoot 'VCardCore.ps1'
$samplePath = Join-Path $PSScriptRoot 'samples.vcf'

if (-not (Test-Path $corePath))   { throw "VCardCore.ps1 not found." }
if (-not (Test-Path $samplePath)) { throw "samples.vcf not found." }

. $corePath

# ── Test harness ──────────────────────────────────────────────────────────────
$passed = 0; $failed = 0
$results = [System.Collections.Generic.List[PSCustomObject]]::new()

function Test-Case {
    param([string]$Name, [scriptblock]$Test)
    try {
        $msg = & $Test
        if (-not $msg) { $msg = 'OK' }
        $script:passed++
        $results.Add([PSCustomObject]@{ Status='PASS'; Name=$Name; Detail=$msg })
    } catch {
        $script:failed++
        $results.Add([PSCustomObject]@{ Status='FAIL'; Name=$Name; Detail=$_.Exception.Message })
    }
}

function Assert-True  ([bool]$Cond, [string]$Msg) { if (-not $Cond) { throw $Msg } }
function Assert-Equal ([object]$A,  [object]$B,  [string]$Msg) {
    if ($A -ne $B) { throw "$Msg  (expected '$B', got '$A')" }
}
function Assert-Contains ([string]$Haystack, [string]$Needle, [string]$Msg) {
    if ($Haystack -notmatch [regex]::Escape($Needle)) { throw "$Msg  (looking for '$Needle')" }
}

# =============================================================================
# Run conversion
# =============================================================================
Write-Host "`nvCard Converter - Test Suite" -ForegroundColor Cyan
Write-Host ("=" * 60)
Write-Host "Sample file: $samplePath"

$outDir = Join-Path $env:TEMP "vCardTest_$(Get-Date -f 'yyyyMMdd_HHmmss')"
$null = New-Item -ItemType Directory -Path $outDir -Force

$sw = [System.Diagnostics.Stopwatch]::StartNew()

$result = Convert-VCFFile `
    -VCFPath         $samplePath `
    -OutputDirectory $outDir `
    -IPhoneOnly      $false `
    -ImportToOutlook $false

$sw.Stop()

Write-Host "Conversion completed in $($sw.ElapsedMilliseconds) ms`n"

# Import the full CSV for inspection
$fullCSV  = Import-Csv -Path $result.FullCSVPath  -Encoding UTF8
$dedupCSV = Import-Csv -Path $result.DedupCSVPath -Encoding UTF8

# =============================================================================
# TC-01  Output folder and 3 mandatory files
# =============================================================================
Test-Case 'TC-01  Three output files exist' {
    Assert-True (Test-Path $result.OutputFolder)    "Output folder missing"
    Assert-True (Test-Path $result.VCFCopyPath)     "VCF copy missing"
    Assert-True (Test-Path $result.FullCSVPath)     "Full CSV missing"
    Assert-True (Test-Path $result.DedupCSVPath)    "Dedup CSV missing"
    "Folder: $($result.OutputFolder)"
}

# =============================================================================
# TC-02  Correct total contact count
# =============================================================================
Test-Case 'TC-02  13 contacts parsed from samples.vcf' {
    Assert-Equal $result.TotalParsed 13 "Total parsed count"
    "$($result.TotalParsed) contacts"
}

# =============================================================================
# TC-03  Deduplication reduces count by 1
# =============================================================================
Test-Case 'TC-03  Duplicate detection (contacts #2 and #10 merged)' {
    Assert-Equal $result.DedupCount 12 "Expected 12 unique contacts"
    Assert-Equal $result.DuplicatesRemoved 1 "Expected 1 duplicate removed"
    "$($result.DedupCount) unique / $($result.DuplicatesRemoved) merged"
}

# =============================================================================
# TC-04  CSV column headers match Outlook spec exactly
# =============================================================================
Test-Case 'TC-04  CSV headers are Outlook-compatible' {
    $csvHeaders = $fullCSV[0].PSObject.Properties.Name
    $missing = $script:OutlookCSVHeaders.Where({ $_ -notin $csvHeaders })
    Assert-True ($missing.Count -eq 0) "Missing columns: $($missing -join ', ')"
    "$($csvHeaders.Count) columns present"
}

# =============================================================================
# TC-05  Basic contact (contact #1) - minimal fields
# =============================================================================
Test-Case 'TC-05  Basic contact fields (John Smith)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'John' -and $_.'Last Name' -eq 'Smith' }) | Select-Object -First 1
    Assert-True ($null -ne $c)               "John Smith not found in CSV"
    Assert-Equal $c.'Mobile Phone' '+1 (555) 100-0001' "Mobile phone"
    Assert-Equal $c.'Email Address' 'john.smith@email.com' "Email"
}

# =============================================================================
# TC-06  Full contact (Emily Johnson) - all primary fields
# =============================================================================
Test-Case 'TC-06  Full contact fields (Emily Johnson)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'Emily' -and $_.'Last Name' -eq 'Johnson' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Emily Johnson not found"
    Assert-Equal $c.Nickname    'Em'                     "Nickname"
    Assert-Equal $c.Company     'Acme Technologies'      "Company"
    Assert-Equal $c.Department  'Product Management'     "Department"
    Assert-Equal $c.'Job Title' 'Senior Product Manager' "Job Title"
    Assert-Equal $c.'Mobile Phone' '+1 (555) 200-0001'  "Mobile"
    Assert-Equal $c.'Business Phone' '+1 (555) 200-0002' "Business phone"
    Assert-Equal $c.'Home Phone'    '+1 (555) 200-0003' "Home phone"
    Assert-Equal $c.'Email Address'   'emily.johnson@acme.com' "Email 1"
    Assert-Equal $c.'Email 2 Address' 'emily@personal.net'    "Email 2"
    Assert-Equal $c.Birthday    '3/22/1988' "Birthday"
    Assert-Equal $c.Anniversary '6/14/2015' "Anniversary"
    Assert-Equal $c.Spouse      'Michael Johnson' "Spouse"
    Assert-Equal $c.'Business Street' '500 Tech Park Drive' "Business street"
    Assert-Equal $c.'Business City'   'San Francisco'       "Business city"
    Assert-Equal $c.'Home Street' '742 Evergreen Terrace' "Home street"
}

# =============================================================================
# TC-07  Phone overflow - extra phones land in Notes
# =============================================================================
Test-Case 'TC-07  Phone overflow to Notes (Robert Brown - 10 phones)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'Robert' -and $_.'Last Name' -eq 'Brown' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Robert Brown not found"
    # 2nd mobile should overflow since only 1 Mobile Phone slot
    Assert-Contains $c.Notes '555) 300-0002' "2nd mobile should be in Notes"
    # Home Phone + Home Phone 2 are filled; 3rd home number overflows
    Assert-Contains $c.Notes '555) 300-0007' "3rd home number should be in Notes"
    "Notes: $($c.Notes.Substring(0,[Math]::Min(80,$c.Notes.Length)))..."
}

# =============================================================================
# TC-08  Email overflow - 4th and 5th emails land in Notes
# =============================================================================
Test-Case 'TC-08  Email overflow to Notes (Sarah Davis - 5 emails)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'Sarah' -and $_.'Last Name' -eq 'Davis' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Sarah Davis not found"
    Assert-Equal $c.'Email Address'   'sarah.davis@work.com'  "Email slot 1"
    Assert-Equal $c.'Email 2 Address' 'sdavis@gmail.com'      "Email slot 2"
    Assert-Equal $c.'Email 3 Address' 'sarah@freelance.net'   "Email slot 3"
    Assert-Contains $c.Notes 's.davis@university.edu'        "Email 4 in Notes"
    Assert-Contains $c.Notes 'sarah.davis.backup@proton.me'  "Email 5 in Notes"
}

# =============================================================================
# TC-09  Address overflow - 4th address lands in Notes
# =============================================================================
Test-Case 'TC-09  Address overflow to Notes (Michael Wilson - 4 addresses)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'Michael' -and $_.'Last Name' -eq 'Wilson' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Michael Wilson not found"
    Assert-Equal $c.'Business Street' '1 Rockefeller Plaza' "Business address"
    Assert-Equal $c.'Home Street'     '88 Central Park West' "Home address"
    Assert-Equal $c.'Other Street'    '200 Ocean Drive'      "Other address"
    Assert-Contains $c.Notes 'Rue de Rivoli' "4th address (Paris) in Notes"
}

# =============================================================================
# TC-10  Custom X- fields land in Notes
# =============================================================================
Test-Case 'TC-10  Custom fields in Notes (Jessica Taylor - social profiles)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'Jessica' -and $_.'Last Name' -eq 'Taylor' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Jessica Taylor not found"
    Assert-Contains $c.Notes 'jtaylor_design' "Twitter in Notes"
    Assert-Contains $c.Notes 'jessicataylor'  "LinkedIn or Instagram in Notes"
    Assert-Contains $c.Notes 'studio12.co'    "2nd URL in Notes"
}

# =============================================================================
# TC-11  iPhone-only filter
# =============================================================================
Test-Case 'TC-11  iPhone-only filter isolates read-only contact (Chris Anderson)' {
    # Re-run with iPhoneOnly = true
    $iPhoneResult = Convert-VCFFile `
        -VCFPath         $samplePath `
        -OutputDirectory $outDir `
        -IPhoneOnly      $true `
        -ImportToOutlook $false
    $iPhoneCSV = Import-Csv -Path $iPhoneResult.FullCSVPath -Encoding UTF8
    Assert-Equal $iPhoneResult.TotalParsed 1 "Expected exactly 1 iPhone contact (Chris Anderson)"
    $c = $iPhoneCSV | Select-Object -First 1
    Assert-Equal $c.'First Name' 'Chris' "First name should be Chris"
    "Filtered to $($iPhoneResult.TotalParsed) contact(s)"
}

# =============================================================================
# TC-12  International / UTF-8 contact
# =============================================================================
Test-Case 'TC-12  UTF-8 / international contact (José García)' {
    # Name has accented chars from QP encoding
    $c = $fullCSV.Where({ $_.'Last Name' -match 'Garc' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "García not found"
    Assert-True ($c.'First Name'.Length -gt 0) "First name should not be empty"
    "First='$($c.'First Name')' Last='$($c.'Last Name')'"
}

# =============================================================================
# TC-13  Birthday and Anniversary formatting
# =============================================================================
Test-Case 'TC-13  Birthday and Anniversary formatted as M/d/yyyy (Patricia Lee)' {
    $c = $fullCSV.Where({ $_.'First Name' -eq 'Patricia' -and $_.'Last Name' -eq 'Lee' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Patricia Lee not found"
    Assert-Equal $c.Birthday    '11/8/1975' "Birthday format"
    Assert-Equal $c.Anniversary '7/4/2001'  "Anniversary format"
    Assert-Equal $c.Spouse      'Thomas Lee' "Spouse field"
}

# =============================================================================
# TC-14  Corporate contact - prefix, suffix, main phone, car phone
# =============================================================================
Test-Case 'TC-14  Corporate contact fields (Dr. Carlos Martinez MD)' {
    $c = $fullCSV.Where({ $_.'Last Name' -eq 'Martinez' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Carlos Martinez not found"
    Assert-Equal $c.Title  'Dr.'  "Title/prefix"
    Assert-Equal $c.Suffix 'MD'   "Suffix"
    Assert-Equal $c.'Business Phone'   '+1 (555) 110-0001' "Business Phone 1"
    Assert-Equal $c.'Business Phone 2' '+1 (555) 110-0002' "Business Phone 2"
    Assert-Equal $c.'Mobile Phone'     '+1 (555) 110-0003' "Mobile"
    Assert-Equal $c.'Business Fax'     '+1 (555) 110-0004' "Business Fax"
    Assert-Equal $c.'Primary Phone'    '+1 (555) 110-9999' "Primary Phone (main)"
    Assert-Equal $c.'Car Phone'        '+1 (555) 110-0005' "Car Phone"
    Assert-Equal $c.Pager              '+1 (555) 110-0006' "Pager"
}

# =============================================================================
# TC-15  Company-only contact (no personal name)
# =============================================================================
Test-Case 'TC-15  Company-only contact (Nexus Ventures LLC)' {
    $c = $fullCSV.Where({ $_.Company -eq 'Nexus Ventures LLC' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Nexus Ventures not found"
    Assert-Equal $c.'Company Main Phone' '+1 (555) 130-0001' "Main company phone"
    Assert-Equal $c.'Business Fax'       '+1 (555) 130-0002' "Business fax"
    Assert-Equal $c.'Web Page'           'https://nexusventures.com' "Web page"
}

# =============================================================================
# TC-16  Duplicate merge preserves data from both records
# =============================================================================
Test-Case 'TC-16  Merged duplicate retains notes from both records' {
    # In deduped CSV, Emily Johnson appears once - notes should include both originals
    $c = $dedupCSV.Where({ $_.'First Name' -eq 'Emily' -and $_.'Last Name' -eq 'Johnson' }) | Select-Object -First 1
    Assert-True ($null -ne $c) "Emily Johnson not found in dedup CSV"
    # The merged note should contain content from BOTH records
    Assert-Contains $c.Notes 'enterprise deals' "Original note present"
    Assert-Contains $c.Notes 'Duplicate source' "Merged note present"
}

# =============================================================================
# TC-17  Parse time reasonable for 13 contacts
# =============================================================================
Test-Case 'TC-17  Performance - parse time under 5000 ms for 13 contacts' {
    Assert-True ($result.ParseTimeMs -lt 5000) "Parse took $($result.ParseTimeMs) ms"
    "$($result.ParseTimeMs) ms"
}

# =============================================================================
# TC-18  UTF-8 BOM present in CSV (required for Outlook Web)
# =============================================================================
Test-Case 'TC-18  CSV files written with UTF-8 BOM' {
    $bytes = [System.IO.File]::ReadAllBytes($result.FullCSVPath)
    $hasBOM = $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
    Assert-True $hasBOM "UTF-8 BOM (EF BB BF) not found at start of file"
    "BOM: EF BB BF confirmed"
}

# =============================================================================
# TC-19  Environment stamp generates non-empty string
# =============================================================================
Test-Case 'TC-19  Environment stamp is non-empty' {
    $stamp = Get-EnvironmentStamp -ScriptPath $PSScriptRoot
    Assert-True ($stamp.Display.Length -gt 5) "Stamp too short: '$($stamp.Display)'"
    Assert-True ($stamp.Label -in @('PROD','UAT','QA','DEV','N/A')) "Bad label: $($stamp.Label)"
    "$($stamp.Label) - $($stamp.Display)"
}

# =============================================================================
# TC-20  Parallel threshold respects $script:ParallelThreshold
# =============================================================================
Test-Case 'TC-20  ParallelThreshold variable is set correctly' {
    Assert-True ($script:ParallelThreshold -gt 0) "Threshold must be > 0"
    "Threshold = $($script:ParallelThreshold) contacts"
}

# =============================================================================
# Summary
# =============================================================================
Write-Host ""
Write-Host ("=" * 60)
Write-Host "Results:" -ForegroundColor White

foreach ($r in $results) {
    $colour = if ($r.Status -eq 'PASS') { 'Green' } else { 'Red' }
    Write-Host ("  [{0}] {1}" -f $r.Status, $r.Name) -ForegroundColor $colour
    if ($r.Status -eq 'FAIL' -or $r.Detail -ne 'OK') {
        Write-Host ("         {0}" -f $r.Detail) -ForegroundColor DarkGray
    }
}

Write-Host ""
Write-Host ("=" * 60)
$colour = if ($failed -eq 0) { 'Green' } else { 'Yellow' }
Write-Host ("TOTAL: {0} passed, {1} failed" -f $passed, $failed) -ForegroundColor $colour
Write-Host "Output in: $outDir"
Write-Host ""

# Exit with non-zero code if any tests failed (useful for CI)
exit $failed
