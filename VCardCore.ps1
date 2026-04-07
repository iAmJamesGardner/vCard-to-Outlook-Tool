# =============================================================================
# VCardCore.ps1
# Core VCard → Outlook CSV conversion engine  (performance-optimised)
# Shared by all GUI variants. Do not run directly.
# =============================================================================

# Store script root so child runspaces can re-dot-source this file
$script:VCardCoreRoot = $PSScriptRoot

#region ── Constants ──────────────────────────────────────────────────────────

$script:OutlookCSVHeaders = @(
    'Title','First Name','Middle Name','Last Name','Suffix','Nickname',
    'Company','Department','Job Title',
    'Business Street','Business Street 2','Business Street 3',
    'Business City','Business State','Business Postal Code',
    'Business Country/Region','Business PO Box',
    'Home Street','Home Street 2','Home Street 3',
    'Home City','Home State','Home Postal Code',
    'Home Country/Region','Home PO Box',
    'Other Street','Other Street 2','Other Street 3',
    'Other City','Other State','Other Postal Code',
    'Other Country/Region','Other PO Box',
    "Assistant's Phone",'Business Fax','Business Phone','Business Phone 2',
    'Callback','Car Phone','Company Main Phone',
    'Home Fax','Home Phone','Home Phone 2',
    'ISDN','Mobile Phone','Other Fax','Other Phone',
    'Pager','Primary Phone','Radio Phone','TTY/TDD Phone','Telex',
    'Email Address','Email 2 Address','Email 3 Address',
    'Web Page','Notes','Birthday','Anniversary','Spouse'
)

$script:EmailSlots = @('Email Address','Email 2 Address','Email 3 Address')

# Pre-compile hot regex patterns (compiled flag = ~3× faster repeated use)
$script:RE_Blocks  = [regex]::new('(?s)BEGIN:VCARD(.+?)END:VCARD',
    [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:RE_Unfold  = [regex]::new("(?:\r\n|\n)[ \t]",
    [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:RE_CRLF    = [regex]::new("\r\n",
    [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:RE_Group   = [regex]::new('^([^.]+)\.(.+)$',
    [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:RE_Label   = [regex]::new('^_\$\!<(.+)>\!\$_$',
    [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:RE_QP_CRLF = [regex]::new('=\r?\n',
    [System.Text.RegularExpressions.RegexOptions]::Compiled)

# HashSet for O(1) type-token lookups (used in Get-PropTypes hot path)
$script:KnownTypeTokens = [System.Collections.Generic.HashSet[string]]::new(
    [string[]]@('HOME','WORK','CELL','VOICE','FAX','PAGER','CAR','OTHER','PREF',
                'INTERNET','MAIN','IPHONE','MOBILE','X400','DOM','INTL','POSTAL',
                'PARCEL','MSG','ISDN','RADIO','TTYTDD','TELEX'),
    [System.StringComparer]::OrdinalIgnoreCase)

# Threshold above which parallel parsing is used
$script:ParallelThreshold = 500

#endregion

#region ── Environment Stamp ──────────────────────────────────────────────────

function Get-EnvironmentStamp {
    param([string]$ScriptPath)
    if ([string]::IsNullOrWhiteSpace($ScriptPath)) {
        $ScriptPath = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
    }

    # Walk up the path looking for a parent segment named prod / qa / dev / uat.
    # Industry-standard environment colors:
    #   PROD = red    UAT = orange    QA = amber/yellow    DEV = green    N/A = gray
    $parts  = $ScriptPath -split '[\\/]' | Where-Object { $_ -ne '' }
    $label  = 'N/A'
    $color  = '#808080'  # gray
    foreach ($seg in $parts) {
        switch ($seg.ToUpper()) {
            'PROD'       { $label = 'PROD'; $color = '#D13438'; break }
            'PRODUCTION' { $label = 'PROD'; $color = '#D13438'; break }
            'UAT'        { $label = 'UAT';  $color = '#FF8C00'; break }
            'QA'         { $label = 'QA';   $color = '#F2C811'; break }
            'STAGING'    { $label = 'QA';   $color = '#F2C811'; break }
            'STAGE'      { $label = 'QA';   $color = '#F2C811'; break }
            'DEV'        { $label = 'DEV';  $color = '#107C10'; break }
            'DEVELOPMENT'{ $label = 'DEV';  $color = '#107C10'; break }
        }
    }

    return [PSCustomObject]@{
        Label    = $label
        ColorHex = $color
        Path     = $ScriptPath
        Display  = "ENV: $label  |  $ScriptPath"
    }
}

#endregion

#region ── VCard Parsing Utilities ────────────────────────────────────────────

function Invoke-UnfoldVCard {
    param([string]$Content)
    $Content = $script:RE_Unfold.Replace($Content, '')
    $Content = $script:RE_CRLF.Replace($Content, "`n")
    return $Content
}

function ConvertFrom-QuotedPrintable {
    param([string]$Value)
    $Value = $script:RE_QP_CRLF.Replace($Value, '')
    # Collect raw bytes so multi-byte UTF-8 sequences decode correctly
    $rawBytes = [System.Collections.Generic.List[byte]]::new($Value.Length)
    $i = 0
    while ($i -lt $Value.Length) {
        if ($Value[$i] -eq '=' -and ($i + 2) -lt $Value.Length) {
            $hex = $Value.Substring($i + 1, 2)
            $byte = 0
            if ([byte]::TryParse($hex,
                    [System.Globalization.NumberStyles]::HexNumber,
                    $null, [ref]$byte)) {
                $rawBytes.Add($byte); $i += 3; continue
            }
        }
        $rawBytes.Add([byte][char]$Value[$i]); $i++
    }
    return [System.Text.Encoding]::UTF8.GetString($rawBytes.ToArray())
}

function ConvertFrom-AppleLabel {
    param([string]$Label)
    $Label = $Label.Trim()
    $map = @{
        '_$!<Home>!$_'     = 'Home';   '_$!<Work>!$_'     = 'Work'
        '_$!<Other>!$_'    = 'Other';  '_$!<Mobile>!$_'   = 'Mobile'
        '_$!<Main>!$_'     = 'Main';   '_$!<HomeFAX>!$_'  = 'Home Fax'
        '_$!<WorkFAX>!$_'  = 'Work Fax'; '_$!<OtherFAX>!$_' = 'Other Fax'
        '_$!<Pager>!$_'    = 'Pager';  '_$!<Car>!$_'      = 'Car Phone'
        '_$!<School>!$_'   = 'School'
    }
    if ($map.ContainsKey($Label)) { return $map[$Label] }
    $m = $script:RE_Label.Match($Label)
    if ($m.Success) { return $m.Groups[1].Value }
    return $Label
}

function Parse-VCardProperty {
    param([string]$Line)
    $colonIdx = -1; $inQ = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $c = $Line[$i]
        if ($c -eq '"')                 { $inQ = !$inQ }
        elseif ($c -eq ':' -and !$inQ)  { $colonIdx = $i; break }
    }
    if ($colonIdx -lt 0) { return $null }

    $namePart = $Line.Substring(0, $colonIdx)
    $value    = $Line.Substring($colonIdx + 1)
    $tokens   = $namePart -split ';'
    $fullName = $tokens[0]

    $group = ''; $propName = $fullName
    $gm = $script:RE_Group.Match($fullName)
    if ($gm.Success) { $group = $gm.Groups[1].Value; $propName = $gm.Groups[2].Value }

    $params = @{}
    for ($p = 1; $p -lt $tokens.Count; $p++) {
        $kv = $tokens[$p] -split '=', 2
        if ($kv.Count -eq 2) {
            $key  = $kv[0].ToUpper()
            $vals = $kv[1].ToUpper() -split ','
            if ($params.ContainsKey($key)) {
                $params[$key] = @($params[$key]) + $vals
            } else { $params[$key] = $vals }
        } else {
            $bare = $tokens[$p].ToUpper()
            $params[$bare] = $bare
        }
    }

    if ($params.ContainsKey('ENCODING')) {
        $enc = @($params['ENCODING'])[0]
        if ($enc -in @('QUOTED-PRINTABLE','QP')) {
            $value = ConvertFrom-QuotedPrintable -Value $value
        }
        if ($enc -in @('BASE64','B')) { return $null }   # skip binary
    } elseif ($value -match '=[0-9A-Fa-f]{2}') {
        # Implicit QP encoding — common in Apple vCard exports without ENCODING header
        $value = ConvertFrom-QuotedPrintable -Value $value
    }

    return [PSCustomObject]@{
        Group  = $group.ToLower()
        Name   = $propName.ToUpper()
        Params = $params
        Value  = $value
    }
}

function Get-PropTypes {
    param([hashtable]$Params)
    # Use HashSet to deduplicate cheaply — O(1) insert & lookup
    $hs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($key in $Params.Keys) {
        if ($key -eq 'TYPE') {
            @($Params[$key]).ForEach({ $null = $hs.Add($_) })
        } elseif ($script:KnownTypeTokens.Contains($key)) {
            $null = $hs.Add($key)
        }
    }
    return @($hs)
}

function Format-VCardDate {
    param([string]$DateStr)
    $DateStr = $DateStr.Trim()
    $fmts = @('yyyy-MM-dd','yyyyMMdd','yyyy-MM','yyyyMM')
    foreach ($fmt in $fmts) {
        try {
            $d = [datetime]::ParseExact($DateStr, $fmt,
                [System.Globalization.CultureInfo]::InvariantCulture)
            return $d.ToString("M'/'d'/'yyyy")
        } catch {}
    }
    if ($DateStr -match '^--(\d{2})-?(\d{2})$') {
        return "$($Matches[2])/$($Matches[1])/1604"
    }
    return $DateStr
}

#endregion

#region ── VCard Block Parser ─────────────────────────────────────────────────

function Parse-VCardBlock {
    param([string]$BlockContent)

    $contact = [ordered]@{
        Prefix=''; FirstName=''; MiddleName=''; LastName=''; Suffix=''
        FullName=''; Nickname=''; Company=''; Department=''; JobTitle=''
        Birthday=''; Anniversary=''; Spouse=''; Notes=''
        Phones      = [System.Collections.Generic.List[hashtable]]::new()
        Emails      = [System.Collections.Generic.List[hashtable]]::new()
        Addresses   = [System.Collections.Generic.List[hashtable]]::new()
        URLs        = [System.Collections.Generic.List[string]]::new()
        CustomFields= [System.Collections.Generic.List[hashtable]]::new()
        ItemLabels  = [hashtable]@{}
        IsIPhoneContact = $false
    }

    $lines = $BlockContent -split "`n"

    # Pass 1 — collect X-ABLABEL group→label mappings
    $lines.ForEach({
        $l = $_.TrimEnd("`r")
        if ($l -imatch '^(item\d+)\.X-ABLABEL:(.*)$') {
            $contact.ItemLabels[$Matches[1].ToLower()] = ConvertFrom-AppleLabel $Matches[2]
        }
    })

    # Pass 2 — parse properties
    foreach ($rawLine in $lines) {
        $l = $rawLine.TrimEnd("`r")
        if ([string]::IsNullOrWhiteSpace($l)) { continue }

        $prop = Parse-VCardProperty -Line $l
        if ($null -eq $prop) { continue }

        # Skip binary / structural fields
        if ($prop.Name -in @('PHOTO','LOGO','SOUND','KEY','PRODID','REV',
                             'UID','VERSION','MAILER','CLASS','SOURCE')) { continue }

        $types  = Get-PropTypes -Params $prop.Params
        $isPref = 'PREF' -in $types

        $groupLabel = if ($prop.Group -and $contact.ItemLabels.ContainsKey($prop.Group)) {
            $contact.ItemLabels[$prop.Group]
        } else { '' }

        switch ($prop.Name) {
            'FN'   { $contact.FullName = $prop.Value.Trim() }
            'N' {
                $p = $prop.Value -split ';'
                $contact.LastName   = if ($p.Count -gt 0) { $p[0].Trim() } else { '' }
                $contact.FirstName  = if ($p.Count -gt 1) { $p[1].Trim() } else { '' }
                $contact.MiddleName = if ($p.Count -gt 2) { $p[2].Trim() } else { '' }
                $contact.Prefix     = if ($p.Count -gt 3) { $p[3].Trim() } else { '' }
                $contact.Suffix     = if ($p.Count -gt 4) { $p[4].Trim() } else { '' }
            }
            'ORG' {
                $p = $prop.Value -split ';'
                $contact.Company    = if ($p.Count -gt 0) { $p[0].Trim() } else { '' }
                $contact.Department = if ($p.Count -gt 1) { $p[1].Trim() } else { '' }
            }
            'TITLE'    { $contact.JobTitle  = $prop.Value.Trim() }
            'ROLE'     { if (!$contact.JobTitle)   { $contact.JobTitle   = $prop.Value.Trim() } }
            'NICKNAME' { $contact.Nickname  = $prop.Value.Trim() }
            'BDAY'     { $contact.Birthday  = Format-VCardDate $prop.Value }
            'ANNIVERSARY' { $contact.Anniversary = Format-VCardDate $prop.Value }
            'X-ABDATE' {
                if ($groupLabel -imatch 'anniversary' -and !$contact.Anniversary) {
                    $contact.Anniversary = Format-VCardDate $prop.Value
                }
            }
            'NOTE' {
                $val = $prop.Value.Trim() `
                    -replace '\\n',"`n" -replace '\\,',',' `
                    -replace '\\;',';'  -replace '\\:',':'
                $contact.Notes = $val
                if ($val -match 'This contact is read-only') {
                    $contact.IsIPhoneContact = $true
                }
            }
            'TEL' {
                $label = if ($groupLabel) { $groupLabel } else { $types -join '/' }
                $contact.Phones.Add(@{ Number=$prop.Value.Trim(); Types=$types; IsPref=$isPref; Label=$label })
            }
            'EMAIL' {
                $label = if ($groupLabel) { $groupLabel } else {
                    ($types.Where({ $_ -ne 'INTERNET' -and $_ -ne 'PREF' })) -join '/'
                }
                $contact.Emails.Add(@{ Address=$prop.Value.Trim(); Types=$types; IsPref=$isPref; Label=$label })
            }
            'ADR' {
                $p = $prop.Value -split ';'
                $addrType = if ('WORK' -in $types) { 'Business' } elseif ('HOME' -in $types) { 'Home' } else { 'Other' }
                $contact.Addresses.Add(@{
                    Type    = $addrType
                    POBox   = if ($p.Count -gt 0) { $p[0].Trim() } else { '' }
                    Ext     = if ($p.Count -gt 1) { $p[1].Trim() } else { '' }
                    Street  = if ($p.Count -gt 2) { ($p[2].Trim() -replace '\\n',"`n") } else { '' }
                    City    = if ($p.Count -gt 3) { $p[3].Trim() } else { '' }
                    State   = if ($p.Count -gt 4) { $p[4].Trim() } else { '' }
                    Postal  = if ($p.Count -gt 5) { $p[5].Trim() } else { '' }
                    Country = if ($p.Count -gt 6) { $p[6].Trim() } else { '' }
                })
            }
            'URL' { $contact.URLs.Add($prop.Value.Trim()) }
            { $_ -match '^X-SPOUSE$|^SPOUSE$' } {
                if (!$contact.Spouse) { $contact.Spouse = $prop.Value.Trim() }
            }
            { $_ -match '^X-' } {
                if ($prop.Name -in @('X-ABLABEL','X-ABADR','X-ABSHOWAS',
                    'X-APPLE-SUBADMINAREA','X-APPLE-CONTRY','X-APPLE-OMIT-YEAR',
                    'X-IMAGEHASH','X-IMAGEDATA','X-ABUID','X-ABDATE')) { continue }
                $cfLabel = if ($groupLabel) { $groupLabel } `
                      else { ($prop.Name -replace '^X-','') -replace '-',' ' }
                if (-not [string]::IsNullOrWhiteSpace($prop.Value)) {
                    $contact.CustomFields.Add(@{ Label=$cfLabel; Value=$prop.Value.Trim() })
                }
                if ($prop.Name -eq 'X-SPOUSE' -and !$contact.Spouse) {
                    $contact.Spouse = $prop.Value.Trim()
                }
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($contact.FullName)) {
        $contact.FullName = "$($contact.FirstName) $($contact.LastName)".Trim()
    }
    return $contact
}

#endregion

#region ── Outlook Row Builder ────────────────────────────────────────────────

function ConvertTo-OutlookRow {
    param($Contact)

    $row = [ordered]@{}
    $script:OutlookCSVHeaders.ForEach({ $row[$_] = '' })

    $row['Title']       = $Contact.Prefix
    $row['First Name']  = $Contact.FirstName
    $row['Middle Name'] = $Contact.MiddleName
    $row['Last Name']   = $Contact.LastName
    $row['Suffix']      = $Contact.Suffix
    $row['Nickname']    = $Contact.Nickname
    $row['Company']     = $Contact.Company
    $row['Department']  = $Contact.Department
    $row['Job Title']   = $Contact.JobTitle
    $row['Birthday']    = $Contact.Birthday
    $row['Anniversary'] = $Contact.Anniversary
    $row['Spouse']      = $Contact.Spouse
    $row['Web Page']    = if ($Contact.URLs.Count -gt 0) { $Contact.URLs[0] } else { '' }

    $overflow = [System.Collections.Generic.List[string]]::new()

    # ── Phones ────────────────────────────────────────────────────────────────
    # Stable: preferred phone first, then others in original vCard order
    $phones = @(foreach ($p in $Contact.Phones) { if ($p.IsPref)      { $p } }) +
              @(foreach ($p in $Contact.Phones) { if (-not $p.IsPref) { $p } })

    $phoneSlots = [ordered]@{
        'Business Fax'       = $false;  'Home Fax'          = $false
        'Other Fax'          = $false;  'Mobile Phone'      = $false
        'Business Phone'     = $false;  'Business Phone 2'  = $false
        'Home Phone'         = $false;  'Home Phone 2'      = $false
        'Pager'              = $false;  'Car Phone'         = $false
        'Callback'           = $false;  'Primary Phone'     = $false
        'Company Main Phone' = $false;  "Assistant's Phone" = $false
        'ISDN'               = $false;  'Radio Phone'       = $false
        'TTY/TDD Phone'      = $false;  'Telex'             = $false
        'Other Phone'        = $false
    }

    foreach ($phone in $phones) {
        $t      = @($phone.Types)
        $isFax  = 'FAX' -in $t
        $candidates = @()

        if ($isFax) {
            if      ('WORK' -in $t) { $candidates += 'Business Fax' }
            elseif  ('HOME' -in $t) { $candidates += 'Home Fax' }
            else                    { $candidates += 'Other Fax' }
        } elseif ('CELL' -in $t -or 'MOBILE' -in $t -or 'IPHONE' -in $t) {
            $candidates += 'Mobile Phone'
        } elseif ('PAGER'    -in $t) { $candidates += 'Pager' }
        elseif  ('CAR'      -in $t) { $candidates += 'Car Phone' }
        elseif  ('CALLBACK' -in $t) { $candidates += 'Callback' }
        elseif  ('ISDN'     -in $t) { $candidates += 'ISDN' }
        elseif  ('RADIO'    -in $t) { $candidates += 'Radio Phone' }
        elseif  ('TTYTDD'   -in $t) { $candidates += 'TTY/TDD Phone' }
        elseif  ('TELEX'    -in $t) { $candidates += 'Telex' }
        elseif  ('COMPANY'  -in $t) { $candidates += 'Company Main Phone' }
        elseif  ('ASSISTANT'-in $t) { $candidates += "Assistant's Phone" }
        elseif  ('WORK' -in $t -or ('VOICE' -in $t -and 'HOME' -notin $t)) {
            if ($phone.Label -eq 'Main') { $candidates += 'Company Main Phone' }
            $candidates += 'Business Phone'; $candidates += 'Business Phone 2'
        } elseif ('HOME' -in $t) {
            $candidates += 'Home Phone'; $candidates += 'Home Phone 2'
        } elseif ('MAIN' -in $t -or $phone.IsPref) {
            $candidates += 'Primary Phone'
        } else { $candidates += 'Other Phone' }

        $assigned = $false
        foreach ($slot in $candidates) {
            if ($phoneSlots.Contains($slot) -and -not $phoneSlots[$slot]) {
                $row[$slot] = $phone.Number; $phoneSlots[$slot] = $true
                $assigned = $true; break
            }
        }
        if (-not $assigned) {
            # Typed phones (CELL/HOME/WORK/FAX) overflow to Notes when their slots are full.
            # Only untyped phones fall back to the generic Other Phone slot.
            $isTyped = ($isFax -or 'CELL' -in $t -or 'MOBILE' -in $t -or 'IPHONE' -in $t `
                        -or 'HOME' -in $t -or 'WORK' -in $t)
            if (-not $isTyped -and -not $phoneSlots['Other Phone']) {
                $row['Other Phone'] = $phone.Number; $phoneSlots['Other Phone'] = $true
            } else {
                $tl = ($t.Where({ $_ -ne 'PREF' })) -join '/'
                if (!$tl) { $tl = 'Phone' }
                $overflow.Add("Phone ($tl): $($phone.Number)")
            }
        }
    }

    # ── Emails ────────────────────────────────────────────────────────────────
    # Stable: preferred email first, then others in original vCard order
    $emails = @(foreach ($e in $Contact.Emails) { if ($e.IsPref)  { $e } }) +
              @(foreach ($e in $Contact.Emails) { if (-not $e.IsPref) { $e } })
    $eIdx = 0
    foreach ($email in $emails) {
        if ($eIdx -lt $script:EmailSlots.Count) {
            $row[$script:EmailSlots[$eIdx]] = $email.Address; $eIdx++
        } else {
            $lbl = if ($email.Label) { $email.Label } else { 'Email' }
            $overflow.Add("$lbl`: $($email.Address)")
        }
    }

    # ── Addresses ─────────────────────────────────────────────────────────────
    $addrUsed = @{ Business=0; Home=0; Other=0 }
    foreach ($addr in $Contact.Addresses) {
        $t2 = $addr.Type
        if ($addrUsed[$t2] -ge 1) {
            $parts = @()
            if ($addr.Street)  { $parts += $addr.Street }
            if ($addr.Ext)     { $parts += $addr.Ext }
            $cs = "$($addr.City), $($addr.State) $($addr.Postal)".Trim(', ')
            if ($cs -ne ',') { $parts += $cs }
            if ($addr.Country) { $parts += $addr.Country }
            $overflow.Add("$t2 Address 2: $($parts -join '; ')")
            continue
        }
        $addrUsed[$t2]++
        $sparts = @()
        if ($addr.Street) { $sparts += ($addr.Street -split "`n").Where({$_}) }
        if ($addr.Ext)    { $sparts += $addr.Ext }
        $row["$t2 Street"]         = if ($sparts.Count -gt 0) { $sparts[0] } else { '' }
        $row["$t2 Street 2"]       = if ($sparts.Count -gt 1) { $sparts[1] } else { '' }
        $row["$t2 Street 3"]       = if ($sparts.Count -gt 2) { $sparts[2] } else { '' }
        $row["$t2 City"]           = $addr.City
        $row["$t2 State"]          = $addr.State
        $row["$t2 Postal Code"]    = $addr.Postal
        $row["$t2 Country/Region"] = $addr.Country
        $row["$t2 PO Box"]         = $addr.POBox
    }

    # ── Custom fields ─────────────────────────────────────────────────────────
    foreach ($cf in $Contact.CustomFields) {
        if (-not [string]::IsNullOrWhiteSpace($cf.Value)) {
            $overflow.Add("$($cf.Label): $($cf.Value)")
        }
    }
    for ($u = 1; $u -lt $Contact.URLs.Count; $u++) {
        $overflow.Add("URL: $($Contact.URLs[$u])")
    }

    # ── Notes ─────────────────────────────────────────────────────────────────
    $nLines = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($Contact.Notes)) { $nLines.Add($Contact.Notes) }
    foreach ($ov in $overflow) { $nLines.Add($ov) }
    $row['Notes'] = $nLines -join "`n"

    return $row
}

#endregion

#region ── Deduplication ──────────────────────────────────────────────────────

function Get-ContactDedupKey {
    param($Contact)
    $name  = "$($Contact.FirstName) $($Contact.LastName)".Trim().ToLower() -replace '\s+', ' '
    $phone = if ($Contact.Phones.Count -gt 0) { $Contact.Phones[0].Number -replace '[^\d]','' } else { '' }
    $email = if ($Contact.Emails.Count -gt 0) { $Contact.Emails[0].Address.ToLower() } else { '' }
    return "$name||$phone||$email"
}

function Merge-ContactPair {
    param($Primary, $Secondary)
    @('FullName','FirstName','MiddleName','LastName','Prefix','Suffix',
      'Nickname','Company','Department','JobTitle','Birthday','Anniversary','Spouse').ForEach({
        if ([string]::IsNullOrWhiteSpace($Primary[$_]) -and
            -not [string]::IsNullOrWhiteSpace($Secondary[$_])) {
            $Primary[$_] = $Secondary[$_]
        }
    })
    $existNums = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($ph in $Primary.Phones)   { $null = $existNums.Add(($ph.Number -replace '[^\d]','')) }
    foreach ($ph in $Secondary.Phones) {
        $n = ($ph.Number -replace '[^\d]','')
        if ($existNums.Add($n)) { $Primary.Phones.Add($ph) }
    }
    $existEmails = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($em in $Primary.Emails)   { $null = $existEmails.Add($em.Address) }
    foreach ($em in $Secondary.Emails) {
        if ($existEmails.Add($em.Address)) { $Primary.Emails.Add($em) }
    }
    $existAddr = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ad in $Primary.Addresses)   { $null = $existAddr.Add("$($ad.Type)|$($ad.Street)") }
    foreach ($ad in $Secondary.Addresses) {
        if ($existAddr.Add("$($ad.Type)|$($ad.Street)")) { $Primary.Addresses.Add($ad) }
    }
    $existURLs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ur in $Primary.URLs)   { $null = $existURLs.Add($ur) }
    foreach ($ur in $Secondary.URLs) { if ($existURLs.Add($ur)) { $Primary.URLs.Add($ur) } }
    if (-not [string]::IsNullOrWhiteSpace($Secondary.Notes)) {
        $Primary.Notes = if ([string]::IsNullOrWhiteSpace($Primary.Notes)) {
            $Secondary.Notes
        } else { "$($Primary.Notes)`n[Merged] $($Secondary.Notes)" }
    }
    return $Primary
}

function Remove-DuplicateContacts {
    param([array]$Contacts)
    $keyMap = [ordered]@{}
    $ordered = [System.Collections.Generic.List[string]]::new()
    $Contacts.ForEach({
        $key = Get-ContactDedupKey -Contact $_
        if ($keyMap.Contains($key)) {
            $keyMap[$key] = Merge-ContactPair -Primary $keyMap[$key] -Secondary $_
        } else {
            $keyMap[$key] = $_; $ordered.Add($key)
        }
    })
    return @(foreach ($k in $ordered) { $keyMap[$k] })
}

#endregion

#region ── CSV Export ─────────────────────────────────────────────────────────

function Export-ContactsToCSV {
    param([array]$Contacts, [string]$OutputPath)

    function EscapeCSV ([string]$v) {
        if ($null -eq $v -or $v.Length -eq 0) { return '' }
        if ($v.IndexOfAny([char[]]@(',','"',"`r","`n")) -ge 0) {
            return '"' + $v.Replace('"','""') + '"'
        }
        return $v
    }

    # Pre-size: ~1100 chars avg per row for large exports
    $estCap = [Math]::Max(65536, $Contacts.Count * 1100)
    $sb = [System.Text.StringBuilder]::new($estCap)

    # Header
    $null = $sb.AppendLine(($script:OutlookCSVHeaders.ForEach({ EscapeCSV $_ })) -join ',')

    # Rows — .ForEach is faster than pipeline for large arrays
    $Contacts.ForEach({
        $row   = ConvertTo-OutlookRow -Contact $_
        $cells = $script:OutlookCSVHeaders.ForEach({ EscapeCSV $row[$_] })
        $null  = $sb.AppendLine($cells -join ',')
    })

    # UTF-8 with BOM (Outlook Web needs the BOM to recognise encoding)
    [System.IO.File]::WriteAllText($OutputPath, $sb.ToString(),
        [System.Text.UTF8Encoding]::new($true))
}

#endregion

#region ── Outlook COM Import ─────────────────────────────────────────────────

function Import-ContactsToOutlook {
    param([array]$Contacts, [string]$FolderName)

    $outlook = $null
    try   { $outlook = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') }
    catch { $outlook = New-Object -ComObject Outlook.Application -EA Stop }

    $ns     = $outlook.GetNamespace('MAPI')
    $root   = $ns.GetDefaultFolder(10)   # olFolderContacts

    $folder = $null
    try { $folder = $root.Folders.Add($FolderName) }
    catch { $folder = $root.Folders.Add("$FolderName (1)") }

    $imported = 0
    $errors   = [System.Collections.Generic.List[string]]::new()

    foreach ($c in $Contacts) {
        try {
            $item = $folder.Items.Add(2)   # olContactItem
            $item.Title = $c.Prefix; $item.FirstName = $c.FirstName
            $item.MiddleName = $c.MiddleName; $item.LastName = $c.LastName
            $item.Suffix = $c.Suffix; $item.NickName = $c.Nickname
            $item.CompanyName = $c.Company; $item.Department = $c.Department
            $item.JobTitle = $c.JobTitle
            if ($c.Spouse)      { try { $item.Spouse      = $c.Spouse } catch {} }
            if ($c.Birthday)    { try { $item.Birthday    = [datetime]::Parse($c.Birthday) } catch {} }
            if ($c.Anniversary) { try { $item.Anniversary = [datetime]::Parse($c.Anniversary) } catch {} }
            if ($c.URLs.Count -gt 0) { $item.WebPage = $c.URLs[0] }

            $row = ConvertTo-OutlookRow -Contact $c
            $item.MobileTelephoneNumber      = $row['Mobile Phone']
            $item.BusinessTelephoneNumber    = $row['Business Phone']
            $item.Business2TelephoneNumber   = $row['Business Phone 2']
            $item.HomeTelephoneNumber        = $row['Home Phone']
            $item.Home2TelephoneNumber       = $row['Home Phone 2']
            $item.BusinessFaxNumber          = $row['Business Fax']
            $item.HomeFaxNumber              = $row['Home Fax']
            $item.OtherFaxNumber             = $row['Other Fax']
            $item.OtherTelephoneNumber       = $row['Other Phone']
            $item.PagerNumber                = $row['Pager']
            $item.CarTelephoneNumber         = $row['Car Phone']
            $item.CallbackTelephoneNumber    = $row['Callback']
            $item.PrimaryTelephoneNumber     = $row['Primary Phone']
            $item.CompanyMainTelephoneNumber = $row['Company Main Phone']
            $item.AssistantTelephoneNumber   = $row["Assistant's Phone"]
            $item.ISDNNumber                 = $row['ISDN']
            $item.RadioTelephoneNumber       = $row['Radio Phone']
            $item.TTYTDDTelephoneNumber      = $row['TTY/TDD Phone']
            $item.TelexNumber                = $row['Telex']
            if ($row['Email Address'])   { $item.Email1Address = $row['Email Address'];   $item.Email1AddressType = 'SMTP' }
            if ($row['Email 2 Address']) { $item.Email2Address = $row['Email 2 Address']; $item.Email2AddressType = 'SMTP' }
            if ($row['Email 3 Address']) { $item.Email3Address = $row['Email 3 Address']; $item.Email3AddressType = 'SMTP' }
            $item.BusinessAddressStreet        = $row['Business Street']
            $item.BusinessAddressCity          = $row['Business City']
            $item.BusinessAddressState         = $row['Business State']
            $item.BusinessAddressPostalCode    = $row['Business Postal Code']
            $item.BusinessAddressCountry       = $row['Business Country/Region']
            $item.BusinessAddressPostOfficeBox = $row['Business PO Box']
            $item.HomeAddressStreet        = $row['Home Street']
            $item.HomeAddressCity          = $row['Home City']
            $item.HomeAddressState         = $row['Home State']
            $item.HomeAddressPostalCode    = $row['Home Postal Code']
            $item.HomeAddressCountry       = $row['Home Country/Region']
            $item.HomeAddressPostOfficeBox = $row['Home PO Box']
            $item.OtherAddressStreet        = $row['Other Street']
            $item.OtherAddressCity          = $row['Other City']
            $item.OtherAddressState         = $row['Other State']
            $item.OtherAddressPostalCode    = $row['Other Postal Code']
            $item.OtherAddressCountry       = $row['Other Country/Region']
            $item.OtherAddressPostOfficeBox = $row['Other PO Box']
            $item.Body = $row['Notes']
            $item.Save()
            $imported++
        } catch {
            $errors.Add("'$($c.FirstName) $($c.LastName)': $_")
        }
    }
    return @{ Imported=$imported; Errors=$errors; FolderName=$FolderName }
}

#endregion

#region ── Parallel Block Parsing ────────────────────────────────────────────

function ConvertFrom-VCFBlocksParallel {
    <#
    Parses an array of raw vCard block strings in parallel using a RunspacePool.
    Returns ordered list of parsed contact objects.
    Used automatically when block count exceeds $script:ParallelThreshold.
    #>
    param(
        [string[]]$Blocks,
        [bool]$IPhoneOnly = $false
    )

    $corePath  = Join-Path $script:VCardCoreRoot 'VCardCore.ps1'
    $cpuCount  = [Environment]::ProcessorCount
    $batchSize = [Math]::Max(50, [Math]::Ceiling($Blocks.Count / $cpuCount))

    # Build batches as @{StartIdx=N; Items=@(...)}
    $batches = [System.Collections.Generic.List[hashtable]]::new()
    for ($i = 0; $i -lt $Blocks.Count; $i += $batchSize) {
        $end = [Math]::Min($i + $batchSize - 1, $Blocks.Count - 1)
        $batches.Add(@{ StartIdx = $i; Items = $Blocks[$i..$end] })
    }

    $pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(
        1, $cpuCount)
    $pool.Open()

    # Script each runspace executes
    $workerScript = {
        param($p_core, $p_batch, $p_startIdx, $p_iPhoneOnly)
        . $p_core
        $out = [System.Collections.Generic.List[object]]::new($p_batch.Count)
        foreach ($blk in $p_batch) {
            $c = Parse-VCardBlock -BlockContent $blk
            if (-not $p_iPhoneOnly -or $c.IsIPhoneContact) { $out.Add($c) }
        }
        [PSCustomObject]@{ StartIdx = $p_startIdx; Contacts = $out }
    }

    # Dispatch all batches
    # NOTE: must use foreach (not List<T>.ForEach) - $_ scope bug in PS 5.1
    $jobs = [System.Collections.Generic.List[object]]::new($batches.Count)
    foreach ($batch in $batches) {
        $ps = [System.Management.Automation.PowerShell]::Create()
        $ps.RunspacePool = $pool
        $null = $ps.AddScript($workerScript).AddParameters(@{
            p_core       = $corePath
            p_batch      = $batch.Items
            p_startIdx   = $batch.StartIdx
            p_iPhoneOnly = $IPhoneOnly
        })
        $jobs.Add([PSCustomObject]@{
            PS       = $ps
            Handle   = $ps.BeginInvoke()
            StartIdx = $batch.StartIdx
        })
    }

    # Collect results in start-index order
    $resultMap = [System.Collections.Generic.SortedDictionary[int,object]]::new()
    foreach ($job in $jobs) {
        $r = $job.PS.EndInvoke($job.Handle)
        if ($r -and $r[0]) { $resultMap[$r[0].StartIdx] = $r[0].Contacts }
        $job.PS.Dispose()
    }

    $pool.Close(); $pool.Dispose()

    $merged = [System.Collections.Generic.List[object]]::new($Blocks.Count)
    foreach ($key in $resultMap.Keys) {
        foreach ($c in $resultMap[$key]) { $merged.Add($c) }
    }
    return $merged.ToArray()
}

#endregion

#region ── Async Conversion (Runspace-backed) ─────────────────────────────────

function Start-VCFConversion {
    <#
    .SYNOPSIS
        Starts a background conversion and returns a handle for polling.
    .OUTPUTS
        Hashtable: SyncHash, PowerShell, Handle, Runspace
    .NOTES
        Poll SyncHash.Percent / SyncHash.Message / SyncHash.Done from a UI timer.
        Call Stop-VCFConversion when Done is $true to release resources.
    #>
    param(
        [Parameter(Mandatory)][string]$VCFPath,
        [Parameter(Mandatory)][string]$OutputDirectory,
        [bool]$IPhoneOnly      = $false,
        [bool]$ImportToOutlook = $false
    )

    $sync = [hashtable]::Synchronized(@{
        Percent  = 0
        Message  = 'Initializing...'
        LogQueue = [System.Collections.Concurrent.ConcurrentQueue[string]]::new()
        Done     = $false
        Error    = $null
        Result   = $null
    })

    $corePath = Join-Path $script:VCardCoreRoot 'VCardCore.ps1'

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::STA   # required for COM
    $rs.ThreadOptions  = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()

    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs

    $null = $ps.AddScript({
        param($p_core, $p_vcf, $p_out, $p_iphone, $p_outlook, $p_sync)
        . $p_core
        $cb = {
            param([string]$m, [int]$p)
            $p_sync.Percent = $p
            $p_sync.Message = $m
            $p_sync.LogQueue.Enqueue($m)
        }
        try {
            $p_sync.Result = Convert-VCFFile `
                -VCFPath $p_vcf -OutputDirectory $p_out `
                -IPhoneOnly $p_iphone -ImportToOutlook $p_outlook `
                -OnProgress $cb
        } catch {
            $p_sync.Error = $_.ToString()
        } finally {
            $p_sync.Done = $true
        }
    }).AddParameters(@{
        p_core    = $corePath
        p_vcf     = $VCFPath
        p_out     = $OutputDirectory
        p_iphone  = $IPhoneOnly
        p_outlook = $ImportToOutlook
        p_sync    = $sync
    })

    return @{
        SyncHash   = $sync
        PowerShell = $ps
        Handle     = $ps.BeginInvoke()
        Runspace   = $rs
    }
}

function Stop-VCFConversion {
    <# Waits for worker to finish (it already is when Done=$true) then releases resources. #>
    param($ConversionHandle)
    try { $ConversionHandle.PowerShell.EndInvoke($ConversionHandle.Handle) } catch {}
    $ConversionHandle.PowerShell.Dispose()
    $ConversionHandle.Runspace.Close()
    $ConversionHandle.Runspace.Dispose()
}

#endregion

#region ── Main Conversion Orchestrator ──────────────────────────────────────

function Convert-VCFFile {
    param(
        [Parameter(Mandatory)][string]$VCFPath,
        [Parameter(Mandatory)][string]$OutputDirectory,
        [bool]$IPhoneOnly      = $false,
        [bool]$ImportToOutlook = $false,
        [scriptblock]$OnProgress = $null
    )

    function Progress([string]$msg, [int]$pct) {
        if ($OnProgress) { & $OnProgress $msg $pct }
    }

    # ── Output folder ─────────────────────────────────────────────────────────
    $stamp     = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
    $outFolder = Join-Path $OutputDirectory "vCardExport_$stamp"
    $null = New-Item -ItemType Directory -Path $outFolder -Force

    # ── Copy original VCF ────────────────────────────────────────────────────
    $vcfDest = Join-Path $outFolder (Split-Path $VCFPath -Leaf)
    Copy-Item -Path $VCFPath -Destination $vcfDest

    Progress "Reading VCF file..." 5
    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    # Read with BOM auto-detection so UTF-8 / UTF-16 LE / UTF-16 BE iPhone exports
    # all decode correctly. Passing an explicit encoding disables BOM detection,
    # which causes UTF-16 files to decode as garbage and yield 0 matched vCards.
    $sr = [System.IO.StreamReader]::new($VCFPath, [System.Text.Encoding]::UTF8, $true)
    try { $rawContent = $sr.ReadToEnd() } finally { $sr.Dispose() }
    $unfolded   = Invoke-UnfoldVCard -Content $rawContent

    $blocks = $script:RE_Blocks.Matches($unfolded)
    $total  = $blocks.Count
    Progress "Found $total vCard record(s) - parsing..." 10

    # ── Parse: parallel if above threshold, sequential otherwise ─────────────
    # Wrap in @() to prevent PowerShell from unwrapping single-element results
    $allContacts = @(if ($total -gt $script:ParallelThreshold) {
        Progress "Using parallel parsing ($([Environment]::ProcessorCount) threads)..." 12
        $rawBlocks = [string[]]::new($total)
        for ($bi = 0; $bi -lt $total; $bi++) { $rawBlocks[$bi] = $blocks[$bi].Groups[1].Value }
        ConvertFrom-VCFBlocksParallel -Blocks $rawBlocks -IPhoneOnly $IPhoneOnly
    } else {
        $list = [System.Collections.Generic.List[object]]::new($total)
        for ($i = 0; $i -lt $total; $i++) {
            if ($i % 50 -eq 0) {
                $pct = [int](10 + ($i / [Math]::Max($total,1)) * 55)
                Progress "Parsing contact $($i+1) of $total..." $pct
            }
            $c = Parse-VCardBlock -BlockContent $blocks[$i].Groups[1].Value
            if (-not $IPhoneOnly -or $c.IsIPhoneContact) { $list.Add($c) }
        }
        $list.ToArray()
    })

    $sw.Stop(); $parseMs = $sw.ElapsedMilliseconds
    $kept = $allContacts.Count
    Progress "Parsed $kept contact(s) in $($parseMs)ms - writing CSVs..." 68

    # ── Full CSV ──────────────────────────────────────────────────────────────
    $fullCSV = Join-Path $outFolder 'contacts_full.csv'
    Export-ContactsToCSV -Contacts $allContacts -OutputPath $fullCSV

    Progress "Deduplicating..." 82

    # ── Deduplicated CSV ──────────────────────────────────────────────────────
    $deduped  = Remove-DuplicateContacts -Contacts $allContacts
    $dedupCSV = Join-Path $outFolder 'contacts_deduplicated.csv'
    Export-ContactsToCSV -Contacts $deduped -OutputPath $dedupCSV

    $result = [ordered]@{
        OutputFolder      = $outFolder
        VCFCopyPath       = $vcfDest
        FullCSVPath       = $fullCSV
        DedupCSVPath      = $dedupCSV
        TotalParsed       = $kept
        DedupCount        = $deduped.Count
        DuplicatesRemoved = ($kept - $deduped.Count)
        ParseTimeMs       = $parseMs
        OutlookResult     = $null
        Errors            = @()
    }

    # ── Outlook import ────────────────────────────────────────────────────────
    if ($ImportToOutlook) {
        Progress "Importing $($deduped.Count) contact(s) to Outlook..." 92
        $folderName = "iPhone Contacts $stamp"
        try {
            $result.OutlookResult = Import-ContactsToOutlook -Contacts $deduped -FolderName $folderName
            $result.Errors = @($result.OutlookResult.Errors)
        } catch {
            $result.OutlookResult = @{ Error = $_.Exception.Message }
            $result.Errors = @($_.Exception.Message)
        }
    }

    Progress "Complete!" 100
    return $result
}

#endregion
