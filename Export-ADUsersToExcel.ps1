# ============================================================
#  Export-ADUsersToExcel.ps1
#
#  PURPOSE : Export all ENABLED Active Directory users to a
#            formatted .xlsx file — no Excel, no extra modules
#            required. Uses pure .NET (WindowsBase / OpenXML).
#
#  FIELDS  : Full Name, Login (SAM), E-mail, Phone, Fax
#
#  REQUIRES: RSAT ActiveDirectory module
#            (Windows: Settings > Optional Features > RSAT)
#
#  AUTHOR  : github.com/ricardoandrade-cybersec
# ============================================================

Import-Module ActiveDirectory -ErrorAction Stop

# ------------------------------------------------------------------
# CONFIGURATION — edit these two lines before running
# ------------------------------------------------------------------
$domain     = "YOUR_DOMAIN"          # e.g. "contoso.com" or just "contoso"
$outputFile = "$env:USERPROFILE\Desktop\AD_ActiveUsers_$(Get-Date -Format 'yyyyMMdd_HHmm').xlsx"
# ------------------------------------------------------------------

# Create output folder if it doesn't exist
$folder = Split-Path $outputFile
if (!(Test-Path $folder)) { New-Item -ItemType Directory -Path $folder | Out-Null }

Write-Host "Connecting to Active Directory domain '$domain'..." -ForegroundColor Cyan

# ------------------------------------------------------------------
# CREDENTIAL PROMPT
# If the machine running this script is NOT joined to the target
# domain, AD will reject the request without explicit credentials.
# The line below opens a secure Windows credential dialog.
# Remove it if you're already logged in as a domain account.
# ------------------------------------------------------------------
$credential = Get-Credential -Message "Enter credentials for domain: $domain  (format: DOMAIN\username)"

# ------------------------------------------------------------------
# QUERY AD — fetch only ENABLED accounts + the fields we need
# ------------------------------------------------------------------
$users = Get-ADUser -Server $domain `
    -Credential $credential `
    -Filter { Enabled -eq $true } `
    -Properties DisplayName,
                SamAccountName,
                EmailAddress,
                telephoneNumber,
                facsimileTelephoneNumber |
    Sort-Object DisplayName

Write-Host "  Found $($users.Count) active user(s)." -ForegroundColor Green

if ($users.Count -eq 0) {
    Write-Warning "No active users found. Check domain name and credentials."
    exit
}

# ==================================================================
#  BUILD .xlsx USING PURE .NET — NO EXTERNAL MODULES
#
#  An .xlsx file is just a ZIP archive containing XML files that
#  follow the Open XML specification. We use System.IO.Packaging
#  (part of WindowsBase.dll, always present on Windows) to create
#  the ZIP and write the required XML parts.
# ==================================================================
Add-Type -Assembly "WindowsBase"

# Helper: escape special XML characters in cell values
function ConvertTo-XmlSafe($value) {
    if ($null -eq $value) { return "" }
    [string]$s = $value
    return $s.Replace("&","&amp;").Replace("<","&lt;").Replace(">","&gt;") `
             .Replace('"',"&quot;").Replace("'","&apos;")
}

# ------------------------------------------------------------------
# COLUMN DEFINITIONS
# Add or remove columns here — keep $headers and $widths in sync
# ------------------------------------------------------------------
$headers = @("Full Name", "Login (SAM)", "E-mail", "Phone", "Fax")
$widths  = @(40,           25,            40,        20,       20)
$colRefs = @('A','B','C','D','E')   # Excel column letters

# ------------------------------------------------------------------
# BUILD ROW DATA
# ------------------------------------------------------------------
$rows = [System.Collections.Generic.List[string[]]]::new()
$rows.Add($headers)   # row 1 = header

foreach ($u in $users) {
    $rows.Add(@(
        [string]$u.DisplayName,
        [string]$u.SamAccountName,
        [string]$u.EmailAddress,
        [string]$u.telephoneNumber,
        [string]$u.facsimileTelephoneNumber
    ))
}

# ------------------------------------------------------------------
# GENERATE sheet1.xml
# s="1" → header style (blue bg, white bold text)
# s="2" → even-row style (light blue zebra stripe)
# ------------------------------------------------------------------
$sb = [System.Text.StringBuilder]::new()
$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>') | Out-Null
$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">') | Out-Null

# Column widths
$sb.Append('<cols>') | Out-Null
for ($i = 0; $i -lt $widths.Count; $i++) {
    $n = $i + 1
    $sb.Append("<col min=""$n"" max=""$n"" width=""$($widths[$i])"" customWidth=""1""/>") | Out-Null
}
$sb.Append('</cols><sheetData>') | Out-Null

$rowNum = 1
foreach ($row in $rows) {
    $isHeader  = ($rowNum -eq 1)
    $isEvenRow = ($rowNum % 2 -eq 0)
    $sb.Append("<row r=""$rowNum"">") | Out-Null

    for ($c = 0; $c -lt $row.Count; $c++) {
        $addr  = "$($colRefs[$c])$rowNum"
        $style = if ($isHeader) { ' s="1"' } elseif ($isEvenRow) { ' s="2"' } else { '' }
        $val   = ConvertTo-XmlSafe $row[$c]
        $sb.Append("<c r=""$addr"" t=""inlineStr""$style><is><t>$val</t></is></c>") | Out-Null
    }
    $sb.Append("</row>") | Out-Null
    $rowNum++
}

$sb.Append('</sheetData>') | Out-Null

# AutoFilter on header row
$lastCol = $colRefs[$headers.Count - 1]
$sb.Append("<autoFilter ref=""A1:${lastCol}1""/>") | Out-Null
$sb.Append('</worksheet>') | Out-Null
$sheetXml = $sb.ToString()

# ------------------------------------------------------------------
# STYLES — two custom cell formats beyond the default
#   xf index 0 : normal
#   xf index 1 : header  (dark blue fill, white bold text)
#   xf index 2 : zebra   (light blue fill)
# ------------------------------------------------------------------
$stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts>
    <font><sz val="10"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>
  </fonts>
  <fills>
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/></patternFill></fill>
  </fills>
  <borders><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>
  </cellXfs>
</styleSheet>'

$workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Active Users" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>'

# ------------------------------------------------------------------
# PACKAGE all XML parts into a .xlsx (ZIP) file
# ------------------------------------------------------------------
Write-Host "Writing Excel file..." -ForegroundColor Cyan

if (Test-Path $outputFile) { Remove-Item $outputFile -Force }

$pkg = [System.IO.Packaging.Package]::Open(
    $outputFile,
    [System.IO.FileMode]::Create,
    [System.IO.FileAccess]::ReadWrite)

function Add-XmlPart($pkg, $uri, $contentType, $xmlContent) {
    $part   = $pkg.CreatePart([System.Uri]$uri, $contentType,
                  [System.IO.Packaging.CompressionOption]::Normal)
    $bytes  = [System.Text.Encoding]::UTF8.GetBytes($xmlContent)
    $stream = $part.GetStream()
    $stream.Write($bytes, 0, $bytes.Length)
    $stream.Close()
    return $part
}

$wbPart = Add-XmlPart $pkg "/xl/workbook.xml" `
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" `
    $workbookXml

Add-XmlPart $pkg "/xl/worksheets/sheet1.xml" `
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" `
    $sheetXml | Out-Null

Add-XmlPart $pkg "/xl/styles.xml" `
    "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" `
    $stylesXml | Out-Null

# Package-level relationship → workbook
$pkg.CreateRelationship(
    [System.Uri]"/xl/workbook.xml",
    [System.IO.Packaging.TargetMode]::Internal,
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "rId1") | Out-Null

# Workbook relationships → sheet + styles
$wbPart.CreateRelationship(
    [System.Uri]"/xl/worksheets/sheet1.xml",
    [System.IO.Packaging.TargetMode]::Internal,
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
    "rId1") | Out-Null

$wbPart.CreateRelationship(
    [System.Uri]"/xl/styles.xml",
    [System.IO.Packaging.TargetMode]::Internal,
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
    "rId2") | Out-Null

$pkg.Close()

Write-Host ""
Write-Host "Done! File saved to:" -ForegroundColor Green
Write-Host $outputFile -ForegroundColor Yellow
