# Export-ADUsersToExcel

PowerShell script that exports all **enabled Active Directory users** to a formatted `.xlsx` file — **no Excel installation required, no external modules**.

## What it exports

| Column | AD Attribute |
|---|---|
| Full Name | `DisplayName` |
| Login (SAM) | `SamAccountName` |
| E-mail | `EmailAddress` |
| Phone | `telephoneNumber` |
| Fax | `facsimileTelephoneNumber` |

## How it works

An `.xlsx` file is just a **ZIP archive** containing XML files following the [Open XML specification](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk). Instead of relying on Excel COM automation or third-party modules, this script builds the XML parts directly and packages them using `System.IO.Packaging` (`WindowsBase.dll`), which ships with every Windows installation.

```
.xlsx (ZIP)
├── [Content_Types].xml
├── _rels/.rels
└── xl/
    ├── workbook.xml
    ├── styles.xml
    ├── _rels/workbook.xml.rels
    └── worksheets/
        └── sheet1.xml
```

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+
- RSAT — Active Directory module  
  `Settings → Optional Features → RSAT: Active Directory DS and LDS Tools`

## Usage

1. Clone the repo or download the script
2. Open PowerShell and allow execution:
   ```powershell
   Set-ExecutionPolicy -Scope Process Bypass
   ```
3. Edit the two configuration lines at the top of the script:
   ```powershell
   $domain     = "YOUR_DOMAIN"   # e.g. "contoso.com"
   $outputFile = "$env:USERPROFILE\Desktop\AD_ActiveUsers.xlsx"
   ```
4. Run:
   ```powershell
   .\Export-ADUsersToExcel.ps1
   ```
5. A credential dialog will appear — enter a domain account with read access to AD.  
   *(Remove the `Get-Credential` block if the machine is already joined to the domain.)*

The file is saved to your Desktop with a timestamp: `AD_ActiveUsers_20240706_1430.xlsx`

## Output format

- Header row: dark blue background, white bold text
- Even rows: light blue zebra stripe
- AutoFilter enabled on all columns
- Column widths pre-set for readability

## Adding or removing columns

Find the `COLUMN DEFINITIONS` section and edit `$headers`, `$widths`, and `$colRefs` in sync:

```powershell
$headers = @("Full Name", "Login (SAM)", "E-mail", "Phone", "Fax")
$widths  = @(40,           25,            40,        20,       20)
$colRefs = @('A','B','C','D','E')
```

Then update the data rows inside the `foreach` loop to include the new AD property.

## Common AD properties

| Property name | Description |
|---|---|
| `Title` | Job title |
| `Department` | Department |
| `Company` | Company |
| `Manager` | Manager DN |
| `City` | City |
| `StreetAddress` | Street address |
| `MobilePhone` | Mobile number |
| `PasswordNeverExpires` | Password policy flag |
| `LastLogonDate` | Last logon timestamp |

## License

MIT — free to use, modify, and share.
