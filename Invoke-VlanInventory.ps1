<#
.SYNOPSIS
Builds an Excel reconciliation matrix for a VLAN across ping, vCenter, FortiGate,
Palo Alto and an IPMAN/IPAM Excel export.

.DESCRIPTION
This script is intentionally read-only. It does not delete, rename, create or
modify objects in vCenter, FortiGate, Palo Alto or IPMAN. It only reports the
recommended action.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string] $Cidr = "192.0.2.0/24",

    [Parameter(Mandatory = $false)]
    [string] $IpmanPath = ".\ipman.xlsx",

    [Parameter(Mandatory = $false)]
    [string] $BackupPath = ".\ServidoresRespaldos.xlsx",

    [Parameter(Mandatory = $false)]
    [string] $OutputPath = ".\Reporte-VLAN.xlsx",

    [Parameter(Mandatory = $false)]
    [string] $IpmanOutputPath = ".\IPMAN-actualizado.xls",

    [Parameter(Mandatory = $false)]
    [string] $VCenterA = "",

    [Parameter(Mandatory = $false)]
    [string] $VCenterB = "",

    [Parameter(Mandatory = $false)]
    [string] $FortiGateBaseUri = "",

    [Parameter(Mandatory = $false)]
    [string] $PaloAltoBaseUri = "",

    [Parameter(Mandatory = $false)]
    [string] $PaloAltoVsys = "vsys1",

    [Parameter(Mandatory = $false)]
    [string[]] $PaloAltoRestVersions = @("v11.2", "v11.1", "v11.0", "v10.2", "v10.1", "v10.0", "v9.1", "v9.0"),

    [Parameter(Mandatory = $false)]
    [string] $FortiGateVdom = "root",

    [Parameter(Mandatory = $false)]
    [Alias("Prefix")]
    [string] $NamePrefix = "HOST",

    [Parameter(Mandatory = $false)]
    [switch] $StopOnSourceError,

    [Parameter(Mandatory = $false)]
    [ValidateSet("Rest", "PowerCLI")]
    [string] $VCenterMethod = "Rest",

    [Parameter(Mandatory = $false)]
    [switch] $SkipVCenter,

    [Parameter(Mandatory = $false)]
    [switch] $SkipFortiGate,

    [Parameter(Mandatory = $false)]
    [switch] $SkipPaloAlto,

    [Parameter(Mandatory = $false)]
    [switch] $SkipPing,

    [Parameter(Mandatory = $false)]
    [switch] $RefreshPing,

    [Parameter(Mandatory = $false)]
    [string] $PingCachePath,

    [Parameter(Mandatory = $false)]
    [switch] $SkipIpman,

    [Parameter(Mandatory = $false)]
    [switch] $SkipBackup,

    [Parameter(Mandatory = $false)]
    [switch] $AllowUntrustedCert,

    [Parameter(Mandatory = $false)]
    [switch] $CsvOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Enable-UntrustedCertificateMode {
    if (-not $AllowUntrustedCert) {
        return
    }

    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
    if (-not ("TrustAllCertsPolicy" -as [type])) {
        Add-Type @"
using System.Net;
using System.Security.Cryptography.X509Certificates;

public class TrustAllCertsPolicy : ICertificatePolicy {
    public bool CheckValidationResult(
        ServicePoint srvPoint,
        X509Certificate certificate,
        WebRequest request,
        int certificateProblem) {
        return true;
    }
}
"@
    }
    [System.Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicy
}

function New-WebExceptionMessage {
    param(
        [Parameter(Mandatory = $true)]
        [System.Management.Automation.ErrorRecord] $ErrorRecord
    )

    $parts = [System.Collections.Generic.List[string]]::new()
    $parts.Add($ErrorRecord.Exception.Message)

    if ($ErrorRecord.Exception.InnerException) {
        $parts.Add("Inner: $($ErrorRecord.Exception.InnerException.Message)")
    }

    if ($ErrorRecord.Exception.Response) {
        try {
            $statusCode = [int] $ErrorRecord.Exception.Response.StatusCode
            $statusDescription = $ErrorRecord.Exception.Response.StatusDescription
            $parts.Add("HTTP: $statusCode $statusDescription")
            if ($statusCode -eq 499 -and $statusDescription -match "antivirus") {
                $parts.Add("Diagnostico probable: Kaspersky o inspeccion HTTPS esta bloqueando el certificado/ruta. Agrega el Palo Alto a Trusted addresses o usa un FQDN con certificado valido.")
            }
        }
        catch {
            # Some transport failures do not expose HTTP status details.
        }
    }

    $parts -join " | "
}

function Get-ObjectPropertyValue {
    param(
        [AllowNull()]
        [object] $InputObject,

        [Parameter(Mandatory = $true)]
        [string] $Name
    )

    if ($null -eq $InputObject) {
        return $null
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }

    $property.Value
}

function ConvertFrom-SecureStringToPlainText {
    param(
        [Parameter(Mandatory = $true)]
        [securestring] $SecureString
    )

    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
    try {
        [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

function ConvertTo-UInt32Ip {
    param(
        [Parameter(Mandatory = $true)]
        [string] $IpAddress
    )

    $bytes = [System.Net.IPAddress]::Parse($IpAddress).GetAddressBytes()
    [Array]::Reverse($bytes)
    [BitConverter]::ToUInt32($bytes, 0)
}

function ConvertFrom-UInt32Ip {
    param(
        [Parameter(Mandatory = $true)]
        [uint32] $Value
    )

    $bytes = [BitConverter]::GetBytes($Value)
    [Array]::Reverse($bytes)
    ([System.Net.IPAddress]::new($bytes)).ToString()
}

function ConvertTo-MaskUInt32 {
    param(
        [Parameter(Mandatory = $true)]
        [int] $PrefixLength
    )

    if ($PrefixLength -eq 0) {
        return [uint32] 0
    }

    [uint32] ([uint64]::MaxValue -shl (64 - $PrefixLength) -shr 32)
}

function ConvertFrom-NetmaskToPrefixLength {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Netmask
    )

    $mask = ConvertTo-UInt32Ip $Netmask
    $bits = [Convert]::ToString($mask, 2).PadLeft(32, "0")
    @($bits.ToCharArray() | Where-Object { $_ -eq "1" }).Count
}

function Get-Ipv4NetworkRange {
    param(
        [Parameter(Mandatory = $true)]
        [string] $NetworkCidr
    )

    if ($NetworkCidr -notmatch "^(?<ip>\d{1,3}(\.\d{1,3}){3})/(?<prefix>\d{1,2})$") {
        throw "CIDR invalido: $NetworkCidr"
    }

    $networkIp = $Matches.ip
    $prefix = [int] $Matches.prefix
    if ($prefix -lt 1 -or $prefix -gt 32) {
        throw "Prefijo CIDR no soportado: /$prefix"
    }

    $network = ConvertTo-UInt32Ip $networkIp
    $mask = ConvertTo-MaskUInt32 $prefix
    $first = $network -band $mask
    $broadcast = $first + ([uint32]::MaxValue - $mask)

    if ($prefix -lt 31) {
        $first++
        $broadcast--
    }

    for ($current = $first; $current -le $broadcast; $current++) {
        ConvertFrom-UInt32Ip $current
    }
}

function Test-IpInCidr {
    param(
        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $true)]
        [string] $Cidr
    )

    if ($Cidr -notmatch "^(?<network>\d{1,3}(\.\d{1,3}){3})/(?<prefix>\d{1,2})$") {
        return $false
    }

    $ipValue = ConvertTo-UInt32Ip $IpAddress
    $networkValue = ConvertTo-UInt32Ip $Matches.network
    $mask = ConvertTo-MaskUInt32 ([int] $Matches.prefix)
    (($ipValue -band $mask) -eq ($networkValue -band $mask))
}

function Test-IpInRange {
    param(
        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $true)]
        [string] $StartIp,

        [Parameter(Mandatory = $true)]
        [string] $EndIp
    )

    $ipValue = ConvertTo-UInt32Ip $IpAddress
    $startValue = ConvertTo-UInt32Ip $StartIp
    $endValue = ConvertTo-UInt32Ip $EndIp
    ($ipValue -ge $startValue -and $ipValue -le $endValue)
}

function Test-IpInSubnetAndMask {
    param(
        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $true)]
        [string] $NetworkAddress,

        [Parameter(Mandatory = $true)]
        [string] $Netmask
    )

    if ($Netmask -eq "255.255.255.255") {
        return $IpAddress -eq $NetworkAddress
    }

    $prefix = ConvertFrom-NetmaskToPrefixLength $Netmask
    Test-IpInCidr -IpAddress $IpAddress -Cidr "$NetworkAddress/$prefix"
}

function Test-CellLooksLikeIp {
    param(
        [AllowNull()]
        [object] $Value
    )

    if ($null -eq $Value) {
        return $false
    }

    [string] $text = $Value
    $text -match "\b\d{1,3}(\.\d{1,3}){3}\b"
}

function Get-FirstIpFromText {
    param(
        [AllowNull()]
        [object] $Value
    )

    if ($null -eq $Value) {
        return $null
    }

    [string] $text = $Value
    $match = [regex]::Match($text, "\b\d{1,3}(\.\d{1,3}){3}\b")
    if ($match.Success) {
        return $match.Value
    }
    $null
}

function Test-NameLooksLikeInventoryObject {
    param(
        [AllowNull()]
        [object] $Value
    )

    if ($null -eq $Value) {
        return $false
    }

    [string] $text = $Value
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $false
    }

    $text.Trim() -match "^(HSNG|HSG|HSRV|PROD)[_\-]"
}

function ConvertTo-LookupKey {
    param(
        [AllowNull()]
        [object] $Value
    )

    if ($null -eq $Value) {
        return ""
    }

    ([string] $Value).ToLowerInvariant() -replace "[^a-z0-9]", ""
}

function ConvertTo-TentativeName {
    param(
        [AllowNull()]
        [string] $CurrentName,

        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $true)]
        [string] $Prefix
    )

    if ([string]::IsNullOrWhiteSpace($CurrentName) -or $CurrentName -in @("-", "NO EXISTE", "N/A")) {
        return "$Prefix`_PENDIENTE_$IpAddress"
    }

    $name = $CurrentName.Trim()
    $escapedIp = [regex]::Escape($IpAddress)
    $name = [regex]::Replace($name, "([_\-\s]+)?$escapedIp$", "", "IgnoreCase").Trim("_", "-", " ")
    $name = [regex]::Replace($name, "^((HSRV|HSG|HSNG|PROD|SRV|VM)[_\-\s]+)+", "", "IgnoreCase").Trim("_", "-", " ")
    $name = [regex]::Replace($name, "[_\-\s]+", "")

    if ([string]::IsNullOrWhiteSpace($name)) {
        $name = "PENDIENTE"
    }

    "$Prefix`_$name`_$IpAddress"
}

function New-ObjectIndex {
    $comparer = [StringComparer]::OrdinalIgnoreCase
    [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new($comparer)
}

function Add-IndexedObject {
    param(
        [Parameter(Mandatory = $true)]
        $Index,

        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $true)]
        [object] $Value
    )

    if (-not $Index.ContainsKey($IpAddress)) {
        $Index[$IpAddress] = [System.Collections.Generic.List[object]]::new()
    }
    $Index[$IpAddress].Add($Value)
}

function Get-IndexedNames {
    param(
        [Parameter(Mandatory = $true)]
        $Index,

        [Parameter(Mandatory = $true)]
        [string] $IpAddress
    )

    if (-not $Index.ContainsKey($IpAddress)) {
        return @()
    }

    @($Index[$IpAddress] | ForEach-Object { $_.Name } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
}

function Select-PreferredAddressName {
    param(
        [Parameter(Mandatory = $false)]
        [AllowEmptyCollection()]
        [AllowNull()]
        [string[]] $Names = @(),

        [Parameter(Mandatory = $true)]
        [string] $IpAddress
    )

    if ($null -eq $Names -or $Names.Count -eq 0) {
        return $null
    }

    $ignoredPatterns = @(
        "^all$",
        "^FABRIC_DEVICE$",
        "^FIREWALL_AUTH_PORTAL_ADDRESS$",
        "^VLAN_",
        "^SSLVPN",
        "^QUARANTINE",
        "^ADDRGRP"
    )

    $candidates = @(
        $Names |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            ForEach-Object {
                $name = $_.Trim()
                $isIgnored = $false
                foreach ($pattern in $ignoredPatterns) {
                    if ($name -match $pattern) {
                        $isIgnored = $true
                        break
                    }
                }

                $containsIp = $name -match [regex]::Escape($IpAddress)
                $hasNamingPrefix = $name -match "^(HSNG|HSG|HSRV|PROD)[_\-]"

                [pscustomobject]@{
                    Name = $name
                    Score = if ($containsIp -and $hasNamingPrefix) {
                        100
                    }
                    elseif ($containsIp) {
                        90
                    }
                    elseif ($hasNamingPrefix -and -not $isIgnored) {
                        80
                    }
                    elseif (-not $isIgnored) {
                        60
                    }
                    else {
                        0
                    }
                    IsSpecific = (-not $isIgnored)
                }
            } |
            Sort-Object -Property Score -Descending
    )

    $preferred = @($candidates | Where-Object { $_.IsSpecific -and $_.Score -gt 0 } | Select-Object -First 1)
    if ($preferred.Count -eq 0) {
        return $null
    }

    [string] $preferred[0].Name
}

function Get-PrioritizedVCenterObjects {
    param(
        [Parameter(Mandatory = $true)]
        $Index,

        [Parameter(Mandatory = $true)]
        [string] $IpAddress
    )

    if (-not $Index.ContainsKey($IpAddress)) {
        return @()
    }

    $objects = @($Index[$IpAddress])
    $fromA = @($objects | Where-Object { $_.Source -eq "VCenter A" })
    if ($fromA.Count -gt 0) {
        return $fromA
    }

    @($objects | Where-Object { $_.Source -eq "VCenter B" })
}

function Import-IpmanWorkbook {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Path,

        [Parameter(Mandatory = $false)]
        $MetadataIndex
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        Write-Warning "No se encontro el archivo IPMAN: $Path"
        return @{}
    }

    $excel = $null
    $workbook = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Open((Resolve-Path -LiteralPath $Path).Path)
        $sheet = $workbook.Worksheets.Item(1)
        $usedRange = $sheet.UsedRange
        $rowCount = $usedRange.Rows.Count
        $columnCount = $usedRange.Columns.Count

        $headerRow = $null
        $ipColumn = $null
        $ipmanColumn = $null

        for ($row = 1; $row -le [Math]::Min($rowCount, 20); $row++) {
            for ($column = 1; $column -le $columnCount; $column++) {
                $cellText = [string] $sheet.Cells.Item($row, $column).Text
                if ($cellText.Trim() -eq "IP") {
                    $headerRow = $row
                    $ipColumn = $column
                }
                if ($cellText.Trim() -match "IPMAN|IPAM") {
                    $ipmanColumn = $column
                }
            }
            if ($null -ne $headerRow -and $null -ne $ipColumn) {
                break
            }
        }

        $result = @{}

        if ($null -ne $headerRow -and $null -ne $ipColumn) {
            if ($null -eq $ipmanColumn) {
                for ($column = 1; $column -le $columnCount; $column++) {
                    $headerText = [string] $sheet.Cells.Item($headerRow, $column).Text
                    if ($headerText.Trim() -match "Nombre|Name|Hostname|Info") {
                        $ipmanColumn = $column
                        break
                    }
                }
            }

            for ($row = $headerRow + 1; $row -le $rowCount; $row++) {
                $ip = Get-FirstIpFromText $sheet.Cells.Item($row, $ipColumn).Text
                if ($null -eq $ip) {
                    continue
                }

                $info = $null
                if ($null -ne $ipmanColumn) {
                    $info = [string] $sheet.Cells.Item($row, $ipmanColumn).Text
                }

                if ([string]::IsNullOrWhiteSpace($info) -or $info -eq "-") {
                    $info = $null
                    for ($column = 1; $column -le $columnCount; $column++) {
                        $candidate = [string] $sheet.Cells.Item($row, $column).Text
                        if ((Test-NameLooksLikeInventoryObject $candidate) -or $candidate -match [regex]::Escape($ip)) {
                            $info = $candidate
                            break
                        }
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($info)) {
                    $result[$ip] = $info
                    if ($null -ne $MetadataIndex) {
                        $nameColumn = $null
                        if ($null -ne $ipmanColumn -and -not [string]::IsNullOrWhiteSpace([string] $sheet.Cells.Item($row, $ipmanColumn).Text)) {
                            $nameColumn = $ipmanColumn
                        }
                        else {
                            for ($column = 1; $column -le $columnCount; $column++) {
                                $candidate = [string] $sheet.Cells.Item($row, $column).Text
                                if ($candidate -eq $info) {
                                    $nameColumn = $column
                                    break
                                }
                            }
                        }

                        if ($null -ne $nameColumn) {
                            $MetadataIndex[$ip] = [pscustomobject]@{
                                Row = $row
                                Column = $nameColumn
                                CurrentName = $info
                            }
                        }
                    }
                }
            }
        }
        else {
            for ($row = 1; $row -le $rowCount; $row++) {
                $rowIp = $null
                $rowInfo = $null
                for ($column = 1; $column -le $columnCount; $column++) {
                    $text = [string] $sheet.Cells.Item($row, $column).Text
                    $ip = Get-FirstIpFromText $text
                    if ($null -ne $ip -and $null -eq $rowIp) {
                        $rowIp = $ip
                    }
                    if (Test-NameLooksLikeInventoryObject $text) {
                        $rowInfo = $text
                    }
                }
                if ($null -ne $rowIp -and -not [string]::IsNullOrWhiteSpace($rowInfo)) {
                    $result[$rowIp] = $rowInfo
                    if ($null -ne $MetadataIndex) {
                        $nameColumn = $null
                        for ($column = 1; $column -le $columnCount; $column++) {
                            if ([string] $sheet.Cells.Item($row, $column).Text -eq $rowInfo) {
                                $nameColumn = $column
                                break
                            }
                        }

                        if ($null -ne $nameColumn) {
                            $MetadataIndex[$rowIp] = [pscustomobject]@{
                                Row = $row
                                Column = $nameColumn
                                CurrentName = $rowInfo
                            }
                        }
                    }
                }
            }
        }

        $result
    }
    finally {
        if ($null -ne $workbook) {
            $workbook.Close($false) | Out-Null
        }
        if ($null -ne $excel) {
            $excel.Quit() | Out-Null
            [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    }
}

function ConvertFrom-XlsxColumnName {
    param(
        [Parameter(Mandatory = $true)]
        [string] $ColumnName
    )

    $result = 0
    foreach ($character in $ColumnName.ToUpperInvariant().ToCharArray()) {
        $result = ($result * 26) + ([int][char]$character - [int][char]'A' + 1)
    }
    $result
}

function Get-XlsxSharedStrings {
    param(
        [Parameter(Mandatory = $true)]
        $Zip
    )

    $sharedStrings = [System.Collections.Generic.List[string]]::new()
    $entry = $Zip.GetEntry("xl/sharedStrings.xml")
    if ($null -eq $entry) {
        return $sharedStrings
    }

    $reader = [System.IO.StreamReader]::new($entry.Open())
    try {
        [xml] $xml = $reader.ReadToEnd()
    }
    finally {
        $reader.Close()
    }

    $namespaceManager = [System.Xml.XmlNamespaceManager]::new($xml.NameTable)
    $namespaceManager.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

    foreach ($stringItem in $xml.SelectNodes("//x:si", $namespaceManager)) {
        $text = ($stringItem.SelectNodes(".//x:t", $namespaceManager) | ForEach-Object { $_.'#text' }) -join ""
        $sharedStrings.Add([string] $text)
    }

    $sharedStrings
}

function Get-XlsxRows {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Path
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $rows = [System.Collections.Generic.List[hashtable]]::new()
    $zip = [System.IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $Path).Path)
    try {
        $sharedStrings = @(Get-XlsxSharedStrings -Zip $zip)
        $worksheetEntries = @($zip.Entries | Where-Object { $_.FullName -match "^xl/worksheets/sheet\d+\.xml$" } | Sort-Object FullName)

        foreach ($entry in $worksheetEntries) {
            $reader = [System.IO.StreamReader]::new($entry.Open())
            try {
                [xml] $xml = $reader.ReadToEnd()
            }
            finally {
                $reader.Close()
            }

            $namespaceManager = [System.Xml.XmlNamespaceManager]::new($xml.NameTable)
            $namespaceManager.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

            foreach ($row in $xml.SelectNodes("//x:sheetData/x:row", $namespaceManager)) {
                $rowValues = @{}
                foreach ($cell in $row.SelectNodes("x:c", $namespaceManager)) {
                    $cellReference = $cell.GetAttribute("r")
                    if ($cellReference -notmatch "^(?<column>[A-Z]+)\d+$") {
                        continue
                    }

                    $columnNumber = ConvertFrom-XlsxColumnName $Matches.column
                    $type = $cell.GetAttribute("t")
                    $valueNode = $cell.SelectSingleNode("x:v", $namespaceManager)
                    $text = $null

                    if ($type -eq "inlineStr") {
                        $text = ($cell.SelectNodes(".//x:t", $namespaceManager) | ForEach-Object { $_.'#text' }) -join ""
                    }
                    elseif ($null -ne $valueNode) {
                        $text = [string] $valueNode.InnerText
                        if ($type -eq "s") {
                            $index = [int] $text
                            if ($index -ge 0 -and $index -lt $sharedStrings.Count) {
                                $text = $sharedStrings[$index]
                            }
                        }
                    }

                    if (-not [string]::IsNullOrWhiteSpace($text)) {
                        $rowValues[$columnNumber] = $text.Trim()
                    }
                }

                if ($rowValues.Count -gt 0) {
                    $rows.Add($rowValues)
                }
            }
        }
    }
    finally {
        $zip.Dispose()
    }

    $rows
}

function New-BackupIndex {
    [pscustomobject]@{
        ByIp = @{}
        RawNames = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        NormalizedNames = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        HasError = $false
        Error = $null
    }
}

function Add-BackupRecord {
    param(
        [Parameter(Mandatory = $true)]
        $BackupIndex,

        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $true)]
        [string] $Name
    )

    if ([string]::IsNullOrWhiteSpace($Name)) {
        return
    }

    $cleanName = $Name.Trim()
    if (-not $BackupIndex.ByIp.ContainsKey($IpAddress)) {
        $BackupIndex.ByIp[$IpAddress] = [System.Collections.Generic.List[string]]::new()
    }
    $BackupIndex.ByIp[$IpAddress].Add($cleanName)
    [void] $BackupIndex.RawNames.Add($cleanName)

    $lookupKey = ConvertTo-LookupKey $cleanName
    if (-not [string]::IsNullOrWhiteSpace($lookupKey)) {
        [void] $BackupIndex.NormalizedNames.Add($lookupKey)
    }
}

function Import-BackupWorkbook {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Path
    )

    $index = New-BackupIndex
    if (-not (Test-Path -LiteralPath $Path)) {
        $index.HasError = $true
        $index.Error = "No se encontro el archivo de respaldos: $Path"
        return $index
    }

    if ([System.IO.Path]::GetExtension($Path) -notin @(".xlsx", ".xlsm")) {
        $index.HasError = $true
        $index.Error = "El archivo de respaldos debe ser .xlsx o .xlsm: $Path"
        return $index
    }

    try {
        $rows = @(Get-XlsxRows -Path $Path)
        $ipColumn = $null
        $nameColumn = $null

        foreach ($row in $rows) {
            foreach ($column in $row.Keys) {
                $text = [string] $row[$column]
                if ($text -match "(?i)^(IP\s+Servidor|IP)$") {
                    $ipColumn = [int] $column
                }
                if ($text -match "(?i)^(Nombre\s+Servidor|Servidor|Nombre)$") {
                    $nameColumn = [int] $column
                }
            }

            if ($null -ne $ipColumn -and $null -ne $nameColumn) {
                $ip = if ($row.ContainsKey($ipColumn)) { Get-FirstIpFromText $row[$ipColumn] } else { $null }
                $name = if ($row.ContainsKey($nameColumn)) { [string] $row[$nameColumn] } else { $null }
                if ($null -ne $ip -and -not [string]::IsNullOrWhiteSpace($name) -and $name -notmatch "(?i)^Nombre\s+Servidor$") {
                    Add-BackupRecord -BackupIndex $index -IpAddress $ip -Name $name
                    continue
                }
            }

            $rowIps = @($row.Values | ForEach-Object { Get-FirstIpFromText $_ } | Where-Object { $null -ne $_ } | Select-Object -Unique)
            if ($rowIps.Count -eq 0) {
                continue
            }

            $fallbackName = @(
                $row.Values |
                    Where-Object {
                        -not [string]::IsNullOrWhiteSpace($_) -and
                        -not (Test-CellLooksLikeIp $_) -and
                        $_ -notmatch "(?i)^(OK|Estado|IP Servidor|Nombre Servidor|Ambiente|Producci[oó]n|Diario|Semanal|Mensual)$" -and
                        $_ -notmatch "^\d+(\.\d+)?$"
                    } |
                    Select-Object -First 1
            )

            if ($fallbackName.Count -gt 0) {
                foreach ($ip in $rowIps) {
                    Add-BackupRecord -BackupIndex $index -IpAddress $ip -Name ([string] $fallbackName[0])
                }
            }
        }
    }
    catch {
        $index.HasError = $true
        $index.Error = $_.Exception.Message
    }

    $index
}

function Test-BackupExists {
    param(
        [Parameter(Mandatory = $true)]
        $BackupIndex,

        [Parameter(Mandatory = $true)]
        [string] $IpAddress,

        [Parameter(Mandatory = $false)]
        [AllowEmptyCollection()]
        [string[]] $CandidateNames = @()
    )

    if ($BackupIndex.HasError) {
        return $false
    }

    if ($BackupIndex.ByIp.ContainsKey($IpAddress)) {
        return $true
    }

    foreach ($name in @($CandidateNames)) {
        if ([string]::IsNullOrWhiteSpace($name)) {
            continue
        }

        if ($BackupIndex.RawNames.Contains($name)) {
            return $true
        }

        $lookupKey = ConvertTo-LookupKey $name
        if (-not [string]::IsNullOrWhiteSpace($lookupKey) -and $BackupIndex.NormalizedNames.Contains($lookupKey)) {
            return $true
        }
    }

    $false
}

function Get-DefaultPingCachePath {
    param(
        [Parameter(Mandatory = $true)]
        [string] $NetworkCidr
    )

    $safeName = $NetworkCidr -replace "[^\w\.-]", "_"
    Join-Path -Path (Join-Path -Path $PSScriptRoot -ChildPath ".cache") -ChildPath "ping-$safeName.csv"
}

function Get-PingIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        [string] $CachePath,

        [Parameter(Mandatory = $false)]
        [switch] $Refresh
    )

    $result = @{}

    if ($SkipPing) {
        foreach ($ip in $IpAddresses) {
            $result[$ip] = $false
        }
        return $result
    }

    if (-not $Refresh -and (Test-Path -LiteralPath $CachePath)) {
        Write-Host "Usando cache de ping: $CachePath"
        $cachedRows = @(Import-Csv -LiteralPath $CachePath)
        foreach ($row in $cachedRows) {
            if ($null -eq $row.IP -or $null -eq $row.Alive) {
                continue
            }

            if ($IpAddresses -contains $row.IP) {
                $result[$row.IP] = [System.Convert]::ToBoolean($row.Alive)
            }
        }

        $missingIps = @($IpAddresses | Where-Object { -not $result.ContainsKey($_) })
        if ($missingIps.Count -eq 0) {
            return $result
        }

        Write-Warning "El cache de ping no tenia $($missingIps.Count) IP(s). Solo se mediran esas IPs faltantes."
    }

    foreach ($ip in $IpAddresses) {
        if ($result.ContainsKey($ip)) {
            continue
        }

        Write-Progress -Activity "Ping de VLAN" -Status $ip
        $result[$ip] = Test-Connection -ComputerName $ip -Count 1 -Quiet -ErrorAction SilentlyContinue
    }
    Write-Progress -Activity "Ping de VLAN" -Completed

    $cacheDirectory = Split-Path -Path $CachePath -Parent
    if (-not [string]::IsNullOrWhiteSpace($cacheDirectory) -and -not (Test-Path -LiteralPath $cacheDirectory)) {
        New-Item -Path $cacheDirectory -ItemType Directory -Force | Out-Null
    }

    $IpAddresses |
        ForEach-Object {
            [pscustomobject]@{
                IP = $_
                Alive = [bool] $result[$_]
                CheckedAt = (Get-Date).ToString("s")
            }
        } |
        Export-Csv -Path $CachePath -NoTypeInformation -Encoding UTF8

    Write-Host "Cache de ping guardado: $CachePath"
    $result
}

function Get-VCenterVmIndexPowerCli {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $ServerA,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $ServerB
    )

    $index = New-ObjectIndex
    if ($SkipVCenter) {
        return $index
    }

    if ([string]::IsNullOrWhiteSpace($ServerA) -and [string]::IsNullOrWhiteSpace($ServerB)) {
        throw "Indica al menos un vCenter con -VCenterA o -VCenterB, o usa -SkipVCenter."
    }

    if (-not (Get-Module -ListAvailable -Name VMware.PowerCLI)) {
        throw "No se encontro VMware.PowerCLI. Instala con: Install-Module VMware.PowerCLI -Scope CurrentUser"
    }

    Import-Module VMware.PowerCLI -ErrorAction Stop
    if ($AllowUntrustedCert) {
        Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -Scope Session -Confirm:$false | Out-Null
    }

    $credential = Get-Credential -Message "Credenciales de solo lectura para vCenter A y B"
    $targets = @()
    if (-not [string]::IsNullOrWhiteSpace($ServerA)) {
        $targets += [pscustomobject]@{ Server = $ServerA; Label = "VCenter A" }
    }
    if (-not [string]::IsNullOrWhiteSpace($ServerB)) {
        $targets += [pscustomobject]@{ Server = $ServerB; Label = "VCenter B" }
    }

    $ipLookup = @{}
    foreach ($ip in $IpAddresses) {
        $ipLookup[$ip] = $true
    }

    foreach ($target in $targets) {
        Write-Host "Consultando $($target.Label): $($target.Server)"
        $connection = $null
        try {
            $connection = Connect-VIServer -Server $target.Server -Credential $credential -ErrorAction Stop
            $vms = Get-VM -Server $connection
            foreach ($vm in $vms) {
                $guest = $null
                try {
                    $guest = Get-VMGuest -VM $vm -ErrorAction SilentlyContinue
                }
                catch {
                    $guest = $null
                }

                if ($null -eq $guest -or $null -eq $guest.IPAddress) {
                    continue
                }

                foreach ($ip in @($guest.IPAddress)) {
                    if ($ipLookup.ContainsKey($ip)) {
                        Add-IndexedObject -Index $index -IpAddress $ip -Value ([pscustomobject]@{
                            Name = $vm.Name
                            Source = $target.Label
                        })
                    }
                }
            }
        }
        finally {
            if ($null -ne $connection) {
                Disconnect-VIServer -Server $connection -Confirm:$false | Out-Null
            }
        }
    }

    $index
}

function New-VSphereRestSession {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Server,

        [Parameter(Mandatory = $true)]
        [pscredential] $Credential
    )

    $baseUri = "https://$Server"
    $password = ConvertFrom-SecureStringToPlainText $Credential.Password
    $basic = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("$($Credential.UserName):$password"))
    $headers = @{ Authorization = "Basic $basic" }

    try {
        $sessionResponse = Invoke-RestMethod -Uri "$baseUri/api/session" -Method Post -Headers $headers -UseBasicParsing -TimeoutSec 30
        $sessionId = if ($sessionResponse -is [string]) { $sessionResponse } elseif ($sessionResponse.value) { $sessionResponse.value } else { $sessionResponse }
        return [pscustomobject]@{
            BaseUri = $baseUri
            Style = "Api"
            Headers = @{ "vmware-api-session-id" = [string] $sessionId }
        }
    }
    catch {
        $sessionResponse = Invoke-RestMethod -Uri "$baseUri/rest/com/vmware/cis/session" -Method Post -Headers $headers -UseBasicParsing -TimeoutSec 30
        $sessionId = if ($sessionResponse.value) { $sessionResponse.value } else { $sessionResponse }
        return [pscustomobject]@{
            BaseUri = $baseUri
            Style = "Rest"
            Headers = @{ "vmware-api-session-id" = [string] $sessionId }
        }
    }
}

function Invoke-VSphereRest {
    param(
        [Parameter(Mandatory = $true)]
        $Session,

        [Parameter(Mandatory = $true)]
        [string] $ApiPath,

        [Parameter(Mandatory = $true)]
        [string] $RestPath
    )

    $path = if ($Session.Style -eq "Api") { $ApiPath } else { $RestPath }
    Invoke-RestMethod -Uri "$($Session.BaseUri)$path" -Method Get -Headers $Session.Headers -UseBasicParsing -TimeoutSec 45
}

function Get-ResponseItems {
    param(
        [AllowNull()]
        [object] $Response
    )

    if ($null -eq $Response) {
        return @()
    }

    if ($Response.PSObject.Properties.Name -contains "value") {
        return @($Response.value)
    }

    @($Response)
}

function Get-VCenterRestGuestIps {
    param(
        [Parameter(Mandatory = $true)]
        $Session,

        [Parameter(Mandatory = $true)]
        [string] $VmId
    )

    $escapedVmId = [uri]::EscapeDataString($VmId)
    $ips = [System.Collections.Generic.List[string]]::new()

    try {
        $identity = Invoke-VSphereRest -Session $Session -ApiPath "/api/vcenter/vm/$escapedVmId/guest/identity" -RestPath "/rest/vcenter/vm/$escapedVmId/guest/identity"
        $identityValue = if ($identity.PSObject.Properties.Name -contains "value") { $identity.value } else { $identity }
        if ($null -ne $identityValue.ip_address -and (Test-CellLooksLikeIp $identityValue.ip_address)) {
            $ips.Add([string] $identityValue.ip_address)
        }
    }
    catch {
        # VM sin VMware Tools o endpoint no disponible; se intenta con interfaces.
    }

    try {
        $interfacesResponse = Invoke-VSphereRest -Session $Session -ApiPath "/api/vcenter/vm/$escapedVmId/guest/networking/interfaces" -RestPath "/rest/vcenter/vm/$escapedVmId/guest/networking/interfaces"
        $interfaces = @(Get-ResponseItems -Response $interfacesResponse)
        foreach ($interface in $interfaces) {
            $ipEntries = @()
            if ($null -ne $interface.ip -and $null -ne $interface.ip.ip_addresses) {
                $ipEntries = @($interface.ip.ip_addresses)
            }
            elseif ($null -ne $interface.ip_addresses) {
                $ipEntries = @($interface.ip_addresses)
            }

            foreach ($entry in $ipEntries) {
                $candidate = if ($entry.PSObject.Properties.Name -contains "ip_address") { $entry.ip_address } else { $entry }
                if ($null -ne $candidate -and (Test-CellLooksLikeIp $candidate)) {
                    $ips.Add([string] $candidate)
                }
            }
        }
    }
    catch {
        # Algunas versiones/permisos no exponen interfaces por REST.
    }

    @($ips | Select-Object -Unique)
}

function Get-VCenterVmIndexRest {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $ServerA,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $ServerB
    )

    $index = New-ObjectIndex
    if ($SkipVCenter) {
        return $index
    }

    if ([string]::IsNullOrWhiteSpace($ServerA) -and [string]::IsNullOrWhiteSpace($ServerB)) {
        throw "Indica al menos un vCenter con -VCenterA o -VCenterB, o usa -SkipVCenter."
    }

    $credential = Get-Credential -Message "Credenciales de solo lectura para vCenter A y B"
    $targets = @()
    if (-not [string]::IsNullOrWhiteSpace($ServerA)) {
        $targets += [pscustomobject]@{ Server = $ServerA; Label = "VCenter A" }
    }
    if (-not [string]::IsNullOrWhiteSpace($ServerB)) {
        $targets += [pscustomobject]@{ Server = $ServerB; Label = "VCenter B" }
    }

    $ipLookup = @{}
    foreach ($ip in $IpAddresses) {
        $ipLookup[$ip] = $true
    }

    foreach ($target in $targets) {
        Write-Host "Consultando $($target.Label) por REST: $($target.Server)"
        try {
            $session = New-VSphereRestSession -Server $target.Server -Credential $credential
            $vmsResponse = Invoke-VSphereRest -Session $session -ApiPath "/api/vcenter/vm" -RestPath "/rest/vcenter/vm"
            $vms = @(Get-ResponseItems -Response $vmsResponse)

            foreach ($vm in $vms) {
                $vmId = if ($vm.PSObject.Properties.Name -contains "vm") { [string] $vm.vm } else { [string] $vm.vm_id }
                if ([string]::IsNullOrWhiteSpace($vmId)) {
                    continue
                }

                $vmName = [string] $vm.name
                $guestIps = @(Get-VCenterRestGuestIps -Session $session -VmId $vmId)
                foreach ($ip in $guestIps) {
                    if ($ipLookup.ContainsKey($ip)) {
                        Add-IndexedObject -Index $index -IpAddress $ip -Value ([pscustomobject]@{
                            Name = $vmName
                            Source = $target.Label
                        })
                    }
                }
            }
        }
        catch {
            Write-Warning "No se pudo consultar $($target.Label) por REST: $($_.Exception.Message)"
        }
    }

    $index
}

function Get-VCenterVmIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $ServerA,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $ServerB
    )

    if ($VCenterMethod -eq "PowerCLI") {
        return Get-VCenterVmIndexPowerCli -IpAddresses $IpAddresses -ServerA $ServerA -ServerB $ServerB
    }

    Get-VCenterVmIndexRest -IpAddresses $IpAddresses -ServerA $ServerA -ServerB $ServerB
}

function Invoke-FortiGateApi {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Uri,

        [Parameter(Mandatory = $false)]
        [string] $Token,

        [Parameter(Mandatory = $false)]
        $WebSession
    )

    if ($null -ne $WebSession) {
        try {
            return Invoke-RestMethod -Uri $Uri -Method Get -WebSession $WebSession -UseBasicParsing -TimeoutSec 30
        }
        catch {
            throw "FortiGate login web fallo al consultar API: $(New-WebExceptionMessage -ErrorRecord $_)"
        }
    }

    if ([string]::IsNullOrWhiteSpace($Token)) {
        throw "FortiGate requiere API token o login web."
    }

    try {
        return Invoke-RestMethod -Uri $Uri -Method Get -Headers @{ Authorization = "Bearer $Token" } -UseBasicParsing -TimeoutSec 30
    }
    catch {
        $firstError = New-WebExceptionMessage -ErrorRecord $_
        $separator = if ($Uri.Contains("?")) { "&" } else { "?" }
        $uriWithToken = "$Uri$($separator)access_token=$([uri]::EscapeDataString($Token))"

        try {
            return Invoke-RestMethod -Uri $uriWithToken -Method Get -UseBasicParsing -TimeoutSec 30
        }
        catch {
            $secondError = New-WebExceptionMessage -ErrorRecord $_
            throw "FortiGate API no respondio con token. Header Bearer: $firstError. Query access_token: $secondError"
        }
    }
}

function Get-PaloAltoApiKey {
    param(
        [Parameter(Mandatory = $true)]
        [string] $BaseUri
    )

    Write-Host "Palo Alto: usa API key si la tienes. Si presionas Enter, se intentara generar una con usuario/contrasena."
    $keySecure = Read-Host "Palo Alto API key" -AsSecureString
    $key = ConvertFrom-SecureStringToPlainText $keySecure
    if (-not [string]::IsNullOrWhiteSpace($key)) {
        return $key
    }

    $credential = Get-Credential -Message "Credenciales Palo Alto de solo lectura"
    $password = ConvertFrom-SecureStringToPlainText $credential.Password
    $body = @{
        type = "keygen"
        user = $credential.UserName
        password = $password
    }

    try {
        [xml] $keyResponse = Invoke-RestMethod -Uri "$BaseUri/api/" -Method Post -Body $body -ContentType "application/x-www-form-urlencoded" -UseBasicParsing -TimeoutSec 30
    }
    catch {
        throw "No se pudo generar API key de Palo Alto por POST: $(New-WebExceptionMessage -ErrorRecord $_)"
    }

    $generatedKey = [string] $keyResponse.response.result.key
    if ([string]::IsNullOrWhiteSpace($generatedKey)) {
        throw "Palo Alto no devolvio API key. Respuesta: $($keyResponse.OuterXml)"
    }

    $generatedKey
}

function New-SourceErrorIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Source,

        [Parameter(Mandatory = $true)]
        [string] $Message
    )

    $index = New-ObjectIndex
    $index["__SOURCE_ERROR__"] = [System.Collections.Generic.List[object]]::new()
    $index["__SOURCE_ERROR__"].Add([pscustomobject]@{
        Source = $Source
        Name = "PENDIENTE ERROR"
        Error = $Message
    })
    $index
}

function Test-SourceHasError {
    param(
        [Parameter(Mandatory = $true)]
        $Index
    )

    $Index.ContainsKey("__SOURCE_ERROR__")
}

function Get-SourceErrorMessage {
    param(
        [Parameter(Mandatory = $true)]
        $Index
    )

    if (-not (Test-SourceHasError -Index $Index)) {
        return $null
    }

    [string] $Index["__SOURCE_ERROR__"][0].Error
}

function Get-FortiGateAddressIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $BaseUri,

        [Parameter(Mandatory = $true)]
        [string] $Vdom
    )

    $index = New-ObjectIndex
    if ($SkipFortiGate) {
        return $index
    }

    if ([string]::IsNullOrWhiteSpace($BaseUri)) {
        throw "Indica -FortiGateBaseUri o usa -SkipFortiGate."
    }

    Write-Host "FortiGate: usa token API si lo tienes. Si presionas Enter, se intentara login web de solo lectura."
    $tokenSecure = Read-Host "FortiGate API token" -AsSecureString
    $token = ConvertFrom-SecureStringToPlainText $tokenSecure

    $webSession = $null
    if ([string]::IsNullOrWhiteSpace($token)) {
        $credential = Get-Credential -Message "Credenciales FortiGate de solo lectura"
        $password = ConvertFrom-SecureStringToPlainText $credential.Password
        $loginBody = "username=$([uri]::EscapeDataString($credential.UserName))&secretkey=$([uri]::EscapeDataString($password))"
        Invoke-WebRequest -Uri "$BaseUri/logincheck" -Method Post -Body $loginBody -SessionVariable webSession -UseBasicParsing -TimeoutSec 30 | Out-Null
    }

    $uri = "$BaseUri/api/v2/cmdb/firewall/address?vdom=$([uri]::EscapeDataString($Vdom))"
    $response = Invoke-FortiGateApi -Uri $uri -Token $token -WebSession $webSession

    $objects = @($response.results)
    foreach ($addressObject in $objects) {
        $name = [string] (Get-ObjectPropertyValue -InputObject $addressObject -Name "name")
        $subnet = Get-ObjectPropertyValue -InputObject $addressObject -Name "subnet"
        $startIp = Get-ObjectPropertyValue -InputObject $addressObject -Name "start-ip"
        $endIp = Get-ObjectPropertyValue -InputObject $addressObject -Name "end-ip"

        foreach ($ip in $IpAddresses) {
            $matches = $false

            if ($null -ne $subnet) {
                $subnetParts = @($subnet)
                if ($subnetParts.Count -eq 1) {
                    $subnetParts = ([string] $subnetParts[0]).Split(" ", [System.StringSplitOptions]::RemoveEmptyEntries)
                }
                if ($subnetParts.Count -ge 2) {
                    $matches = Test-IpInSubnetAndMask -IpAddress $ip -NetworkAddress $subnetParts[0] -Netmask $subnetParts[1]
                }
            }

            if (-not $matches -and $null -ne $startIp -and $null -ne $endIp) {
                $matches = Test-IpInRange -IpAddress $ip -StartIp $startIp -EndIp $endIp
            }

            if ($matches) {
                Add-IndexedObject -Index $index -IpAddress $ip -Value ([pscustomobject]@{
                    Name = $name
                    Source = "FortiGate"
                })
            }
        }
    }

    $index
}


function Get-PaloAltoAddressIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $BaseUri,

        [Parameter(Mandatory = $true)]
        [string] $Vsys
    )

    $index = New-ObjectIndex
    if ($SkipPaloAlto) {
        return $index
    }

    if ([string]::IsNullOrWhiteSpace($BaseUri)) {
        throw "Indica -PaloAltoBaseUri o usa -SkipPaloAlto."
    }

    $key = Get-PaloAltoApiKey -BaseUri $BaseUri

    $xpath = "/config/devices/entry/vsys/entry[@name='$Vsys']/address"
    $headers = @{
        "X-PAN-KEY" = $key
    }
    $body = @{
        type = "config"
        action = "get"
        xpath = $xpath
    }
    try {
        [xml] $addressResponse = Invoke-RestMethod -Uri "$BaseUri/api/" -Method Post -Headers $headers -Body $body -ContentType "application/x-www-form-urlencoded" -UseBasicParsing -TimeoutSec 30
    }
    catch {
        throw "No se pudo consultar objetos de direccion en Palo Alto: $(New-WebExceptionMessage -ErrorRecord $_)"
    }
    $entries = @($addressResponse.response.result.address.entry)

    foreach ($entry in $entries) {
        $name = [string] (Get-ObjectPropertyValue -InputObject $entry -Name "name")
        $ipNetmask = [string] (Get-ObjectPropertyValue -InputObject $entry -Name "ip-netmask")
        $ipRange = [string] (Get-ObjectPropertyValue -InputObject $entry -Name "ip-range")

        foreach ($ip in $IpAddresses) {
            $matches = $false

            if (-not [string]::IsNullOrWhiteSpace($ipNetmask)) {
                if ($ipNetmask -match "/") {
                    $matches = Test-IpInCidr -IpAddress $ip -Cidr $ipNetmask
                }
                else {
                    $matches = ($ipNetmask -eq $ip)
                }
            }

            if (-not $matches -and -not [string]::IsNullOrWhiteSpace($ipRange)) {
                $rangeParts = $ipRange.Split("-", [System.StringSplitOptions]::RemoveEmptyEntries)
                if ($rangeParts.Count -eq 2) {
                    $matches = Test-IpInRange -IpAddress $ip -StartIp $rangeParts[0].Trim() -EndIp $rangeParts[1].Trim()
                }
            }

            if ($matches) {
                Add-IndexedObject -Index $index -IpAddress $ip -Value ([pscustomobject]@{
                    Name = $name
                    Source = "Palo Alto"
                })
            }
        }
    }

    $index
}

function New-VlanMatrix {
    param(
        [Parameter(Mandatory = $true)]
        [string[]] $IpAddresses,

        [Parameter(Mandatory = $true)]
        $PingIndex,

        [Parameter(Mandatory = $true)]
        $VCenterIndex,

        [Parameter(Mandatory = $true)]
        $FortiGateIndex,

        [Parameter(Mandatory = $true)]
        $PaloAltoIndex,

        [Parameter(Mandatory = $true)]
        $IpmanIndex,

        [Parameter(Mandatory = $true)]
        $BackupIndex
    )

    $paloAltoHasError = Test-SourceHasError -Index $PaloAltoIndex
    $paloAltoError = Get-SourceErrorMessage -Index $PaloAltoIndex
    $fortiGateHasError = Test-SourceHasError -Index $FortiGateIndex
    $fortiGateError = Get-SourceErrorMessage -Index $FortiGateIndex
    $vcenterHasError = Test-SourceHasError -Index $VCenterIndex
    $vcenterError = Get-SourceErrorMessage -Index $VCenterIndex

    foreach ($ip in $IpAddresses) {
        $hasPing = [bool] $PingIndex[$ip]
        $vcenterMatches = @(if (-not $vcenterHasError) { Get-PrioritizedVCenterObjects -Index $VCenterIndex -IpAddress $ip })
        $vcenterObjects = @($vcenterMatches | ForEach-Object { $_.Name } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
        $fortiObjects = @(if (-not $fortiGateHasError) { Get-IndexedNames -Index $FortiGateIndex -IpAddress $ip })
        $fortiPreferredName = Select-PreferredAddressName -Names $fortiObjects -IpAddress $ip
        $fortiHasSpecificObject = -not [string]::IsNullOrWhiteSpace($fortiPreferredName)
        $paloObjects = @(if (-not $paloAltoHasError) { Get-IndexedNames -Index $PaloAltoIndex -IpAddress $ip })
        $paloPreferredName = Select-PreferredAddressName -Names $paloObjects -IpAddress $ip
        $paloHasSpecificObject = -not [string]::IsNullOrWhiteSpace($paloPreferredName)
        $backupCandidateNames = @($vcenterObjects + @($fortiPreferredName, $paloPreferredName) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        $hasBackup = Test-BackupExists -BackupIndex $BackupIndex -IpAddress $ip -CandidateNames $backupCandidateNames

        $vcenterSource = if ($vcenterHasError) { "PENDIENTE ERROR" } else { "N/A" }
        if (-not $vcenterHasError -and $vcenterMatches.Count -gt 0) {
            $vcenterSource = (@($vcenterMatches | ForEach-Object { $_.Source } | Select-Object -Unique) -join ", ")
        }

        $beforeVcenter = if ($vcenterHasError) { "PENDIENTE ERROR" } else { "-" }
        $afterVcenter = if ($vcenterHasError) { "PENDIENTE ERROR" } else { "-" }
        if (-not $vcenterHasError -and $vcenterObjects.Count -gt 0) {
            $beforeVcenter = $vcenterObjects -join " | "
            $afterVcenter = if ($hasPing) {
                ConvertTo-TentativeName -CurrentName $vcenterObjects[0] -IpAddress $ip -Prefix $NamePrefix
            }
            else {
                "ELIMINAR"
            }
        }
        elseif (-not $vcenterHasError -and $hasPing) {
            $beforeVcenter = "FISICO"
            $afterVcenter = "FISICO"
        }

        $beforeForti = if ($fortiGateHasError) {
            "PENDIENTE ERROR"
        }
        elseif ($fortiHasSpecificObject) {
            $fortiPreferredName
        }
        elseif ($fortiObjects.Count -gt 0) {
            "-"
        }
        else {
            "-"
        }

        $afterForti = if ($fortiGateHasError) {
            "PENDIENTE ERROR"
        }
        elseif ($fortiHasSpecificObject) {
            if ($hasPing) {
                ConvertTo-TentativeName -CurrentName $fortiPreferredName -IpAddress $ip -Prefix $NamePrefix
            }
            else {
                "ELIMINAR"
            }
        }
        elseif ($hasPing) {
            "NO EXISTE"
        }
        else {
            "-"
        }

        $beforePalo = if ($paloAltoHasError) {
            "PENDIENTE ERROR"
        }
        elseif ($paloHasSpecificObject) {
            $paloPreferredName
        }
        elseif ($paloObjects.Count -gt 0) {
            "-"
        }
        else {
            "-"
        }

        $afterPalo = if ($paloAltoHasError) {
            "PENDIENTE ERROR"
        }
        elseif ($paloHasSpecificObject) {
            if ($hasPing) {
                ConvertTo-TentativeName -CurrentName $paloPreferredName -IpAddress $ip -Prefix $NamePrefix
            }
            else {
                "ELIMINAR"
            }
        }
        elseif ($hasPing) {
            "NO EXISTE"
        }
        else {
            "-"
        }

        $ipmanCurrentName = "-"
        $ipmanExpectedName = "-"
        if ($IpmanIndex.ContainsKey($ip)) {
            $ipmanCurrentName = [string] $IpmanIndex[$ip]
            $ipmanExpectedName = ConvertTo-TentativeName -CurrentName $ipmanCurrentName -IpAddress $ip -Prefix $NamePrefix
        }
        elseif ($hasPing) {
            $ipmanCurrentName = "NO EXISTE"
            $ipmanExpectedName = if ($vcenterObjects.Count -gt 0) {
                ConvertTo-TentativeName -CurrentName $vcenterObjects[0] -IpAddress $ip -Prefix $NamePrefix
            }
            elseif ($fortiHasSpecificObject) {
                ConvertTo-TentativeName -CurrentName $fortiPreferredName -IpAddress $ip -Prefix $NamePrefix
            }
            elseif ($paloHasSpecificObject) {
                ConvertTo-TentativeName -CurrentName $paloPreferredName -IpAddress $ip -Prefix $NamePrefix
            }
            else {
                "$NamePrefix`_PENDIENTE_$ip"
            }
        }

        $veeamBackup = if ($BackupIndex.HasError) {
            "PENDIENTE ERROR"
        }
        elseif ($hasBackup) {
            "SI"
        }
        elseif ($hasPing -or $vcenterObjects.Count -gt 0) {
            "NO"
        }
        else {
            "-"
        }

        $comments = @()
        if ($hasPing -and $vcenterObjects.Count -gt 0) {
            $comments += "Revisar nombre en vCenter"
        }
        if ($hasPing -and $fortiHasSpecificObject) {
            $comments += "Revisar nombre en FortiGate"
        }
        elseif ($hasPing -and $fortiObjects.Count -gt 0 -and -not $fortiHasSpecificObject) {
            $comments += "FortiGate solo tiene objetos generales; crear objeto especifico si aplica"
        }
        if ($hasPing -and $paloHasSpecificObject) {
            $comments += "Revisar nombre en Palo Alto"
        }
        elseif ($hasPing -and $paloObjects.Count -gt 0 -and -not $paloHasSpecificObject) {
            $comments += "Palo Alto solo tiene objetos generales; crear objeto especifico si aplica"
        }
        if (-not $hasPing -and ($vcenterObjects.Count -gt 0 -or $fortiHasSpecificObject -or $paloHasSpecificObject)) {
            $comments += "Sin ping: revisar eliminacion de objetos"
        }
        if ($vcenterHasError) {
            $comments += "vCenter pendiente: $vcenterError"
        }
        if ($fortiGateHasError) {
            $comments += "FortiGate pendiente: $fortiGateError"
        }
        if ($paloAltoHasError) {
            $comments += "Palo Alto pendiente: $paloAltoError"
        }

        [pscustomobject]@{
            Estado = if ($hasPing) { "ACTIVADO" } else { "NO LISTADA" }
            IP = $ip
            "Antes VCENTER" = $beforeVcenter
            "Despues VCENTER" = $afterVcenter
            "Cual VCENTER" = $vcenterSource
            "VeeamBackup" = $veeamBackup
            "Antes FP" = $beforeForti
            "Despues FP" = $afterForti
            "Antes FDC" = $beforePalo
            "Despues FDC" = $afterPalo
            "IPMAN Actual" = $ipmanCurrentName
            "IPMAN Esperado" = $ipmanExpectedName
            Comentarios = $comments -join ". "
        }
    }
}

function Set-WorksheetCellColor {
    param(
        [Parameter(Mandatory = $true)]
        $Cell,

        [Parameter(Mandatory = $true)]
        [int] $Color
    )

    $Cell.Interior.Color = $Color
}

function Test-FileIsLocked {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return $false
    }

    $stream = $null
    try {
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        return $false
    }
    catch {
        return $true
    }
    finally {
        if ($null -ne $stream) {
            $stream.Close()
        }
    }
}

function Get-AvailableOutputPath {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Path
    )

    $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $directory = Split-Path -Path $fullPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }

    if (-not (Test-FileIsLocked -Path $fullPath)) {
        return $fullPath
    }

    $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($fullPath)
    $extension = [System.IO.Path]::GetExtension($fullPath)
    $fallbackPath = Join-Path -Path $directory -ChildPath "$baseName-$timestamp$extension"
    Write-Warning "No se puede escribir en '$fullPath'. Probablemente esta abierto en Excel. Se guardara como '$fallbackPath'."
    $fallbackPath
}

function Export-MatrixToExcel {
    param(
        [Parameter(Mandatory = $true)]
        [object[]] $Rows,

        [Parameter(Mandatory = $true)]
        [string] $Path
    )

    $outputPath = Get-AvailableOutputPath -Path $Path

    if ($CsvOnly) {
        $Rows | Export-Csv -Path $outputPath -NoTypeInformation -Encoding UTF8
        return $outputPath
    }

    $excel = $null
    $workbook = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Add()
        $sheet = $workbook.Worksheets.Item(1)
        $sheet.Name = "Matriz"

        $legend = @(
            [pscustomobject]@{ Label = "Correcto / sin accion"; Color = 13434828; Example = "ACTIVADO, FISICO, SI" },
            [pscustomobject]@{ Label = "Cambio pendiente"; Color = 65535; Example = "$NamePrefix`_Nombre_IP" },
            [pscustomobject]@{ Label = "Eliminar"; Color = 49407; Example = "ELIMINAR" },
            [pscustomobject]@{ Label = "Problema / crear o revisar"; Color = 8420607; Example = "NO EXISTE / NO" },
            [pscustomobject]@{ Label = "Pendiente por error"; Color = 10079487; Example = "PENDIENTE ERROR" },
            [pscustomobject]@{ Label = "No listada / sin datos"; Color = 12632256; Example = "NO LISTADA / -" }
        )

        $sheet.Cells.Item(1, 1).Value2 = "Codigo de colores"
        $sheet.Cells.Item(1, 1).Font.Bold = $true
        $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item(1, 3)).Merge() | Out-Null

        for ($legendIndex = 0; $legendIndex -lt $legend.Count; $legendIndex++) {
            $legendRow = $legendIndex + 2
            $sheet.Cells.Item($legendRow, 1).Value2 = ""
            $sheet.Cells.Item($legendRow, 1).Interior.Color = $legend[$legendIndex].Color
            $sheet.Cells.Item($legendRow, 2).Value2 = $legend[$legendIndex].Label
            $sheet.Cells.Item($legendRow, 2).Font.Bold = $true
            $sheet.Cells.Item($legendRow, 3).Value2 = $legend[$legendIndex].Example
        }

        $headerRow = $legend.Count + 3
        $firstDataRow = $headerRow + 1

        $headers = @(
            "Estado",
            "IP",
            "Antes VCENTER",
            "Despues VCENTER",
            "Cual VCENTER",
            "VeeamBackup",
            "Antes FP",
            "Despues FP",
            "Antes FDC",
            "Despues FDC",
            "IPMAN Actual",
            "IPMAN Esperado",
            "Comentarios"
        )

        for ($column = 1; $column -le $headers.Count; $column++) {
            $sheet.Cells.Item($headerRow, $column).Value2 = $headers[$column - 1]
            $sheet.Cells.Item($headerRow, $column).Font.Bold = $true
            $sheet.Cells.Item($headerRow, $column).Interior.Color = 13434828
        }

        for ($rowIndex = 0; $rowIndex -lt $Rows.Count; $rowIndex++) {
            $row = $Rows[$rowIndex]
            $excelRow = $rowIndex + $firstDataRow

            for ($column = 1; $column -le $headers.Count; $column++) {
                $header = $headers[$column - 1]
                $cell = $sheet.Cells.Item($excelRow, $column)
                $cell.Value2 = [string] $row.$header

                $value = [string] $row.$header
                if ($value -eq "ELIMINAR") {
                    Set-WorksheetCellColor -Cell $cell -Color 49407
                }
                elseif ($value -eq "NO EXISTE") {
                    Set-WorksheetCellColor -Cell $cell -Color 8420607
                }
                elseif ($value -like "$NamePrefix`_*") {
                    Set-WorksheetCellColor -Cell $cell -Color 65535
                }
                elseif ($value -eq "PENDIENTE ERROR") {
                    Set-WorksheetCellColor -Cell $cell -Color 10079487
                }
                elseif ($header -eq "VeeamBackup" -and $value -eq "SI") {
                    Set-WorksheetCellColor -Cell $cell -Color 13434828
                }
                elseif ($header -eq "VeeamBackup" -and $value -eq "NO") {
                    Set-WorksheetCellColor -Cell $cell -Color 8420607
                }
                elseif ($value -eq "FISICO" -or $row.Estado -eq "ACTIVADO") {
                    Set-WorksheetCellColor -Cell $cell -Color 13434828
                }
                elseif ($row.Estado -eq "NO LISTADA") {
                    Set-WorksheetCellColor -Cell $cell -Color 12632256
                }
            }
        }

        $usedRange = $sheet.UsedRange
        $usedRange.Borders.LineStyle = 1
        $usedRange.WrapText = $false
        $usedRange.Columns.AutoFit() | Out-Null
        $headerRange = $sheet.Range($sheet.Cells.Item($headerRow, 1), $sheet.Cells.Item($headerRow, $headers.Count))
        $headerRange.AutoFilter() | Out-Null
        $sheet.Activate() | Out-Null
        $sheet.Application.ActiveWindow.SplitRow = $headerRow
        $sheet.Application.ActiveWindow.SplitColumn = 2
        $sheet.Application.ActiveWindow.FreezePanes = $true

        $workbook.SaveAs($outputPath, 51)
        return $outputPath
    }
    finally {
        if ($null -ne $workbook) {
            $workbook.Close($false) | Out-Null
        }
        if ($null -ne $excel) {
            $excel.Quit() | Out-Null
            [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    }
}

function Export-UpdatedIpmanWorkbook {
    param(
        [Parameter(Mandatory = $true)]
        [string] $SourcePath,

        [Parameter(Mandatory = $true)]
        [string] $OutputPath,

        [Parameter(Mandatory = $true)]
        $MetadataIndex,

        [Parameter(Mandatory = $true)]
        [object[]] $Rows
    )

    if (-not (Test-Path -LiteralPath $SourcePath)) {
        Write-Warning "No se genero IPMAN actualizado porque no existe el archivo fuente: $SourcePath"
        return $null
    }

    if ($null -eq $MetadataIndex -or $MetadataIndex.Count -eq 0) {
        Write-Warning "No se genero IPMAN actualizado porque no se detectaron celdas editables en el IPMAN fuente."
        return $null
    }

    $output = Get-AvailableOutputPath -Path $OutputPath
    $excel = $null
    $workbook = $null
    $changes = 0

    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Open((Resolve-Path -LiteralPath $SourcePath).Path)
        $sheet = $workbook.Worksheets.Item(1)

        foreach ($row in $Rows) {
            $ip = [string] $row.IP
            if ([string]::IsNullOrWhiteSpace($ip) -or -not $MetadataIndex.ContainsKey($ip)) {
                continue
            }

            $currentName = [string] $row."IPMAN Actual"
            $expectedName = [string] $row."IPMAN Esperado"
            if ($currentName -in @("-", "NO EXISTE", "PENDIENTE ERROR")) {
                continue
            }

            $location = $MetadataIndex[$ip]
            $shouldClearIpman = ([string] $row."Despues FP" -eq "ELIMINAR") -or ([string] $row."Despues FDC" -eq "ELIMINAR")
            if ($shouldClearIpman) {
                $sheet.Cells.Item($location.Row, $location.Column).ClearContents() | Out-Null
                $changes++
                continue
            }

            if ([string]::IsNullOrWhiteSpace($expectedName) -or $expectedName -in @("-", "NO EXISTE", "PENDIENTE ERROR")) {
                continue
            }
            if ($currentName -eq $expectedName) {
                continue
            }

            $sheet.Cells.Item($location.Row, $location.Column).Value2 = $expectedName
            $changes++
        }

        $extension = [System.IO.Path]::GetExtension($output).ToLowerInvariant()
        $fileFormat = if ($extension -eq ".xls") { 56 } else { 51 }
        $workbook.SaveAs($output, $fileFormat)
    }
    finally {
        if ($null -ne $workbook) {
            $workbook.Close($false) | Out-Null
        }
        if ($null -ne $excel) {
            $excel.Quit() | Out-Null
            [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    }

    [pscustomobject]@{
        Path = $output
        Changes = $changes
    }
}

Enable-UntrustedCertificateMode

$ipAddresses = @(Get-Ipv4NetworkRange -NetworkCidr $Cidr)
Write-Host "IPs a procesar: $($ipAddresses.Count)"

if ([string]::IsNullOrWhiteSpace($PingCachePath)) {
    $PingCachePath = Get-DefaultPingCachePath -NetworkCidr $Cidr
}

Write-Host "Leyendo IPMAN/IPAM desde $IpmanPath"
$ipmanMetadataIndex = @{}
try {
    $ipmanIndex = if ($SkipIpman) { @{} } else { Import-IpmanWorkbook -Path $IpmanPath -MetadataIndex $ipmanMetadataIndex }
}
catch {
    if ($StopOnSourceError) {
        throw
    }
    Write-Warning "IPMAN/IPAM pendiente por error: $($_.Exception.Message)"
    $ipmanIndex = @{}
}

Write-Host "Ejecutando ping"
$pingIndex = Get-PingIndex -IpAddresses $ipAddresses -CachePath $PingCachePath -Refresh:$RefreshPing

Write-Host "Leyendo matriz de respaldos desde $BackupPath"
try {
    $backupIndex = if ($SkipBackup) { New-BackupIndex } else { Import-BackupWorkbook -Path $BackupPath }
    if ($backupIndex.HasError) {
        Write-Warning "Respaldos pendientes por error: $($backupIndex.Error)"
    }
}
catch {
    if ($StopOnSourceError) {
        throw
    }
    Write-Warning "Respaldos pendientes por error: $($_.Exception.Message)"
    $backupIndex = New-BackupIndex
    $backupIndex.HasError = $true
    $backupIndex.Error = $_.Exception.Message
}

Write-Host "Consultando vCenter"
try {
    $vcenterIndex = Get-VCenterVmIndex -IpAddresses $ipAddresses -ServerA $VCenterA -ServerB $VCenterB
}
catch {
    if ($StopOnSourceError) {
        throw
    }
    Write-Warning "vCenter pendiente por error: $($_.Exception.Message)"
    $vcenterIndex = New-SourceErrorIndex -Source "vCenter" -Message $_.Exception.Message
}

Write-Host "Consultando FortiGate"
try {
    $fortiGateIndex = Get-FortiGateAddressIndex -IpAddresses $ipAddresses -BaseUri $FortiGateBaseUri -Vdom $FortiGateVdom
}
catch {
    if ($StopOnSourceError) {
        throw
    }
    Write-Warning "FortiGate pendiente por error: $($_.Exception.Message)"
    $fortiGateIndex = New-SourceErrorIndex -Source "FortiGate" -Message $_.Exception.Message
}

Write-Host "Consultando Palo Alto"
try {
    $paloAltoIndex = Get-PaloAltoAddressIndex -IpAddresses $ipAddresses -BaseUri $PaloAltoBaseUri -Vsys $PaloAltoVsys
}
catch {
    if ($StopOnSourceError) {
        throw
    }
    Write-Warning "Palo Alto pendiente por error: $($_.Exception.Message)"
    $paloAltoIndex = New-SourceErrorIndex -Source "Palo Alto" -Message $_.Exception.Message
}

Write-Host "Generando matriz"
$rows = @(New-VlanMatrix -IpAddresses $ipAddresses -PingIndex $pingIndex -VCenterIndex $vcenterIndex -FortiGateIndex $fortiGateIndex -PaloAltoIndex $paloAltoIndex -IpmanIndex $ipmanIndex -BackupIndex $backupIndex)

$resolvedOutput = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$actualOutput = Export-MatrixToExcel -Rows $rows -Path $resolvedOutput

Write-Host "Reporte generado: $actualOutput"

if (-not $SkipIpman -and -not [string]::IsNullOrWhiteSpace($IpmanOutputPath)) {
    Write-Host "Generando IPMAN actualizado"
    try {
        $ipmanUpdate = Export-UpdatedIpmanWorkbook -SourcePath $IpmanPath -OutputPath $IpmanOutputPath -MetadataIndex $ipmanMetadataIndex -Rows $rows
        if ($null -ne $ipmanUpdate) {
            Write-Host "IPMAN actualizado generado: $($ipmanUpdate.Path) ($($ipmanUpdate.Changes) cambios)"
        }
    }
    catch {
        if ($StopOnSourceError) {
            throw
        }
        Write-Warning "No se pudo generar IPMAN actualizado: $($_.Exception.Message)"
    }
}
