<div align="center">

# VLAN Inventory Reconciler

**Cross-system inventory reconciliation for VLAN addresses across vCenter, firewalls, IPAM, connectivity checks, and backup records.**

[![PowerShell 5.1](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?logo=powershell&logoColor=white)](./Invoke-VlanInventory.ps1)
[![PowerShell validation](https://github.com/ani-m-al/vlan-inventory-reconciler/actions/workflows/validate-powershell.yml/badge.svg)](https://github.com/ani-m-al/vlan-inventory-reconciler/actions/workflows/validate-powershell.yml)
![Windows](https://img.shields.io/badge/platform-Windows-0078D6?logo=windows&logoColor=white)
![Read only](https://img.shields.io/badge/infrastructure-read--only-2ea44f)

</div>

`VLAN Inventory Reconciler` inspects an IPv4 network, correlates information from multiple infrastructure platforms, and produces an Excel matrix for operational review. All remote infrastructure queries are read-only: the script does not create, modify, rename, or delete remote objects.

## Overview

| Category | Details |
|---|---|
| Data sources | Ping, one or two vCenter instances, FortiGate, Palo Alto, IPAM/IPMAN, and backup inventory |
| Primary input | An IPv4 network in CIDR notation, such as `192.0.2.0/24` |
| Outputs | A reconciliation matrix and an updated copy of the IPAM/IPMAN workbook containing naming suggestions |
| Runtime | Windows PowerShell 5.1 or later |
| Security model | Interactive credentials and read-only remote queries |

## What It Does

- Expands a VLAN CIDR into its complete set of IPv4 addresses.
- Checks host connectivity and reuses a per-VLAN ping cache.
- Finds virtual machines in one or two vCenter instances through REST or PowerCLI.
- Identifies FortiGate and Palo Alto address objects that contain each IP.
- Correlates live infrastructure with an IPAM/IPMAN workbook and backup inventory.
- Suggests consistent object names without applying infrastructure changes.
- Preserves partial results when one source fails and clearly marks the affected data.
- Generates an Excel workbook with filters, frozen panes, and a color-coded legend.

## Data Flow

```mermaid
flowchart LR
    CIDR["VLAN / CIDR"] --> CORE["Reconciliation engine"]
    PING["Ping"] --> CORE
    VC["vCenter A / B"] --> CORE
    FG["FortiGate"] --> CORE
    PA["Palo Alto"] --> CORE
    IPAM["IPAM / IPMAN"] --> CORE
    BKP["Backup inventory"] --> CORE
    CORE --> REPORT["Excel review matrix"]
    CORE --> UPDATE["IPAM copy with suggestions"]
```

## Requirements

- Windows PowerShell 5.1 or a later compatible version.
- Microsoft Excel. The script uses COM automation to read legacy `.xls` files and generate the final `.xlsx` report.
- Network access to every enabled infrastructure source.
- Read-only credentials for vCenter.
- A read-only API token or web credentials for FortiGate.
- A read-only API key, or credentials used to generate an API key, for Palo Alto.
- VMware PowerCLI only when using `-VCenterMethod PowerCLI`; REST is the default mode.

### Optional PowerCLI Setup

The default vCenter integration uses REST. Install VMware PowerCLI before selecting `-VCenterMethod PowerCLI`:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned -Force
Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force
Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
Install-Module VMware.PowerCLI -Scope CurrentUser -Force -AllowClobber
Set-PowerCLIConfiguration -Scope User -ParticipateInCEIP $false -Confirm:$false
Set-PowerCLIConfiguration -Scope User -InvalidCertificateAction Ignore -Confirm:$false
```

## Quick Start

1. Clone the repository and enter its directory:

   ```powershell
   git clone https://github.com/ani-m-al/vlan-inventory-reconciler.git
   Set-Location .\vlan-inventory-reconciler
   ```

2. Run a reconciliation using your own infrastructure values:

   ```powershell
   New-Item -ItemType Directory -Path .\output -Force | Out-Null

   .\Invoke-VlanInventory.ps1 `
     -Cidr "192.0.2.0/24" `
     -NamePrefix "DMZ" `
     -IpmanPath "C:\data\ipam.xlsx" `
     -BackupPath "C:\data\ServerBackups.xlsx" `
     -OutputPath ".\output\VLAN-Report.xlsx" `
     -IpmanOutputPath ".\output\IPMAN-updated.xls" `
     -VCenterA "vcenter-a.example.local" `
     -VCenterB "vcenter-b.example.local" `
     -FortiGateBaseUri "https://fortigate.example.local:8443" `
     -PaloAltoBaseUri "https://paloalto.example.local" `
     -AllowUntrustedCert
   ```

3. Enter credentials when PowerShell prompts for them. Tokens and passwords should never be included in the command or stored in the repository.

> [!IMPORTANT]
> Use accounts and tokens with the minimum required privileges. Reserve `-AllowUntrustedCert` for controlled internal environments; valid certificates and FQDN-based access are preferable for production systems.

## Main Parameters

| Parameter | Purpose | Default |
|---|---|---|
| `-Cidr` | IPv4 network to reconcile | `192.0.2.0/24` |
| `-NamePrefix` | Prefix used in suggested names | `HOST` |
| `-IpmanPath` | Source IPAM/IPMAN workbook | `.\ipman.xlsx` |
| `-BackupPath` | Backup inventory workbook | `.\ServidoresRespaldos.xlsx` |
| `-OutputPath` | Main reconciliation report | `.\Reporte-VLAN.xlsx` |
| `-IpmanOutputPath` | IPAM/IPMAN copy containing suggestions | `.\IPMAN-actualizado.xls` |
| `-VCenterA`, `-VCenterB` | vCenter servers | Empty |
| `-VCenterMethod` | `Rest` or `PowerCLI` integration | `Rest` |
| `-FortiGateBaseUri` | FortiGate base URL | Empty |
| `-FortiGateVdom` | FortiGate VDOM to query | `root` |
| `-PaloAltoBaseUri` | Palo Alto base URL | Empty |
| `-PaloAltoVsys` | Palo Alto VSYS to query | `vsys1` |
| `-RefreshPing` | Ignores cached ping data and runs a new check | Disabled |
| `-StopOnSourceError` | Stops execution when any source fails | Disabled |
| `-CsvOnly` | Generates CSV instead of automating Excel | Disabled |

Optional sources can be disabled with `-SkipVCenter`, `-SkipFortiGate`, `-SkipPaloAlto`, `-SkipPing`, `-SkipIpman`, or `-SkipBackup`.

## Input Formats

`-IpmanPath` accepts the IPAM/IPMAN workbook used as the source of current names and address assignments. The script preserves metadata for editable cells so it can produce an updated copy without altering the original workbook.

`-BackupPath` must reference an `.xlsx` matrix containing columns equivalent to:

```text
Nombre Servidor
IP Servidor
```

These column names mean `Server Name` and `Server IP`. Production workbooks and generated data can remain outside the repository; `.gitignore` excludes Excel workbooks, CSV files, cached results, and generated reports.

## Outputs

The primary matrix contains one row per IP address and groups data into the following areas. Column names are shown exactly as generated by the script.

| Area | Generated columns |
|---|---|
| Network | `Estado`, `IP` |
| vCenter | `Antes VCENTER`, `Despues VCENTER`, `Cual VCENTER` |
| Backups | `VeeamBackup` |
| FortiGate | `Antes FP`, `Despues FP` |
| Palo Alto | `Antes FDC`, `Despues FDC` |
| IPAM/IPMAN | `IPMAN Actual`, `IPMAN Esperado` |
| Review notes | `Comentarios` |

Simplified example using documentation-only addresses:

| Estado | IP | Antes VCENTER | Despues VCENTER | VeeamBackup | IPMAN Esperado |
|---|---|---|---|---|---|
| `ACTIVADO` | `192.0.2.10` | `PROD_WebPortal` | `DMZ_WebPortal_192.0.2.10` | `SI` | `DMZ_WebPortal_192.0.2.10` |
| `NO LISTADA` | `192.0.2.20` | `LEGACY_App` | `ELIMINAR` | `-` | `-` |
| `ACTIVADO` | `192.0.2.30` | `FISICO` | `FISICO` | `NO` | `DMZ_PENDIENTE_192.0.2.30` |

### Status Reference

The output values remain in Spanish because they are the literal values produced by the current script.

| Value | Meaning |
|---|---|
| `ACTIVADO` | The IP responded to the current or cached ping check. |
| `NO LISTADA` | The IP did not respond; this alone is not sufficient evidence for deletion. |
| `NO EXISTE` | An expected object was not found in that source. |
| `ELIMINAR` | An object exists but the IP did not respond; human validation is required. |
| `PENDIENTE ERROR` | The source could not be queried and must not be interpreted as an absence. |
| `FISICO` | The IP is reachable, but no corresponding virtual machine was found in vCenter. |

All proposed actions are recommendations. Final decisions should account for maintenance windows, blocked ICMP traffic, powered-off systems, and documented operational exceptions.

### Updated IPAM/IPMAN Copy

`-IpmanOutputPath` creates a second workbook based on the input file and replaces only name cells for which a suggestion exists. Rows with a current value of `NO EXISTE`, `-`, or `PENDIENTE ERROR` are left unchanged because they require manual review. When `Despues FP` or `Despues FDC` is `ELIMINAR`, the copied workbook clears the name cell to suggest releasing the address.

## Name Normalization

When an address is reachable and an existing name is available, the suggested format is:

```text
PREFIX_CleanName_IP
```

For example:

```text
HSRV_WebPortal -> DMZ_WebPortal_192.0.2.10
PROD_App_Usuarios_B_192.0.2.71 -> DMZ_AppUsuariosB_192.0.2.71
```

Normalization removes leading legacy prefixes such as `PROD`, `HSRV`, `HSG`, or `HSNG`, strips an old trailing IP address, and removes internal separators from the base name. Generic firewall objects such as `all`, `VLAN_XXX`, or `FABRIC_DEVICE` are ignored when a more specific match is available.

## Ping Cache

The first run stores ping results under `.cache`. Later executions for the same VLAN can reuse them:

```text
.\.cache\ping-192.0.2.0_24.csv
```

Run a fresh connectivity check with:

```powershell
.\Invoke-VlanInventory.ps1 -Cidr "192.0.2.0/24" -RefreshPing
```

A custom cache file can also be selected with `-PingCachePath`.

## Partial Failure Handling

By default, one failed source does not invalidate the entire report. Its columns are marked as `PENDIENTE ERROR`, while the remaining sources continue processing. To require every enabled source to succeed:

```powershell
.\Invoke-VlanInventory.ps1 -Cidr "192.0.2.0/24" -StopOnSourceError
```

If HTTPS requests are blocked by antivirus software, a proxy, EDR, or TLS inspection, see [Antivirus, proxy, and HTTPS certificate troubleshooting](./SOLUCION-ANTIVIRUS-CERTIFICADO.md).

## Security

- Never commit passwords, API keys, tokens, production exports, or generated reports.
- Use read-only identities and restrict their trusted source hosts whenever the platform supports it.
- Rotate any secret exposed in a terminal, screenshot, commit, log, or message.
- Review [SECURITY.md](./SECURITY.md) before publishing examples or reporting a vulnerability.

## Project Structure

```text
.
|-- .github/workflows/validate-powershell.yml
|-- Invoke-VlanInventory.ps1
|-- README.md
|-- CONTRIBUTING.md
|-- SECURITY.md
`-- SOLUCION-ANTIVIRUS-CERTIFICADO.md
```

## Local Validation

Run the same syntax check used by GitHub Actions with Windows PowerShell:

```powershell
$tokens = $null
$parseErrors = $null
[void] [System.Management.Automation.Language.Parser]::ParseFile(
  (Resolve-Path .\Invoke-VlanInventory.ps1),
  [ref] $tokens,
  [ref] $parseErrors
)
if ($parseErrors.Count -gt 0) { $parseErrors; exit 1 }
```

## Author

Developed by **Anibal Macas** as an operational tool for infrastructure inventory, reconciliation, and controlled cleanup planning.
