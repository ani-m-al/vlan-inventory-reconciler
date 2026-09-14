<div align="center">

# VLAN Inventory Reconciler

**Reconciliación de inventario IP entre vCenter, firewalls, IPAM, conectividad y respaldos.**

[![PowerShell 5.1](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?logo=powershell&logoColor=white)](./Invoke-VlanInventory.ps1)
[![PowerShell validation](https://github.com/ani-m-al/vlan-inventory-reconciler/actions/workflows/validate-powershell.yml/badge.svg)](https://github.com/ani-m-al/vlan-inventory-reconciler/actions/workflows/validate-powershell.yml)
![Windows](https://img.shields.io/badge/platform-Windows-0078D6?logo=windows&logoColor=white)
![Read only](https://img.shields.io/badge/infrastructure-read--only-2ea44f)

</div>

`VLAN Inventory Reconciler` inspecciona una red IPv4, cruza la información disponible en varias plataformas y genera una matriz Excel lista para revisión operativa. El script consulta la infraestructura en modo de solo lectura: no crea, modifica ni elimina objetos remotos.

## Vista general

| Aspecto | Detalle |
|---|---|
| Fuentes | Ping, vCenter A/B, FortiGate, Palo Alto, IPAM/IPMAN y matriz de respaldos |
| Entrada principal | Red IPv4 en formato CIDR, por ejemplo `192.0.2.0/24` |
| Salidas | Matriz de reconciliación y copia de IPAM/IPMAN con propuestas de nombre |
| Plataforma | Windows PowerShell 5.1 o superior |
| Seguridad | Credenciales solicitadas de forma interactiva y consultas remotas de solo lectura |

## Qué resuelve

- Construye todas las direcciones de una VLAN a partir de su CIDR.
- Comprueba conectividad y reutiliza una caché de ping por VLAN.
- Localiza máquinas virtuales en uno o dos vCenter mediante REST o PowerCLI.
- Busca objetos de dirección que cubran cada IP en FortiGate y Palo Alto.
- Contrasta la ocupación con un libro IPAM/IPMAN y una matriz de respaldos.
- Propone nombres consistentes sin aplicar cambios sobre la infraestructura.
- Mantiene resultados parciales cuando una fuente falla y señala claramente el error.
- Genera un Excel con filtros, paneles congelados y una leyenda visual.

## Flujo de datos

```mermaid
flowchart LR
    CIDR["VLAN / CIDR"] --> CORE["Motor de reconciliación"]
    PING["Ping"] --> CORE
    VC["vCenter A / B"] --> CORE
    FG["FortiGate"] --> CORE
    PA["Palo Alto"] --> CORE
    IPAM["IPAM / IPMAN"] --> CORE
    BKP["Respaldos"] --> CORE
    CORE --> REPORT["Matriz Excel de revisión"]
    CORE --> UPDATE["Copia IPAM con propuestas"]
```

## Requisitos

- Windows PowerShell 5.1 o una versión posterior compatible.
- Microsoft Excel instalado. El script usa automatización COM para leer `.xls` heredados y generar el `.xlsx` final.
- Acceso de red a las fuentes que se quieran consultar.
- Credenciales de solo lectura para vCenter.
- API token de solo lectura o credenciales web para FortiGate.
- API key de solo lectura o credenciales para generar una clave temporal en Palo Alto.
- VMware PowerCLI solamente si se selecciona `-VCenterMethod PowerCLI`; el modo predeterminado usa REST.

### PowerCLI opcional

El modo predeterminado de vCenter usa REST. Para seleccionar `-VCenterMethod PowerCLI`, instala previamente el módulo:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned -Force
Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force
Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
Install-Module VMware.PowerCLI -Scope CurrentUser -Force -AllowClobber
Set-PowerCLIConfiguration -Scope User -ParticipateInCEIP $false -Confirm:$false
Set-PowerCLIConfiguration -Scope User -InvalidCertificateAction Ignore -Confirm:$false
```

## Inicio rápido

1. Clona el repositorio y entra en su directorio:

   ```powershell
   git clone https://github.com/ani-m-al/vlan-inventory-reconciler.git
   Set-Location .\vlan-inventory-reconciler
   ```

2. Ejecuta una consulta con valores propios:

   ```powershell
   New-Item -ItemType Directory -Path .\salidas -Force | Out-Null

   .\Invoke-VlanInventory.ps1 `
     -Cidr "192.0.2.0/24" `
     -NamePrefix "DMZ" `
     -IpmanPath "C:\datos\ipam.xlsx" `
     -BackupPath "C:\datos\ServidoresRespaldos.xlsx" `
     -OutputPath ".\salidas\Reporte-VLAN.xlsx" `
     -IpmanOutputPath ".\salidas\IPMAN-actualizado.xls" `
     -VCenterA "vcenter-a.example.local" `
     -VCenterB "vcenter-b.example.local" `
     -FortiGateBaseUri "https://fortigate.example.local:8443" `
     -PaloAltoBaseUri "https://paloalto.example.local" `
     -AllowUntrustedCert
   ```

3. Ingresa las credenciales cuando PowerShell las solicite. Los tokens y contraseñas no deben escribirse en el comando ni guardarse en el repositorio.

> [!IMPORTANT]
> Usa cuentas y tokens con el mínimo privilegio necesario. `-AllowUntrustedCert` debe reservarse para redes internas controladas; en producción es preferible instalar certificados válidos y acceder por FQDN.

## Parámetros principales

| Parámetro | Uso | Valor predeterminado |
|---|---|---|
| `-Cidr` | Red IPv4 que se va a reconciliar | `192.0.2.0/24` |
| `-NamePrefix` | Prefijo para los nombres sugeridos | `HOST` |
| `-IpmanPath` | Libro IPAM/IPMAN de entrada | `.\ipman.xlsx` |
| `-BackupPath` | Matriz de respaldos | `.\ServidoresRespaldos.xlsx` |
| `-OutputPath` | Reporte principal | `.\Reporte-VLAN.xlsx` |
| `-IpmanOutputPath` | Copia de IPAM/IPMAN con propuestas | `.\IPMAN-actualizado.xls` |
| `-VCenterA`, `-VCenterB` | Servidores vCenter | Vacío |
| `-VCenterMethod` | Metodo `Rest` o `PowerCLI` | `Rest` |
| `-FortiGateBaseUri` | URL base de FortiGate | Vacío |
| `-FortiGateVdom` | VDOM consultado | `root` |
| `-PaloAltoBaseUri` | URL base de Palo Alto | Vacío |
| `-PaloAltoVsys` | VSYS consultado | `vsys1` |
| `-RefreshPing` | Ignora la caché y repite la medición | Desactivado |
| `-StopOnSourceError` | Detiene la corrida si falla una fuente | Desactivado |
| `-CsvOnly` | Genera CSV en vez de automatizar Excel | Desactivado |

Cada fuente opcional dispone de un interruptor `-Skip...`, por ejemplo `-SkipVCenter`, `-SkipFortiGate`, `-SkipPaloAlto`, `-SkipPing`, `-SkipIpman` y `-SkipBackup`.

## Formatos de entrada

`-IpmanPath` acepta el libro IPAM/IPMAN usado como fuente de nombres y ocupación. El script conserva metadatos de las celdas editables para producir una copia actualizada sin alterar el archivo original.

`-BackupPath` debe apuntar a una matriz `.xlsx` con columnas equivalentes a:

```text
Nombre Servidor
IP Servidor
```

Los encabezados y datos reales pueden permanecer fuera del repositorio; `.gitignore` excluye libros Excel, CSV, cachés y reportes generados.

## Salidas

La matriz principal mantiene una fila por dirección IP e incluye estas áreas:

| Area | Columnas |
|---|---|
| Red | `Estado`, `IP` |
| vCenter | `Antes VCENTER`, `Despues VCENTER`, `Cual VCENTER` |
| Respaldos | `VeeamBackup` |
| FortiGate | `Antes FP`, `Despues FP` |
| Palo Alto | `Antes FDC`, `Despues FDC` |
| IPAM/IPMAN | `IPMAN Actual`, `IPMAN Esperado` |
| Revisión | `Comentarios` |

Ejemplo simplificado con datos reservados para documentación:

| Estado | IP | Antes VCENTER | Despues VCENTER | VeeamBackup | IPMAN Esperado |
|---|---|---|---|---|---|
| `ACTIVADO` | `192.0.2.10` | `PROD_WebPortal` | `DMZ_WebPortal_192.0.2.10` | `SI` | `DMZ_WebPortal_192.0.2.10` |
| `NO LISTADA` | `192.0.2.20` | `LEGACY_App` | `ELIMINAR` | `-` | `-` |
| `ACTIVADO` | `192.0.2.30` | `FISICO` | `FISICO` | `NO` | `DMZ_PENDIENTE_192.0.2.30` |

### Interpretación de estados

| Valor | Significado |
|---|---|
| `ACTIVADO` | La IP respondió al ping ejecutado o almacenado en caché. |
| `NO LISTADA` | La IP no respondió; no implica por sí sola que el activo deba eliminarse. |
| `NO EXISTE` | No se encontró un objeto esperado en esa fuente. |
| `ELIMINAR` | Existe un objeto, pero la IP no respondió; requiere validación humana. |
| `PENDIENTE ERROR` | La fuente no pudo consultarse y su resultado no debe interpretarse como ausencia. |
| `FISICO` | Hay conectividad, pero no se encontró una VM correspondiente en vCenter. |

Todas las propuestas son recomendaciones. La decisión final debe considerar mantenimiento, ICMP bloqueado, activos apagados y excepciones operativas.

### Copia IPAM/IPMAN

`-IpmanOutputPath` crea un segundo libro con el formato del archivo de entrada y reemplaza únicamente las celdas de nombre para las que existe una propuesta. No modifica filas cuyo valor actual sea `NO EXISTE`, `-` o `PENDIENTE ERROR`; esos casos requieren revisión manual. Cuando `Despues FP` o `Despues FDC` indica `ELIMINAR`, la copia deja vacía la celda del nombre para proponer que la IP sea liberada.

## Normalización de nombres

Cuando hay conectividad y existe un nombre anterior, el formato sugerido es:

```text
PREFIJO_NombreLimpio_IP
```

Por ejemplo:

```text
HSRV_WebPortal -> DMZ_WebPortal_192.0.2.10
PROD_App_Usuarios_B_192.0.2.71 -> DMZ_AppUsuariosB_192.0.2.71
```

La normalización elimina prefijos heredados iniciales como `PROD`, `HSRV`, `HSG` o `HSNG`, descarta la IP antigua al final del nombre y limpia separadores internos. En los firewalls, los objetos generales como `all`, `VLAN_XXX` o `FABRIC_DEVICE` se descartan cuando existe una coincidencia más específica.

## Caché de ping

La primera ejecución guarda el resultado en `.cache` y las siguientes corridas para la misma VLAN pueden reutilizarlo:

```text
.\.cache\ping-192.0.2.0_24.csv
```

Para actualizar la medición:

```powershell
.\Invoke-VlanInventory.ps1 -Cidr "192.0.2.0/24" -RefreshPing
```

También se puede indicar una ruta concreta con `-PingCachePath`.

## Operación ante errores

Por defecto, una fuente fallida no invalida todo el reporte. Sus columnas se marcan como `PENDIENTE ERROR` y las demás fuentes siguen procesándose. Para exigir una corrida completamente exitosa:

```powershell
.\Invoke-VlanInventory.ps1 -Cidr "192.0.2.0/24" -StopOnSourceError
```

Si una consulta HTTPS es bloqueada por antivirus, proxy, EDR o inspección TLS, consulta [Bloqueos por antivirus, proxy o certificado HTTPS](./SOLUCION-ANTIVIRUS-CERTIFICADO.md).

## Seguridad

- No guardes contraseñas, API keys, tokens, exportaciones reales ni reportes en Git.
- Usa identidades de solo lectura y limita sus `trusted hosts` cuando la plataforma lo permita.
- Rota inmediatamente cualquier secreto expuesto por consola, capturas, commits o mensajes.
- Revisa [SECURITY.md](./SECURITY.md) antes de publicar ejemplos o reportar una vulnerabilidad.

## Estructura del proyecto

```text
.
|-- .github/workflows/validate-powershell.yml
|-- Invoke-VlanInventory.ps1
|-- README.md
|-- CONTRIBUTING.md
|-- SECURITY.md
`-- SOLUCION-ANTIVIRUS-CERTIFICADO.md
```

## Validación local

La misma comprobación sintáctica que ejecuta GitHub Actions puede lanzarse con Windows PowerShell:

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

## Autor

Desarrollado por **Anibal Macas** como herramienta de apoyo para inventario, conciliación y limpieza controlada de infraestructura de red.
