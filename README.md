# Inventario VLAN: vCenter, FortiGate, Palo Alto, IPAM y respaldos

Genera una matriz Excel de revision para una VLAN. El script es de solo lectura:
consulta fuentes, cruza datos y produce recomendaciones; no borra ni modifica
objetos.

## Que hace

- Genera las IPs de una red CIDR.
- Hace ping una sola vez por VLAN y reutiliza cache local.
- Consulta vCenter A y vCenter B por API REST.
- Consulta address objects de FortiGate.
- Consulta address objects de Palo Alto.
- Lee un Excel IPAM/IPMAN.
- Lee un Excel de respaldos, por ejemplo `ServidoresRespaldos.xlsx`.
- Genera un Excel con leyenda de colores, filtros y paneles congelados.

## Columnas de salida

```text
Estado
IP
Antes VCENTER
Despues VCENTER
Cual VCENTER
VeeamBackup
Antes FP
Despues FP
Antes FDC
Despues FDC
IPMAN Actual
IPMAN Esperado
Comentarios
```

## Requisitos

- Windows PowerShell 5.1.
- Microsoft Excel instalado, porque el script usa COM para leer `.xls` legacy y
  generar el `.xlsx` final.
- Acceso de red desde tu equipo hacia vCenter, FortiGate y Palo Alto.
- Usuario/API token de solo lectura para FortiGate.
- API key o usuario de solo lectura para Palo Alto.
- VMware PowerCLI solo si usas `-VCenterMethod PowerCLI`; el modo por defecto usa REST.

Instalacion opcional para PowerCLI:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned -Force
Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force
Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
Install-Module VMware.PowerCLI -Scope CurrentUser -Force -AllowClobber
Set-PowerCLIConfiguration -Scope User -ParticipateInCEIP $false -Confirm:$false
Set-PowerCLIConfiguration -Scope User -InvalidCertificateAction Ignore -Confirm:$false
```

## Ejecucion

Ejemplo generico:

```powershell
.\Invoke-VlanInventory.ps1 `
  -Cidr "10.10.20.0/24" `
  -NamePrefix "DMZ" `
  -IpmanPath "C:\ruta\ipam.xlsx" `
  -BackupPath "C:\ruta\ServidoresRespaldos.xlsx" `
  -OutputPath ".\Reporte-VLAN.xlsx" `
  -VCenterA "vcenter-a.example.local" `
  -VCenterB "vcenter-b.example.local" `
  -FortiGateBaseUri "https://fortigate.example.local:8443" `
  -PaloAltoBaseUri "https://paloalto.example.local" `
  -AllowUntrustedCert
```

`-NamePrefix` controla el prefijo de los nombres sugeridos. Por ejemplo:

```text
APP_WebPortal_192.0.2.10
DMZ_WebPortal_192.0.2.10
```

## Cache de ping

Por defecto, el ping se guarda por VLAN en `.cache`, por ejemplo:

```text
.\.cache\ping-10.10.20.0_24.csv
```

Para forzar una medicion nueva:

```powershell
.\Invoke-VlanInventory.ps1 `
  -Cidr "10.10.20.0/24" `
  -RefreshPing
```

Tambien puedes indicar un archivo especifico:

```powershell
.\Invoke-VlanInventory.ps1 `
  -Cidr "10.10.20.0/24" `
  -PingCachePath ".\.cache\ping-mi-vlan.csv"
```

## Respaldos

`-BackupPath` debe apuntar a una matriz Excel `.xlsx` con columnas tipo:

```text
Nombre Servidor
IP Servidor
```

El script marca `VeeamBackup` como:

```text
SI
NO
PENDIENTE ERROR
-
```

## Errores parciales

Por defecto, si una fuente falla, el script genera el Excel de todas formas y marca
sus columnas como `PENDIENTE ERROR`. Para detenerse ante cualquier error:

```powershell
.\Invoke-VlanInventory.ps1 `
  -Cidr "10.10.20.0/24" `
  -StopOnSourceError
```

## Antivirus, proxy o inspeccion HTTPS

Si una consulta HTTPS devuelve algo como:

```text
HTTP 499 Request has been forbidden by antivirus
```

normalmente el bloqueo ocurre en el endpoint, antivirus local, proxy, EDR o
inspeccion TLS. Revisa `SOLUCION-ANTIVIRUS-CERTIFICADO.md`.

## Normalizacion de nombres

Cuando hay ping y existe un objeto con nombre viejo, el script propone:

```text
PREFIX_NombreLimpio_IP
```

Ejemplos:

```text
HSRV_WebPortal -> APP_WebPortal_192.0.2.10
PROD_App_Usuarios_B_192.0.2.71 -> APP_AppUsuariosB_192.0.2.71
```

La normalizacion quita prefijos legacy iniciales como `PROD`, `HSRV`, `HSG` o
`HSNG`, incluso si vienen encadenados; quita la IP vieja del final; elimina
guiones, guiones bajos y espacios internos del nombre base; y reconstruye el
resultado con el prefijo indicado por `-NamePrefix`.

En FortiGate y Palo Alto, si una IP coincide con objetos generales como `all`,
`VLAN_XXX` o `FABRIC_DEVICE` y tambien con un objeto especifico, las columnas
`Antes FP` y `Antes FDC` muestran solo el objeto relevante.

## Seguridad para publicar

- No guardes contrasenas, API keys ni tokens en el repositorio.
- Usa usuarios/API tokens de solo lectura.
- Rota cualquier token compartido accidentalmente.
- No subas archivos de entrada, reportes generados ni cache de ping.
