# Bloqueos por antivirus, proxy o certificado HTTPS

## Sintoma

La consulta a una consola o API HTTPS falla con una respuesta parecida a:

```text
HTTP 499 Request has been forbidden by antivirus
```

o el navegador muestra una advertencia de certificado no confiable.

## Diagnostico rapido

Prueba la URL base del equipo:

```powershell
curl.exe -k -I https://firewall.example.local/
```

Si devuelve `499`, `forbidden by antivirus`, `blocked`, `certificate`, o una
pantalla del antivirus/EDR/proxy, el problema ocurre antes de llegar a la API.

## Solucion rapida

En la herramienta que inspecciona HTTPS, agrega la direccion o FQDN del equipo de
administracion a la lista de exclusiones o direcciones confiables para conexiones
cifradas.

Ejemplos de nombres habituales segun el producto:

```text
Trusted addresses
Encrypted connection scan exclusions
HTTPS inspection exclusions
SSL/TLS inspection bypass
Do not scan encrypted connections for this host
```

Despues de agregar la exclusion, prueba otra vez:

```powershell
curl.exe -k -I https://firewall.example.local/
```

Una respuesta `200`, `302` o `401` ya indica que el bloqueo de inspeccion fue
superado. `302` hacia una pagina de login es normal.

## Solucion recomendada

Instalar un certificado valido en la interfaz de administracion del equipo:

1. Emitido por una CA confiable para los equipos administradores.
2. Con `Subject Alternative Name` que incluya el FQDN usado para administrar.
3. Usar el FQDN en el script, no la IP.

Ejemplo:

```powershell
.\Invoke-VlanInventory.ps1 `
  -PaloAltoBaseUri "https://paloalto.example.local" `
  -AllowUntrustedCert
```

Si la organizacion permite certificados con IP en SAN, tambien puede incluirse la
IP de administracion, pero normalmente es mejor operar por FQDN.
