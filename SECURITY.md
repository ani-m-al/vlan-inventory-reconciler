# Seguridad

## Alcance

La rama `main` contiene la versión mantenida del proyecto. El script consulta sistemas de infraestructura y maneja credenciales durante la ejecución, por lo que los hallazgos relacionados con autenticación, exposición de secretos o modificaciones remotas no previstas deben tratarse como sensibles.

## Reportar una vulnerabilidad

No publiques tokens, contraseñas, direcciones internas, inventarios ni capturas sensibles en un issue público. Contacta al mantenedor de forma privada mediante su perfil de GitHub y comparte solamente la información mínima necesaria para reproducir el problema.

Incluye, cuando sea posible:

- Versión de Windows y PowerShell.
- Fuente afectada: vCenter, FortiGate, Palo Alto, IPAM/IPMAN o respaldos.
- Descripción del impacto y pasos de reproducción anonimizados.
- Evidencia sin secretos ni datos de infraestructura reales.

## Uso seguro

- Crea cuentas o tokens exclusivos de solo lectura.
- Limita las direcciones de origen autorizadas mediante `trusted hosts` o controles equivalentes.
- No pases secretos como argumentos de línea de comandos ni los almacenes junto al proyecto.
- Prefiere certificados válidos y FQDN sobre `-AllowUntrustedCert`.
- Rota cualquier credencial que haya sido incluida en un commit, mensaje, captura o registro.

El proyecto genera recomendaciones, no autorizaciones de cambio. Verifica cada propuesta antes de aplicarla manualmente en producción.
