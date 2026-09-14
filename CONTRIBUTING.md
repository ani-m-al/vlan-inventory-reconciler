# Contribuir

Gracias por mejorar VLAN Inventory Reconciler. Los cambios deben conservar dos principios: compatibilidad con Windows PowerShell 5.1 y operación de solo lectura sobre la infraestructura consultada.

## Flujo recomendado

1. Crea una rama desde `main`.
2. Mantén los cambios enfocados y explica el comportamiento que resuelven.
3. Valida la sintaxis antes de enviar un pull request.
4. Usa exclusivamente datos reservados para documentación, como `192.0.2.0/24` y dominios `example.local`.

## Validación de PowerShell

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

## Criterios para aceptar cambios

- No incluir credenciales, tokens, direcciones internas, inventarios ni reportes reales.
- No introducir operaciones de escritura sobre vCenter, FortiGate o Palo Alto sin una discusión de diseño previa.
- Mantener mensajes de error que distingan una ausencia real de una fuente que no pudo consultarse.
- Documentar parámetros nuevos y actualizar el ejemplo de ejecución cuando corresponda.
- Evitar dependencias nuevas si la biblioteca estándar de PowerShell ya resuelve el caso.

## Pull requests

Incluye una descripción breve del problema, la solución aplicada y la forma de validarla. Si el cambio modifica la matriz, adjunta un ejemplo anonimizado de las columnas afectadas, nunca un archivo de producción.
