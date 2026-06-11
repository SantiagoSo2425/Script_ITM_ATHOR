# README — Script local de prueba para copiar archivo desde una ruta tipo Athor

La documentacion formal y actualizada del proyecto esta en `README.md`. Este archivo queda como referencia del primer analisis y la version inicial de prueba.

Este documento define una primera prueba **local** para simular el flujo que se habló en la reunión: tomar un archivo desde una ruta de Windows parecida a una unidad de red tipo Athor, copiarlo a una carpeta destino y dejar la base lista para después automatizar el envío al servidor [file:10].

La meta de esta primera iteración es **probar en tu equipo** que el flujo funciona con rutas normales de Windows 11 antes de meterse con permisos, red institucional, firewall o proxy reverso [file:10].

## Objetivo

Construir un script de prueba para Windows 11 que:

- Lea un archivo desde una carpeta origen local que simule Athor [file:10].
- Lo copie a una carpeta destino local [file:10].
- Registre en consola qué hizo y si encontró o no el archivo.
- Sirva como base para luego ejecutarlo en segundo plano o programarlo.

## Alcance de esta versión

Esta versión **no** se conecta todavía al Athor real ni al servidor real. Eso es intencional, porque en la conversación se concluye que primero conviene hacer pruebas locales y documentar permisos antes de moverlo al equipo final [file:10].

Tampoco incluye interfaz gráfica. La reunión deja claro que la idea puede resolverse con un script automático y no necesita una aplicación completa para la primera fase [file:10].

## Idea general

En la reunión se propone algo conceptualmente simple: entrar por ruta, tomar un archivo y moverlo o copiarlo hacia otro destino [file:10]. Para una prueba local, la traducción práctica sería esta:

1. Crear una carpeta que simule el origen.
2. Poner allí un archivo de ejemplo.
3. Crear una carpeta de destino.
4. Ejecutar un script que copie el archivo más reciente o un archivo con nombre fijo.
5. Verificar que el archivo llegó bien.

## Opción recomendada para la prueba

Para Windows 11, la opción más natural para esta prueba es **PowerShell**, porque viene instalado, maneja bien rutas Windows y facilita luego la programación con el Programador de tareas. La reunión menciona “bash”, pero para el entorno real descrito —Windows 11 con restricciones y permisos— PowerShell suele ser el camino más directo [file:10].

Si más adelante quieres, también podrías hacerlo en Python, pero para una prueba rápida local PowerShell reduce dependencias.

## Configuración actual del proyecto

La configuración de trabajo ya quedó definida en `rutas.md`:

- Origen: `D:\Pruebas\Origen`
- Destino: `D:\Pruebas\Destino`
- Archivo a tomar: el `.xlsx` más reciente dentro de `D:\Pruebas\Origen`
- Archivo a ignorar: temporales de Excel como `~$*.xlsx`

El script construido para esta versión está en:

- `scripts/copiar-ultimo-athor.ps1`

Ese script toma el Excel más reciente, lo copia al destino y le agrega fecha y hora al nombre para evitar sobrescrituras.

La versión actual también reintenta la búsqueda si todavía no hay un `.xlsx` válido, algo útil cuando el proceso se ejecuta antes de que el operario termine de diligenciar el archivo.

## Estructura sugerida

El bloque siguiente fue el ejemplo inicial de la primera lectura del problema. La implementación actual ya está en `scripts/copiar-ultimo-athor.ps1` y usa las rutas definidas en `rutas.md`.

```text
C:\Pruebas\AthorMock\
├── origen\
│   └── FG48.xlsx
├── destino\
└── scripts\
    └── copiar-athor.ps1
```

- `origen`: simula la carpeta o unidad desde donde se tomaría el archivo.
- `destino`: recibe la copia local.
- `scripts`: guarda el script.

## Script inicial

Este ejemplo quedó como referencia del primer enfoque. El script vigente ya toma el archivo `.xlsx` más reciente dentro de `D:\Pruebas\Origen`.

Guarda esto como `copiar-athor.ps1`:

```powershell
$Origen = "C:\Pruebas\AthorMock\origen\FG48.xlsx"
$DestinoCarpeta = "C:\Pruebas\AthorMock\destino"
$LogPrefix = "[ATHOR-LOCAL]"

Write-Host "$LogPrefix Iniciando prueba local..."

if (-not (Test-Path $DestinoCarpeta)) {
    New-Item -ItemType Directory -Path $DestinoCarpeta -Force | Out-Null
    Write-Host "$LogPrefix Carpeta destino creada: $DestinoCarpeta"
}

if (Test-Path $Origen) {
    $NombreArchivo = Split-Path $Origen -Leaf
    $MarcaTiempo = Get-Date -Format "yyyyMMdd-HHmmss"
    $DestinoArchivo = Join-Path $DestinoCarpeta "$MarcaTiempo-$NombreArchivo"

    Copy-Item -Path $Origen -Destination $DestinoArchivo -Force
    Write-Host "$LogPrefix Archivo copiado correctamente a: $DestinoArchivo"
} else {
    Write-Host "$LogPrefix No se encontró el archivo origen: $Origen"
    exit 1
}

Write-Host "$LogPrefix Prueba finalizada."
```

## Qué hace este script

- Busca un archivo específico en una ruta fija.
- Crea la carpeta destino si no existe.
- Copia el archivo y le agrega una marca de tiempo.
- Muestra mensajes simples para validar el flujo.

Eso encaja con la necesidad inmediata: demostrar que el proceso de “tomar archivo por ruta y enviarlo a otro lugar” es viable desde la lógica básica [file:10].

## Cómo probarlo

La secuencia siguiente también corresponde al ejemplo inicial. Para la versión actual, basta con ubicar archivos `.xlsx` en `D:\Pruebas\Origen` y ejecutar `scripts/copiar-ultimo-athor.ps1`.

Si quieres ajustar el comportamiento para pruebas o tarea programada, el script acepta estos parámetros:

- `-RetryCount`
- `-RetryDelaySeconds`

1. Crea las carpetas:
   - `C:\Pruebas\AthorMock\origen`
   - `C:\Pruebas\AthorMock\destino`
   - `C:\Pruebas\AthorMock\scripts`

2. Copia un archivo de prueba dentro de `origen` con nombre `FG48.xlsx`.

3. Guarda el script como:
   - `C:\Pruebas\AthorMock\scripts\copiar-athor.ps1`

4. Abre PowerShell.

5. Ejecuta:

```powershell
Set-ExecutionPolicy -Scope Process Bypass
C:\Pruebas\AthorMock\scripts\copiar-athor.ps1
```

6. Verifica que el archivo aparezca en `destino`.

## Versión un poco más flexible

Si quieres probar con el archivo más reciente dentro de una carpeta, puedes usar esta variante:

```powershell
$OrigenCarpeta = "C:\Pruebas\AthorMock\origen"
$DestinoCarpeta = "C:\Pruebas\AthorMock\destino"
$Archivo = Get-ChildItem -Path $OrigenCarpeta -File |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1

if (-not $Archivo) {
    Write-Host "No se encontraron archivos en la carpeta origen."
    exit 1
}

if (-not (Test-Path $DestinoCarpeta)) {
    New-Item -ItemType Directory -Path $DestinoCarpeta -Force | Out-Null
}

$DestinoArchivo = Join-Path $DestinoCarpeta ((Get-Date -Format "yyyyMMdd-HHmmss") + "-" + $Archivo.Name)
Copy-Item -Path $Archivo.FullName -Destination $DestinoArchivo -Force
Write-Host "Archivo copiado: $DestinoArchivo"
```

Esta versión te sirve más si luego la carpeta origen va a recibir distintos archivos y quieres capturar el último disponible.

## Qué documentar mientras pruebas

En la reunión te piden explícitamente hacer pruebas en tu máquina con Windows 11 y documentar permisos para luego repetirlo en el computador final [file:10]. Por eso conviene ir anotando:

- Si PowerShell bloqueó la ejecución inicialmente [file:10].
- Si fue necesario usar `ExecutionPolicy Bypass`.
- Si el script pudo leer la ruta origen sin pedir permisos extra.
- Si el antivirus o Windows Defender lanzó alertas.
- Si el script funcionó al ejecutarlo manualmente varias veces.
- Si el archivo quedó duplicado correctamente con marca de tiempo.

## Siguiente evolución

Cuando esto funcione en local, el siguiente paso lógico sería uno de estos:

1. Cambiar la ruta local de origen por una ruta real de red o unidad mapeada.
2. Sustituir el destino local por un envío a servidor.
3. Registrar logs en archivo además de consola.
4. Programarlo con el Task Scheduler de Windows.
5. Ejecutarlo con un usuario que tenga los permisos correctos.

Eso coincide con lo que hablaron: primero validar el script en Windows 11 y luego preparar el escenario real con permisos, conectividad y exposición por subdominio o mecanismo equivalente [file:10].

## Posible siguiente paso técnico

Cuando pases de local a real, una arquitectura razonable sería:

- **Origen**: ruta de red o unidad accesible desde la máquina Windows.
- **Proceso local**: script PowerShell ejecutado por tarea programada.
- **Salida**: subida por HTTP/HTTPS a un endpoint del servidor, o copia hacia una ruta compartida segura.
- **Monitoreo**: log local y respuesta del servidor.

## Prompt para Opencode

Si quieres pedirle a Opencode que te genere una primera versión del script, puedes darle algo así:

```text
Necesito un script en PowerShell para Windows 11.
Objetivo: copiar un archivo Excel desde una ruta origen local hacia una carpeta destino local.
Requisitos:
- Validar si existe la carpeta destino y crearla si no existe.
- Validar si existe el archivo origen.
- Copiar el archivo con marca de tiempo en el nombre.
- Mostrar logs claros en consola.
- Manejar errores con try/catch.
- Dejar el script listo para luego adaptarlo a una ruta de red tipo unidad mapeada.
Genera también una breve explicación del código.
```

## Recomendación práctica

Empieza con el caso más simple: **un archivo fijo, una ruta fija, una copia local**. Si eso funciona bien tres o cuatro veces seguidas, ya puedes pasar a detección de archivo más reciente, logs en archivo y ejecución programada.

Ese enfoque encaja bien con la conversación: resolver primero la necesidad inmediata con algo trabajable y dejar la solución grande para después [file:10].
