# Automatizacion de copiado de Excel semanal

Este proyecto automatiza el copiado del archivo Excel mas reciente desde una carpeta de origen hacia una carpeta local de destino en Windows 11.

La solucion reemplaza el copiado manual semanal que hacia el operario y deja el proceso listo para ejecutarse con Task Scheduler.

## Objetivo

- Buscar el archivo `.xlsx` mas reciente dentro de una carpeta origen.
- Ignorar archivos temporales de Excel como `~$*.xlsx`.
- Copiar el archivo encontrado a una carpeta destino local.
- Renombrar la copia con fecha y hora para evitar sobrescrituras.
- Registrar la ejecucion en un log diario.
- Reintentar la busqueda si el archivo aun no esta listo.

## Tecnologias

- PowerShell
- Task Scheduler de Windows
- Logs en archivo `.log`

## Estructura de trabajo

```text
D:\Pruebas\
├── Origen
├── Destino
└── Logs
```

## Archivo principal

El script principal esta en:

```text
scripts/copiar-ultimo-athor.ps1
```

## Configuracion actual

El script usa estos valores por defecto:

```powershell
param(
    [string]$SourceFolder = "D:\Pruebas\Origen",
    [string]$DestinationFolder = "D:\Pruebas\Destino",
    [string]$LogFolder = "D:\Pruebas\Logs",
    [int]$RetryCount = 5,
    [int]$RetryDelaySeconds = 15
)
```

## Que cambia cada parametro

- `SourceFolder`: carpeta donde se busca el Excel mas reciente.
- `DestinationFolder`: carpeta donde se guarda la copia.
- `LogFolder`: carpeta donde se guardan los logs.
- `RetryCount`: cantidad de intentos antes de fallar si aun no hay un Excel valido.
- `RetryDelaySeconds`: segundos de espera entre intentos.

## Como funciona

1. Verifica que exista la carpeta origen.
2. Crea destino y logs si no existen.
3. Busca archivos `*.xlsx`.
4. Excluye temporales de Excel (`~$*.xlsx`).
5. Ordena por `LastWriteTime`.
6. Toma el archivo mas reciente.
7. Lo copia al destino con marca de tiempo en el nombre.
8. Registra todo en consola y en un log diario.
9. Si no encuentra un archivo valido, reintenta.

## Como adaptar las rutas

Si el origen, destino o logs cambian, puedes hacerlo de dos formas.

### Opcion 1: Cambiar los valores por defecto del script

Editar el bloque `param(...)` y reemplazar las rutas.

### Opcion 2: Pasar parametros al ejecutar

Ejemplo:

```powershell
D:\Program Files\Repos\Script_ITM_ATHOR\scripts\copiar-ultimo-athor.ps1 `
  -SourceFolder "D:\NuevaRuta\Origen" `
  -DestinationFolder "D:\NuevaRuta\Destino" `
  -LogFolder "D:\NuevaRuta\Logs"
```

## Como probarlo manualmente

### 1. Crear carpetas

```text
D:\Pruebas\Origen
D:\Pruebas\Destino
D:\Pruebas\Logs
```

### 2. Dejar archivos de prueba

En `D:\Pruebas\Origen` coloca:

- al menos un archivo `.xlsx`
- opcionalmente un archivo `.sql` para validar que se ignore
- si quieres, mas de un `.xlsx` para confirmar que toma el mas reciente

### 3. Ejecutar el script

```powershell
Set-ExecutionPolicy -Scope Process Bypass
D:\Program Files\Repos\Script_ITM_ATHOR\scripts\copiar-ultimo-athor.ps1
```

### 4. Verificar resultado

Comprueba que:

- el archivo aparezca en `D:\Pruebas\Destino`
- el nombre tenga fecha y hora al inicio
- el log quede en `D:\Pruebas\Logs`

## Logs

El script genera un log diario con este formato:

```text
D:\Pruebas\Logs\athor-copy-YYYYMMDD.log
```

### Mensajes esperados

- Inicio del proceso
- Archivo mas reciente detectado
- Archivo copiado correctamente
- Advertencias si aun no aparece un archivo valido
- Error si no se encuentra ningun `.xlsx` despues de los reintentos

## Configuracion en Task Scheduler

### Accion

- Programa: `powershell.exe`
- Argumentos:

```powershell
-NoProfile -ExecutionPolicy Bypass -File "D:\Program Files\Repos\Script_ITM_ATHOR\scripts\copiar-ultimo-athor.ps1"
```

### Recomendaciones

- Ejecutar la tarea con un usuario que tenga permisos sobre origen y destino.
- Programar la tarea despues de la hora en que el Excel ya esta diligenciado.
- Si es semanal, dejar un margen de seguridad de 30 a 60 minutos.
- Configurar la tarea para no iniciar una segunda instancia si ya esta corriendo.
- Usar `Run whether user is logged on or not` si el equipo lo permite.

## Configuracion recomendada de la tarea

- Name: `ATHOR_Copiar_Excel_Mas_Reciente`
- Trigger: semanal
- Hora: despues de que el operario termine el archivo
- Action: ejecutar `powershell.exe` con el script indicado arriba
- Settings: permitir ejecucion manual y reintento en caso de fallo

## Casos de prueba recomendados

- Carpeta con un solo `.xlsx`
- Carpeta con varios `.xlsx`
- Carpeta con `.xlsx` y `.sql`
- Carpeta vacia
- Archivo Excel abierto en ese momento
- Ejecucion manual
- Ejecucion desde Task Scheduler

## Comportamiento esperado

- Si hay un Excel valido, se copia correctamente.
- Si no hay Excel, el script reintenta.
- Si sigue sin haberlo, registra el error y sale con codigo distinto de cero.
- Si hay archivos temporales de Excel, se ignoran.

## Adaptacion a otro entorno

Para mover esta solucion a otro equipo o carpeta real, normalmente solo debes cambiar:

- la carpeta origen
- la carpeta destino
- la carpeta de logs
- el horario de la tarea programada

## Estado del proyecto

La solucion ya esta lista para pruebas locales y para correr semanalmente con Task Scheduler.
