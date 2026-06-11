[CmdletBinding()]
param(
    [string]$SourceFolder = "D:\Pruebas\Origen",
    [string]$DestinationFolder = "D:\Pruebas\Destino",
    [string]$LogFolder = "D:\Pruebas\Logs",
    [ValidateRange(1, 100)]
    [int]$RetryCount = 5,
    [ValidateRange(1, 3600)]
    [int]$RetryDelaySeconds = 15
)

$ErrorActionPreference = 'Stop'

function Write-Log {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet('INFO', 'WARN', 'ERROR')]
        [string]$Level = 'INFO'
    )

    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Write-Host $line

    if ($script:LogFile) {
        Add-Content -LiteralPath $script:LogFile -Value $line
    }
}

function Get-LatestExcelFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Folder
    )

    Get-ChildItem -LiteralPath $Folder -File -Filter '*.xlsx' |
        Where-Object { $_.Name -notlike '~$*' } |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
}

try {
    if (-not (Test-Path -LiteralPath $SourceFolder)) {
        throw "La carpeta origen no existe: $SourceFolder"
    }

    if (-not (Test-Path -LiteralPath $DestinationFolder)) {
        New-Item -ItemType Directory -Path $DestinationFolder -Force | Out-Null
    }

    if (-not (Test-Path -LiteralPath $LogFolder)) {
        New-Item -ItemType Directory -Path $LogFolder -Force | Out-Null
    }

    $script:LogFile = Join-Path -Path $LogFolder -ChildPath ("athor-copy-{0}.log" -f (Get-Date -Format 'yyyyMMdd'))

    Write-Log "Inicio de proceso. Origen: $SourceFolder | Destino: $DestinationFolder"

    $latestFile = $null

    for ($attempt = 1; $attempt -le $RetryCount; $attempt++) {
        $latestFile = Get-LatestExcelFile -Folder $SourceFolder

        if ($latestFile) {
            break
        }

        if ($attempt -lt $RetryCount) {
            Write-Log "No hay archivos .xlsx válidos en el intento $attempt de $RetryCount. Reintentando en $RetryDelaySeconds segundos..." 'WARN'
            Start-Sleep -Seconds $RetryDelaySeconds
        }
    }

    if (-not $latestFile) {
        Write-Log "No se encontraron archivos .xlsx válidos en: $SourceFolder tras $RetryCount intentos." 'ERROR'
        exit 1
    }

    Write-Log "Archivo más reciente detectado: $($latestFile.Name) | Modificado: $($latestFile.LastWriteTime)"

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $destinationName = '{0}-{1}' -f $timestamp, $latestFile.Name
    $destinationPath = Join-Path -Path $DestinationFolder -ChildPath $destinationName

    Copy-Item -LiteralPath $latestFile.FullName -Destination $destinationPath -Force

    Write-Log "Archivo copiado correctamente a: $destinationPath"
    exit 0
}
catch {
    Write-Log "Error: $($_.Exception.Message)" 'ERROR'
    exit 1
}
