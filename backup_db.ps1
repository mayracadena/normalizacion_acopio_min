$DbHost = "69.6.235.76"
$DbPort = "5432"
$DbName = "uspl"
$DbUser = "uspl_admin"
$DbPassword = "Leche2026*"

# Establecemos la variable de entorno para que pg_dump no pida la contraseña interactivamente
$env:PGPASSWORD = $DbPassword

$BackupBaseDir = "D:\GOOGLE DRIVE\Backups_BD"
$SemanalesDir = Join-Path $BackupBaseDir "Semanales"
$MensualesDir = Join-Path $BackupBaseDir "Mensuales"
$AnualesDir = Join-Path $BackupBaseDir "Anuales"

# Crear carpetas si no existen
$null = New-Item -ItemType Directory -Force -Path $SemanalesDir
$null = New-Item -ItemType Directory -Force -Path $MensualesDir
$null = New-Item -ItemType Directory -Force -Path $AnualesDir

# Formatos de fecha para los nombres de archivo y validaciones
$DateStr = Get-Date -Format "yyyyMMdd_HHmmss"
$CurrentMonthStr = Get-Date -Format "yyyyMM"
$CurrentYearStr = Get-Date -Format "yyyy"

$BackupFilename = "${DbName}_${DateStr}.backup"
$SemanalesPath = Join-Path $SemanalesDir $BackupFilename

Write-Host "Iniciando backup de la base de datos $DbName..."

# Ejecutamos pg_dump. 
# Nota: pg_dump debe estar en el PATH de Windows o deberás poner la ruta completa a pg_dump.exe
# -F c indica formato custom (comprimido), ideal para luego usar pg_restore
pg_dump -h $DbHost -p $DbPort -U $DbUser -d $DbName -F c -f $SemanalesPath

if ($LASTEXITCODE -ne 0) {
    Write-Error "Error al ejecutar pg_dump. Revisa la conexión, credenciales y que pg_dump esté instalado."
    $env:PGPASSWORD = $null
    exit 1
}

Write-Host "Backup semanal creado exitosamente en: $SemanalesPath"

# ==========================================
# GESTIÓN DE BACKUPS MENSUALES
# ==========================================
# Verificamos si ya existe un backup este mes
$MensualesThisMonth = Get-ChildItem -Path $MensualesDir -Filter "${DbName}_${CurrentMonthStr}*"
if ($MensualesThisMonth.Count -eq 0) {
    $MensualPath = Join-Path $MensualesDir "${DbName}_${DateStr}.backup"
    Copy-Item -Path $SemanalesPath -Destination $MensualPath
    Write-Host "Backup mensual guardado en: $MensualPath"
}

# ==========================================
# GESTIÓN DE BACKUPS ANUALES
# ==========================================
# Verificamos si ya existe un backup este año
$AnualesThisYear = Get-ChildItem -Path $AnualesDir -Filter "${DbName}_${CurrentYearStr}*"
if ($AnualesThisYear.Count -eq 0) {
    $AnualPath = Join-Path $AnualesDir "${DbName}_${DateStr}.backup"
    Copy-Item -Path $SemanalesPath -Destination $AnualPath
    Write-Host "Backup anual guardado en: $AnualPath"
}

# ==========================================
# LIMPIEZA DE BACKUPS ANTIGUOS (RETENCIÓN)
# ==========================================

# Limpiar semanales (Mantener solo los últimos 12)
$SemanalesFiles = Get-ChildItem -Path $SemanalesDir -Filter "*.backup" | Sort-Object CreationTime -Descending
if ($SemanalesFiles.Count -gt 12) {
    $FilesToDelete = $SemanalesFiles | Select-Object -Skip 12
    foreach ($File in $FilesToDelete) {
        Remove-Item -Path $File.FullName -Force
        Write-Host "Eliminado backup semanal antiguo: $($File.Name)"
    }
}

# Limpiar mensuales (Mantener solo los últimos 12)
$MensualesFiles = Get-ChildItem -Path $MensualesDir -Filter "*.backup" | Sort-Object CreationTime -Descending
if ($MensualesFiles.Count -gt 12) {
    $FilesToDelete = $MensualesFiles | Select-Object -Skip 12
    foreach ($File in $FilesToDelete) {
        Remove-Item -Path $File.FullName -Force
        Write-Host "Eliminado backup mensual antiguo: $($File.Name)"
    }
}

# Limpiamos la contraseña por seguridad
$env:PGPASSWORD = $null

Write-Host "Proceso de backups y retención finalizado correctamente."
