# =====================================================================
# Compila el Centro de Procesos USPL como aplicación distribuible.
#
# Uso:   powershell -ExecutionPolicy Bypass -File build_exe.ps1
#
# Resultado: dist\Centro de Procesos USPL\
#   ├── Centro de Procesos USPL.exe   (la aplicación)
#   ├── _internal\                    (dependencias)
#   ├── scripts\                      (procesos + config + .env)
#   ├── docs\                         (manual de usuario)
#   ├── logs\  backups\               (se crean al usar la app)
#
# Para distribuir: comprima esa carpeta en un ZIP o cópiela completa.
# El usuario final solo necesita descomprimir y abrir el .exe
# (no requiere Python instalado).
# =====================================================================

$ErrorActionPreference = "Stop"
$Raiz = $PSScriptRoot
Set-Location $Raiz

Write-Host "1/5 Verificando dependencias..." -ForegroundColor Cyan
python -m pip install --quiet --disable-pip-version-check -r requirements.txt
if ($LASTEXITCODE -ne 0) { Write-Error "No se pudieron instalar las dependencias."; exit 1 }

Write-Host "2/5 Compilando con PyInstaller (esto puede tardar varios minutos)..." -ForegroundColor Cyan
python -m PyInstaller centro_procesos_uspl.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) { Write-Error "PyInstaller falló."; exit 1 }

$Dist = Join-Path $Raiz "dist\Centro de Procesos USPL"
if (-not (Test-Path $Dist)) { Write-Error "No se encontró la carpeta de salida $Dist"; exit 1 }

Write-Host "3/5 Copiando scripts de procesos y configuraciones..." -ForegroundColor Cyan
$CarpetaScripts = Join-Path $Dist "scripts"
$null = New-Item -ItemType Directory -Force -Path $CarpetaScripts

# Scripts legados (todos los .py de la raíz, sin la app nueva) + respaldo
Get-ChildItem $Raiz -Filter "*.py" -File |
    Where-Object { $_.Name -ne "run_app.py" } |
    Copy-Item -Destination $CarpetaScripts -Force
Copy-Item (Join-Path $Raiz "backup_db.ps1") -Destination $CarpetaScripts -Force

# Configuraciones Excel
Copy-Item (Join-Path $Raiz "config") -Destination (Join-Path $CarpetaScripts "config") -Recurse -Force

# Credenciales: el .env NO se genera automáticamente; se copia si existe.
if (Test-Path (Join-Path $Raiz ".env")) {
    Copy-Item (Join-Path $Raiz ".env") -Destination $CarpetaScripts -Force
    Write-Host "   ATENCION: se copió el .env con credenciales reales al paquete." -ForegroundColor Yellow
} else {
    Copy-Item (Join-Path $Raiz ".env.ejemplo") -Destination (Join-Path $CarpetaScripts ".env.ejemplo") -Force
    Write-Host "   No hay .env: el paquete lleva .env.ejemplo (complete y renombre a .env)." -ForegroundColor Yellow
}

Write-Host "4/5 Copiando documentación..." -ForegroundColor Cyan
Copy-Item (Join-Path $Raiz "docs") -Destination (Join-Path $Dist "docs") -Recurse -Force

Write-Host "5/5 Prueba rápida del ejecutable..." -ForegroundColor Cyan
$Exe = Join-Path $Dist "Centro de Procesos USPL.exe"
$Salida = & $Exe --run cargar_fedegan --help
if ($LASTEXITCODE -ne 0) {
    Write-Warning "La prueba del despachador devolvió código $LASTEXITCODE. Revise antes de distribuir."
} else {
    Write-Host "   Despachador OK." -ForegroundColor Green
}

Write-Host ""
Write-Host "Listo. Aplicación generada en:" -ForegroundColor Green
Write-Host "   $Dist"
Write-Host "Distribuya esa carpeta completa (o en ZIP). El acceso directo debe apuntar a:"
Write-Host "   Centro de Procesos USPL.exe"
