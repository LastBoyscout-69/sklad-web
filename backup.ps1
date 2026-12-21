
# ============================================================
# Автоматическое резервное копирование базы данных Склад
# ============================================================

$ErrorActionPreference = "Stop"

# Папка проекта.
$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# Папка для резервных копий.
$BackupDir = Join-Path $ProjectDir "backups"

# Создаём папку, если её ещё нет.
New-Item -ItemType Directory -Force -Path $BackupDir | Out-Null

# Имя файла с текущей датой и временем.
$BackupName = "sklad_$(Get-Date -Format 'yyyy-MM-dd_HH-mm-ss').dump"

# Временный путь внутри контейнера PostgreSQL.
$ContainerPath = "/tmp/$BackupName"

# Полный путь на компьютере.
$LocalPath = Join-Path $BackupDir $BackupName

try {
    Write-Host "Создание резервной копии базы данных..."

    # Создаём дамп PostgreSQL.
    docker exec sklad_postgres pg_dump `
        -U sklad_user `
        -d sklad `
        -Fc `
        -f $ContainerPath

    if ($LASTEXITCODE -ne 0) {
        throw "Ошибка создания резервной копии PostgreSQL."
    }

    # Копируем файл из Docker на компьютер.
    docker cp "sklad_postgres:$ContainerPath" $LocalPath

    if ($LASTEXITCODE -ne 0) {
        throw "Ошибка копирования резервной копии."
    }

    if (-not (Test-Path $LocalPath)) {
        throw "Файл резервной копии не найден."
    }

    if ((Get-Item $LocalPath).Length -eq 0) {
        throw "Файл резервной копии пустой."
    }

    Write-Host "Резервная копия успешно создана:"
    Write-Host $LocalPath

    # Удаляем копии старше 30 дней.
    $LimitDate = (Get-Date).AddDays(-30)

    Get-ChildItem -Path $BackupDir -Filter "sklad_*.dump" |
        Where-Object { $_.LastWriteTime -lt $LimitDate } |
        Remove-Item -Force

    Write-Host "Очистка старых копий завершена."
}
catch {
    Write-Host "ОШИБКА: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
finally {
    # Удаляем временный файл внутри контейнера.
    docker exec sklad_postgres rm -f $ContainerPath 2>$null
}

