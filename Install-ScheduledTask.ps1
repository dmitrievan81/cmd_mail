<#
.SYNOPSIS
    Устанавливает задачу в планировщике Windows для периодического запуска скрипта обработки команд.

.DESCRIPTION
    Скрипт создаёт задачу с указанным именем, действием и триггером. Если задача уже существует,
    она будет удалена перед созданием новой.

.PARAMETER TaskName
    Имя задачи в планировщике. По умолчанию "MailCommandService".

.PARAMETER ScriptPath
    Полный путь к PowerShell скрипту, который будет выполняться. Обязательный параметр.

.PARAMETER IntervalMinutes
    Интервал повторения в минутах. По умолчанию 5.

.PARAMETER PowerShellPath
    Путь к исполняемому файлу PowerShell (pwsh.exe для PowerShell 7 или powershell.exe).
    Если не указан, автоматически определяется.

.PARAMETER UserId
    Учётная запись, от которой будет запускаться задача. Если не указан, используется текущий пользователь (домен\имя).

.PARAMETER LogonType
    Тип входа: "S4U", "Interactive", "ServiceAccount". По умолчанию "S4U" (если UserId указан).

.PARAMETER Description
    Описание задачи. По умолчанию "Сервис обработки команд по email".

.EXAMPLE
    .\Install-ScheduledTask.ps1 -ScriptPath "C:\MailService\MailCommandProcessor_COM.ps1" -IntervalMinutes 5

    Создаст задачу MailCommandService, запускающую скрипт каждые 5 минут от имени текущего пользователя.

.EXAMPLE
    .\Install-ScheduledTask.ps1 -ScriptPath "C:\MailService\MailCommandProcessor_COM.ps1" -IntervalMinutes 10 -UserId "DOMAIN\user" -LogonType Interactive

    Создаст задачу с указанным пользователем и интерактивным типом входа.
#>

param(
    [string]$TaskName = "MailCommandService",
    [Parameter(Mandatory = $true)]
    [string]$ScriptPath,
    [int]$IntervalMinutes = 5,
    [string]$PowerShellPath,
    [string]$UserId,
    [string]$LogonType = "S4U",
    [string]$Description = "Сервис обработки команд по email"
)

# Проверка прав администратора
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole] "Administrator")
if (-not $isAdmin) {
    Write-Host "Для установки задачи необходимы права администратора. Запустите PowerShell от имени администратора." -ForegroundColor Red
    exit 1
}

# Определение пути к PowerShell
if (-not $PowerShellPath) {
    $pwsh = (Get-Command pwsh -ErrorAction SilentlyContinue).Source
    if ($pwsh) {
        $PowerShellPath = $pwsh
        Write-Host "Найден PowerShell 7: $PowerShellPath" -ForegroundColor Cyan
    } else {
        $PowerShellPath = (Get-Command powershell -ErrorAction SilentlyContinue).Source
        if (-not $PowerShellPath) {
            Write-Host "PowerShell не найден. Установите PowerShell." -ForegroundColor Red
            exit 1
        }
        Write-Host "Используется Windows PowerShell: $PowerShellPath" -ForegroundColor Yellow
    }
} else {
    if (-not (Test-Path $PowerShellPath)) {
        Write-Host "Указанный путь к PowerShell не существует: $PowerShellPath" -ForegroundColor Red
        exit 1
    }
    Write-Host "Используется PowerShell: $PowerShellPath" -ForegroundColor Cyan
}

# Проверка существования скрипта
if (-not (Test-Path $ScriptPath)) {
    Write-Host "Файл скрипта не найден: $ScriptPath" -ForegroundColor Red
    exit 1
}

# Формирование имени пользователя, если не указан
if (-not $UserId) {
    $UserId = "$env:USERDOMAIN\$env:USERNAME"
    Write-Host "Используется текущий пользователь: $UserId" -ForegroundColor Cyan
}

# Определение типа входа
$logonTypeMap = @{
    "S4U"              = "S4U"
    "Interactive"      = "Interactive"
    "ServiceAccount"   = "ServiceAccount"
}
if (-not $logonTypeMap.ContainsKey($LogonType)) {
    Write-Host "Недопустимый тип входа. Допустимые: S4U, Interactive, ServiceAccount" -ForegroundColor Red
    exit 1
}
$selectedLogonType = $logonTypeMap[$LogonType]

# Создание действия
$action = New-ScheduledTaskAction -Execute $PowerShellPath -Argument "-ExecutionPolicy Bypass -File `"$ScriptPath`" -OneShot"

# Создание триггера (повторение каждые $IntervalMinutes минут, бесконечно)
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes $IntervalMinutes)

# Настройки задачи
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew

# Создание principal (учётная запись)
if ($selectedLogonType -eq "ServiceAccount") {
    $principal = New-ScheduledTaskPrincipal -UserId "NT AUTHORITY\SYSTEM" -LogonType ServiceAccount -RunLevel Highest
} else {
    $principal = New-ScheduledTaskPrincipal -UserId $UserId -LogonType $selectedLogonType -RunLevel Highest
}

# Удаление существующей задачи
$existingTask = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if ($existingTask) {
    Write-Host "Задача '$TaskName' уже существует. Удаление..." -ForegroundColor Yellow
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Задача удалена." -ForegroundColor Green
}

# Регистрация новой задачи
try {
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Description $Description
    Write-Host "Задача '$TaskName' успешно создана." -ForegroundColor Green
    Write-Host "  - Действие: $PowerShellPath -ExecutionPolicy Bypass -File `"$ScriptPath`" -OneShot" -ForegroundColor Gray
    Write-Host "  - Интервал: каждые $IntervalMinutes минут" -ForegroundColor Gray
    Write-Host "  - Пользователь: $UserId ($selectedLogonType)" -ForegroundColor Gray
} catch {
    Write-Host "Не удалось создать задачу: $_" -ForegroundColor Red
    exit 1
}
