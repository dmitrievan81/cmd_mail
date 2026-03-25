# ================================================
# Deploy-MailCommandService.ps1
# Развёртывание сервиса обработки команд по email
# Исправленная версия с поддержкой SMTP-адреса отправителя
# и использованием нотации ${var} в строках
# ================================================

param(
    [string]$InstallPath = "C:\MailCommandService",
    [string]$UserEmail = "",
    [int]$PollIntervalMinutes = 5,
    [switch]$Force
)

# --- Определение пути к PowerShell ---
function Get-PowerShellPath {
    $ps7 = (Get-Command pwsh -ErrorAction SilentlyContinue).Source
    if ($ps7) { return $ps7 }
    $ps5 = (Get-Command powershell -ErrorAction SilentlyContinue).Source
    if ($ps5) { return $ps5 }
    throw "PowerShell не найден"
}

$PowerShellPath = Get-PowerShellPath
Write-Host "Используется PowerShell: ${PowerShellPath}" -ForegroundColor Cyan

# --- Проверка прав администратора ---
if (-not ([Security.Principal.WindowsPrincipal]::new([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host "Скрипт требует прав администратора. Запустите PowerShell от имени администратора." -ForegroundColor Red
    exit 1
}

# --- Проверка Outlook ---
function Test-OutlookInstalled {
    try {
        $outlook = New-Object -ComObject Outlook.Application -ErrorAction Stop
        $outlook.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
        return $true
    } catch {
        return $false
    }
}

if (-not (Test-OutlookInstalled)) {
    Write-Host "Microsoft Outlook не установлен или недоступен. Сервис не сможет работать." -ForegroundColor Red
    exit 1
}

# --- Создание директории ---
if (-not (Test-Path ${InstallPath})) {
    New-Item -Path ${InstallPath} -ItemType Directory -Force | Out-Null
    Write-Host "Создана директория: ${InstallPath}" -ForegroundColor Green
} else {
    if (-not $Force) {
        Write-Host "Директория ${InstallPath} уже существует. Используйте -Force для перезаписи." -ForegroundColor Yellow
        exit 1
    } else {
        Write-Host "Директория ${InstallPath} существует. Будет выполнена перезапись." -ForegroundColor Yellow
    }
}

# --- Запрос email ---
if (-not $UserEmail) {
    $UserEmail = Read-Host "Введите ваш корпоративный email (будет добавлен в CC)"
    if (-not $UserEmail) {
        Write-Host "Email не указан. Развертывание отменено." -ForegroundColor Red
        exit 1
    }
}

# --- Создание conf.txt ---
$confContent = @"
PollIntervalSeconds=$(${PollIntervalMinutes} * 60)
CommandTimeoutSeconds=120
ProcessedFolderName=Processed
LogFile=${InstallPath}\service.log
UserEmail=${UserEmail}
"@
$confPath = Join-Path ${InstallPath} "conf.txt"
$confContent | Out-File -FilePath ${confPath} -Encoding UTF8
Write-Host "Создан файл конфигурации: ${confPath}" -ForegroundColor Green

# --- Создание commands.json ---
$commandsJson = @'
{
    "GetSystemInfo": {
        "command": "Get-ComputerInfo | Format-List | Out-String"
    },
    "GetProcessList": {
        "command": "Get-Process | Select-Object -First 20 | Format-Table -AutoSize | Out-String"
    },
    "RestartSpooler": {
        "command": "Restart-Service Spooler -Force"
    }
}
'@
$commandsPath = Join-Path ${InstallPath} "commands.json"
$commandsJson | Out-File -FilePath ${commandsPath} -Encoding UTF8
Write-Host "Создан файл команд: ${commandsPath}" -ForegroundColor Green

# --- Создание permissions.json ---
$permissionsJson = @'
{
    "ivan.ivanov@company.ru": {
        "GetSystemInfo": {
            "limit": "once",
            "expires": "2026-12-31T23:59:59"
        },
        "GetProcessList": {
            "limit": "unlimited"
        }
    }
}
'@
$permissionsPath = Join-Path ${InstallPath} "permissions.json"
$permissionsJson | Out-File -FilePath ${permissionsPath} -Encoding UTF8
Write-Host "Создан файл разрешений: ${permissionsPath}" -ForegroundColor Green
Write-Host "ВНИМАНИЕ: Отредактируйте permissions.json, добавив реальных отправителей и настройки." -ForegroundColor Yellow

# --- Создание executed.json ---
$executedPath = Join-Path ${InstallPath} "executed.json"
"{}" | Out-File -FilePath ${executedPath} -Encoding UTF8
Write-Host "Создан файл учёта выполненных команд: ${executedPath}" -ForegroundColor Green

# --- Основной скрипт обработки (встроен) ---
$mainScriptContent = @'
# ================================================
# MailCommandProcessor_COM.ps1
# Обработчик команд, приходящих по email
# Исправленная версия с извлечением SMTP-адреса отправителя
# Формат темы запроса: [CMD] <имя команды>
# Формат темы ответа:   [CMD-report] <имя команды>
# ================================================

param([switch]$OneShot)

$scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
$confFile = Join-Path $scriptPath "conf.txt"
$commandsJsonFile = Join-Path $scriptPath "commands.json"
$permissionsJsonFile = Join-Path $scriptPath "permissions.json"
$executedFile = Join-Path $scriptPath "executed.json"

# --- Загрузка конфигурации ---
if (-not (Test-Path $confFile)) { Write-Error "conf.txt не найден"; exit 1 }
$config = @{}
Get-Content $confFile | Where-Object { $_ -match '^[^;=]+=[^;=]+' } | ForEach-Object {
    $key, $val = $_ -split '=', 2
    $config[$key.Trim()] = $val.Trim()
}

$pollInterval = [int]($config["PollIntervalSeconds"] ?? 60)
$commandTimeout = [int]($config["CommandTimeoutSeconds"] ?? 120)
$processedFolderName = $config["ProcessedFolderName"] ?? "Processed"
$logFile = $config["LogFile"] ?? (Join-Path $scriptPath "service.log")
$userEmail = $config["UserEmail"]

if (-not $userEmail) { Write-Error "UserEmail не задан в conf.txt"; exit 1 }

# --- Загрузка команд и прав ---
$commands = Get-Content $commandsJsonFile -Raw | ConvertFrom-Json
$permissions = Get-Content $permissionsJsonFile -Raw | ConvertFrom-Json

# --- Учёт выполненных команд ---
$executed = @{}
if (Test-Path $executedFile) {
    try { $executed = Get-Content $executedFile -Raw | ConvertFrom-Json } catch {}
}
if ($executed -isnot [System.Collections.Hashtable]) { $executed = @{} }

# Очистка устаревших записей
$now = Get-Date
$toRemove = @()
foreach ($sender in $executed.Keys) {
    foreach ($cmd in $executed[$sender].Keys) {
        $perm = $permissions.$sender
        if ($perm -and $perm.$cmd -and $perm.$cmd.expires) {
            try {
                $expiresDate = [datetime]::Parse($perm.$cmd.expires)
                if ($now -gt $expiresDate) { $toRemove += @{ Sender = $sender; Cmd = $cmd } }
            } catch {}
        }
    }
}
foreach ($item in $toRemove) {
    $executed[$item.Sender].Remove($item.Cmd)
    if ($executed[$item.Sender].Count -eq 0) { $executed.Remove($item.Sender) }
}
$executed | ConvertTo-Json -Depth 10 | Set-Content $executedFile -Encoding UTF8

# --- Функции ---
function Write-Log {
    param([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp : $Message" | Out-File -FilePath $logFile -Append -Encoding UTF8
}

function Execute-PSCommand {
    param([string]$Command, [int]$TimeoutSeconds)
    $job = Start-Job -ScriptBlock { & { Invoke-Expression $using:Command } 2>&1 | Out-String }
    $result = Wait-Job $job -Timeout $TimeoutSeconds
    if ($result -eq $null) {
        Stop-Job $job
        $output = Receive-Job $job
        Remove-Job $job -Force
        return "Ошибка: команда не завершилась за $TimeoutSeconds секунд.`n$output"
    } else {
        $output = Receive-Job $job
        Remove-Job $job -Force
        return $output
    }
}

function Send-Reply {
    param($OutlookApp, [string]$To, [string]$CommandName, [string]$Body)
    $reply = $OutlookApp.CreateItem(0)
    $reply.To = $To
    $reply.CC = $userEmail
    $reply.Subject = "[CMD-report] $CommandName"
    $reply.Body = $Body
    $reply.Send()
    Write-Log "Ответ отправлен на $To, CC: $userEmail, тема: [CMD-report] $CommandName"
}

function Get-SenderSmtpAddress {
    param($MailItem)
    try {
        # Способ 1: Sender.Address (часто SMTP)
        $sender = $MailItem.Sender
        if ($sender -and $sender.Address) {
            $addr = $sender.Address
            if ($addr -match '@') {
                return $addr
            }
        }
        # Способ 2: через ExchangeUser
        if ($sender -and $sender.AddressEntryUserType -eq 0) { # 0 = ExchangeUser
            $exchUser = $sender.GetExchangeUser()
            if ($exchUser -and $exchUser.PrimarySmtpAddress) {
                return $exchUser.PrimarySmtpAddress
            }
        }
        # Способ 3: через PropertyAccessor (PR_SENDER_SMTP_ADDRESS)
        $prop = "http://schemas.microsoft.com/mapi/proptag/0x5D0A001E"
        $smtp = $MailItem.PropertyAccessor.GetProperty($prop)
        if ($smtp -match '@') {
            return $smtp
        }
        # Способ 4: fallback на SenderEmailAddress (может быть DN)
        $fallback = $MailItem.SenderEmailAddress
        if ($fallback -match '@') {
            return $fallback
        }
        Write-Log "Не удалось извлечь SMTP-адрес, используем SenderEmailAddress: $fallback"
        return $fallback
    } catch {
        Write-Log "Ошибка при получении SMTP-адреса: $_"
        return $MailItem.SenderEmailAddress
    }
}

function Check-CommandPermission {
    param([string]$Sender, [string]$CommandName, [ref]$Limit, [ref]$ExpiresDate)
    $permForSender = $permissions.$Sender
    if (-not $permForSender) { return $false, "Отправитель '$Sender' не найден в списке разрешений." }
    $cmdPerm = $permForSender.$CommandName
    if (-not $cmdPerm) { return $false, "Команда '$CommandName' не разрешена для отправителя '$Sender'." }
    
    if ($cmdPerm.expires) {
        try {
            $expires = [datetime]::Parse($cmdPerm.expires)
            if ((Get-Date) -gt $expires) { return $false, "Разрешение истекло (срок до $($cmdPerm.expires))." }
            $ExpiresDate.Value = $expires
        } catch { return $false, "Неверный формат expires." }
    }
    
    $limitType = $cmdPerm.limit ?? "unlimited"
    $Limit.Value = $limitType
    
    if ($limitType -eq "once" -and $executed.ContainsKey($Sender) -and $executed[$Sender].ContainsKey($CommandName)) {
        return $false, "Команда уже выполнена (дата: $($executed[$Sender][$CommandName]))."
    }
    return $true, "OK"
}

function Save-ExecutedCommand {
    param([string]$Sender, [string]$CommandName)
    if (-not $executed.ContainsKey($Sender)) { $executed[$Sender] = @{} }
    $executed[$Sender][$CommandName] = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $executed | ConvertTo-Json -Depth 10 | Set-Content $executedFile -Encoding UTF8
    Write-Log "Запись о выполнении одноразовой команды '$CommandName' для $Sender сохранена."
}

# --- Основной цикл обработки ---
function Process-Mails {
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNamespace("MAPI")
        $inbox = $namespace.GetDefaultFolder(6)  # olFolderInbox
        $processedFolder = $inbox.Folders | Where-Object { $_.Name -eq $processedFolderName }
        if (-not $processedFolder) {
            $processedFolder = $inbox.Folders.Add($processedFolderName)
            Write-Log "Создана папка $processedFolderName"
        }
        
        $items = $inbox.Items
        $items | Where-Object { $_.UnRead -eq $true } | ForEach-Object {
            $mail = $_
            $subject = $mail.Subject
            
            # --- Получение SMTP-адреса отправителя ---
            $sender = Get-SenderSmtpAddress -MailItem $mail
            Write-Log "Обработка письма от отправителя: $sender, тема: '$subject'"
            
            # Проверка формата темы
            if ($subject -notmatch '^\[CMD\]\s+(\S+)') {
                Write-Log "Пропущено письмо от $sender: тема не соответствует формату [CMD] command"
                $mail.UnRead = $false
                $mail.Move($processedFolder) | Out-Null
                return
            }
            
            $commandName = $matches[1]
            Write-Log "Получена команда '$commandName' от $sender"
            
            # Проверка существования команды в commands.json
            if (-not ($commands.PSObject.Properties.Name -contains $commandName)) {
                $errorMsg = "Неизвестная команда '$commandName'"
                Write-Log $errorMsg
                $available = $commands.PSObject.Properties.Name -join ', '
                Send-Reply -OutlookApp $outlook -To $sender -CommandName $commandName -Body "Ошибка: $errorMsg`nДоступные команды: $available"
                $mail.UnRead = $false
                $mail.Move($processedFolder) | Out-Null
                return
            }
            
            # Проверка прав
            $limit = $null
            $expiresDate = $null
            $ok, $msg = Check-CommandPermission -Sender $sender -CommandName $commandName -Limit ([ref]$limit) -ExpiresDate ([ref]$expiresDate)
            if (-not $ok) {
                Write-Log $msg
                Send-Reply -OutlookApp $outlook -To $sender -CommandName $commandName -Body "Ошибка: $msg"
                $mail.UnRead = $false
                $mail.Move($processedFolder) | Out-Null
                return
            }
            
            # Выполнение команды
            $command = $commands.$commandName.command
            Write-Log "Выполнение команды '$commandName': $command"
            $output = Execute-PSCommand -Command $command -TimeoutSeconds $commandTimeout
            Write-Log "Команда завершена, вывод: $($output.Substring(0, [Math]::Min(200, $output.Length)))"
            
            Send-Reply -OutlookApp $outlook -To $sender -CommandName $commandName -Body $output
            
            if ($limit -eq "once") {
                Save-ExecutedCommand -Sender $sender -CommandName $commandName
            }
            
            $mail.UnRead = $false
            $mail.Move($processedFolder) | Out-Null
            Write-Log "Письмо перемещено в папку $processedFolderName"
        }
    } catch {
        Write-Log "Ошибка: $_"
    } finally {
        if ($outlook) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null; [System.GC]::Collect() }
    }
}

# --- Точка входа ---
Write-Log "Сервис запущен (COM+Outlook). Режим: $(if ($OneShot) {'однократный'} else {'циклический'})"
if ($OneShot) {
    Process-Mails
} else {
    while ($true) {
        Process-Mails
        Start-Sleep -Seconds $pollInterval
    }
}
'@

$mainScriptPath = Join-Path ${InstallPath} "MailCommandProcessor_COM.ps1"
$mainScriptContent | Out-File -FilePath ${mainScriptPath} -Encoding UTF8
Write-Host "Создан основной скрипт: ${mainScriptPath}" -ForegroundColor Green

# --- Настройка задачи в планировщике ---
$fullUserName = "$env:USERDOMAIN\$env:USERNAME"
$taskName = "MailCommandService"
$taskDescription = "Сервис обработки команд по email (проверка каждые ${PollIntervalMinutes} минут)"
$taskAction = New-ScheduledTaskAction -Execute ${PowerShellPath} -Argument "-ExecutionPolicy Bypass -File `"${mainScriptPath}`" -OneShot"
$taskTrigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes ${PollIntervalMinutes})
$taskSettings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew

Write-Host "Для работы с Outlook задача должна выполняться от имени пользователя с настроенным профилем Outlook." -ForegroundColor Yellow
$useCurrentUser = Read-Host "Использовать текущего пользователя (${fullUserName}) для запуска задачи? (Y/N, по умолчанию Y)"
if ($useCurrentUser -eq "N") {
    $taskPrincipal = New-ScheduledTaskPrincipal -UserId "NT AUTHORITY\SYSTEM" -LogonType ServiceAccount -RunLevel Highest
    Write-Host "Задача будет выполняться от SYSTEM (может не работать с Outlook)." -ForegroundColor Yellow
} else {
    try {
        $taskPrincipal = New-ScheduledTaskPrincipal -UserId ${fullUserName} -LogonType S4U -RunLevel Highest
        Write-Host "Задача будет выполняться от ${fullUserName} с использованием S4U (требуется вход в систему)." -ForegroundColor Green
    } catch {
        Write-Host "Не удалось создать задачу с S4U, пробуем Interactive..." -ForegroundColor Yellow
        $taskPrincipal = New-ScheduledTaskPrincipal -UserId ${fullUserName} -LogonType Interactive -RunLevel Highest
        Write-Host "Задача будет выполняться от ${fullUserName} в интерактивном режиме (требуется вход в систему)." -ForegroundColor Green
    }
}

try {
    $existingTask = Get-ScheduledTask -TaskName ${taskName} -ErrorAction SilentlyContinue
    if ($existingTask) {
        Unregister-ScheduledTask -TaskName ${taskName} -Confirm:$false
        Write-Host "Существующая задача '${taskName}' удалена." -ForegroundColor Yellow
    }
    Register-ScheduledTask -TaskName ${taskName} -Action ${taskAction} -Trigger ${taskTrigger} -Settings ${taskSettings} -Principal ${taskPrincipal} -Description ${taskDescription}
    Write-Host "Задача '${taskName}' создана. Периодичность: каждые ${PollIntervalMinutes} минут." -ForegroundColor Green
} catch {
    Write-Host "Не удалось создать задачу в планировщике: $_" -ForegroundColor Red
    Write-Host "Пожалуйста, создайте задачу вручную с помощью taskschd.msc:" -ForegroundColor Yellow
    Write-Host "  - Действие: ${PowerShellPath} -ExecutionPolicy Bypass -File `"${mainScriptPath}`" -OneShot"
    Write-Host "  - Триггер: с интервалом ${PollIntervalMinutes} минут"
    Write-Host "  - Пользователь: ${fullUserName} (с паролем или S4U)" -ForegroundColor Cyan
}

Write-Host "`nРазвертывание завершено." -ForegroundColor Green
Write-Host "Для начала работы:"
Write-Host "1. Отредактируйте файл ${permissionsPath}, добавив реальных отправителей и настройки."
Write-Host "2. При необходимости измените команды в ${commandsPath}."
Write-Host "3. Убедитесь, что Outlook настроен и профиль пользователя (${fullUserName}) имеет доступ к почтовому ящику ${UserEmail}."
Write-Host "4. Задача в планировщике будет выполняться автоматически. Логи пишутся в ${InstallPath}\service.log"
Write-Host "5. Для ручного запуска: ${PowerShellPath} -File `"${mainScriptPath}`" -OneShot" -ForegroundColor Cyan