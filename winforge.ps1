#Requires -Version 5.1
<#
  WinForge — winforge.ps1
  Ставит программы из apps.json (лежит РЯДОМ со скриптом).
  Запись — одно из двух:
    { "name": "...", "id":  "Winget.Id" }              -> ставится через winget
    { "name": "...", "url": "https://.../setup.msi" }  -> скачивается и ставится
  Доп. поля: source, scope, args (winget); args, file (url).

  Параметры запуска:
    -All       поставить всё без выбора (для автозапуска/CI)
    -Console   принудительно консольный выбор (стрелки/пробел) вместо окна мышью

  Среда: PowerShell 5.1 + Windows 11. Файл должен быть в UTF-8 with BOM.
#>
param(
    [switch]$All,
    [switch]$Console
)

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

# --- Повышение прав до администратора (с пробросом параметров) ---
$identity  = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = New-Object Security.Principal.WindowsPrincipal($identity)
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host "Нужны права администратора. Перезапускаюсь с UAC..." -ForegroundColor Yellow
    $fwd = @()
    if ($All)     { $fwd += '-All' }
    if ($Console) { $fwd += '-Console' }
    $argLine = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" " + ($fwd -join ' ')
    try {
        Start-Process -FilePath 'powershell.exe' -ArgumentList $argLine -Verb RunAs
    } catch {
        Write-Host "Запуск от администратора отменён. Выход." -ForegroundColor Red
    }
    return
}

# --- Ищем apps.json рядом со скриптом ---
$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$jsonPath  = Join-Path $scriptDir 'apps.json'
if (-not (Test-Path -LiteralPath $jsonPath)) {
    Write-Host "Не найден файл: $jsonPath" -ForegroundColor Red
    Read-Host "Enter для выхода"; return
}

# --- Читаем список ---
try {
    $data = Get-Content -LiteralPath $jsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
} catch {
    Write-Host "Не удалось разобрать JSON: $($_.Exception.Message)" -ForegroundColor Red
    Read-Host "Enter для выхода"; return
}
$apps = @($data.apps)
if ($apps.Count -eq 0) {
    Write-Host "Список 'apps' в apps.json пуст." -ForegroundColor Yellow
    Read-Host "Enter для выхода"; return
}

# ====================== ВЫБОР ПРИЛОЖЕНИЙ ======================

function Select-AppsForm {
    param($apps)
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()   # нужно, чтобы группы ListView отрисовались

    $AS       = [System.Windows.Forms.AnchorStyles]
    $margin   = 12
    $cats     = @($apps | ForEach-Object { if ($_.category) { [string]$_.category } else { 'Прочее' } } | Select-Object -Unique)
    $listH    = [Math]::Min(($apps.Count * 18 + $cats.Count * 24 + 10), 540)
    $listH    = [Math]::Max($listH, 160)
    $btnAreaH = 84
    $clientW  = 460
    $clientH  = $margin + $listH + $btnAreaH

    $form = New-Object System.Windows.Forms.Form
    $form.Text            = "WinForge — выбор приложений"
    $form.StartPosition   = 'CenterScreen'
    $form.FormBorderStyle = 'Sizable'
    $form.MaximizeBox     = $true
    $form.MinimizeBox     = $false
    $form.Topmost         = $true
    $form.ClientSize      = New-Object System.Drawing.Size($clientW, $clientH)
    $form.MinimumSize     = New-Object System.Drawing.Size(400, 340)

    # список с группами по категориям; галочки, скролл и ресайз
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Location      = New-Object System.Drawing.Point($margin, $margin)
    $lv.Size          = New-Object System.Drawing.Size(($clientW - 2 * $margin), $listH)
    $lv.Anchor        = $AS::Top -bor $AS::Bottom -bor $AS::Left -bor $AS::Right
    $lv.View          = 'Details'
    $lv.CheckBoxes    = $true     # клик по галочке = вкл/выкл
    $lv.FullRowSelect = $true
    $lv.MultiSelect   = $false
    $lv.HeaderStyle   = 'None'
    [void]$lv.Columns.Add("Приложение", ($clientW - 2 * $margin - 24))

    $groups = @{}
    foreach ($c in $cats) {
        $g = New-Object System.Windows.Forms.ListViewGroup($c, $c)
        $groups[$c] = $g
        [void]$lv.Groups.Add($g)
    }
    $lv.ShowGroups = $true

    for ($i = 0; $i -lt $apps.Count; $i++) {
        $a     = $apps[$i]
        $label = if ($a.name) { [string]$a.name } else { [string]$a.id }
        $via   = if ($a.id) { 'winget' } else { 'url' }
        $cat   = if ($a.category) { [string]$a.category } else { 'Прочее' }
        $it = New-Object System.Windows.Forms.ListViewItem(("{0}  ({1})" -f $label, $via))
        $it.Checked = $true     # отмечено по умолчанию
        $it.Tag     = $i
        $it.Group   = $groups[$cat]
        [void]$lv.Items.Add($it)
    }

    $rowTopY = $margin + $listH + 6      # ряд «Выбрать все / Снять все»
    $rowBotY = $rowTopY + 36             # ряд «Установить / Отмена»

    $btnAll = New-Object System.Windows.Forms.Button
    $btnAll.Text     = "Выбрать все"
    $btnAll.Size     = New-Object System.Drawing.Size(115, 30)
    $btnAll.Location = New-Object System.Drawing.Point($margin, $rowTopY)
    $btnAll.Anchor   = $AS::Bottom -bor $AS::Left
    $btnAll.Add_Click({ foreach ($it in $lv.Items) { $it.Checked = $true } })

    $btnNone = New-Object System.Windows.Forms.Button
    $btnNone.Text     = "Снять все"
    $btnNone.Size     = New-Object System.Drawing.Size(115, 30)
    $btnNone.Location = New-Object System.Drawing.Point(($margin + 121), $rowTopY)
    $btnNone.Anchor   = $AS::Bottom -bor $AS::Left
    $btnNone.Add_Click({ foreach ($it in $lv.Items) { $it.Checked = $false } })

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text         = "Отмена"
    $btnCancel.Size         = New-Object System.Drawing.Size(90, 30)
    $btnCancel.Location     = New-Object System.Drawing.Point(($clientW - $margin - 90), $rowBotY)
    $btnCancel.Anchor       = $AS::Bottom -bor $AS::Right
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text         = "Установить"
    $btnOk.Size         = New-Object System.Drawing.Size(110, 30)
    $btnOk.Location     = New-Object System.Drawing.Point(($clientW - $margin - 90 - 8 - 110), $rowBotY)
    $btnOk.Anchor       = $AS::Bottom -bor $AS::Right
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK

    $form.Controls.AddRange(@($lv, $btnAll, $btnNone, $btnOk, $btnCancel))
    $form.AcceptButton = $btnOk
    $form.CancelButton = $btnCancel

    $result = $form.ShowDialog()
    if ($result -ne [System.Windows.Forms.DialogResult]::OK) { return @() }

    $picked = @()
    foreach ($it in $lv.Items) {
        if ($it.Checked) { $picked += $apps[[int]$it.Tag] }
    }
    return @($picked)
}

function Select-AppsConsole {
    param($apps)
    $sel = New-Object 'bool[]' $apps.Count
    for ($i = 0; $i -lt $sel.Count; $i++) { $sel[$i] = $true }   # по умолчанию выбрано всё
    $cur = 0
    while ($true) {
        Clear-Host
        Write-Host "WinForge — выбери, что ставить:" -ForegroundColor White
        $lastCat = $null
        for ($i = 0; $i -lt $apps.Count; $i++) {
            $cat = if ($apps[$i].category) { [string]$apps[$i].category } else { 'Прочее' }
            if ($cat -ne $lastCat) {
                Write-Host ""
                Write-Host ("== {0} ==" -f $cat) -ForegroundColor Yellow
                $lastCat = $cat
            }
            $mark = if ($sel[$i]) { '[x]' } else { '[ ]' }
            $name = if ($apps[$i].name) { [string]$apps[$i].name } else { [string]$apps[$i].id }
            $via  = if ($apps[$i].id) { 'winget' } else { 'url' }
            $line = "{0} {1,-26} {2}" -f $mark, $name, $via
            if ($i -eq $cur) { Write-Host "> $line" -ForegroundColor Cyan }
            else             { Write-Host "  $line" -ForegroundColor Gray }
        }
        $count = (@($sel | Where-Object { $_ })).Count
        Write-Host ""
        Write-Host "Стрелки - навигация | ПРОБЕЛ - вкл/выкл | A - все | N - никого | ENTER - ставить | ESC - отмена" -ForegroundColor DarkGray
        Write-Host ("Выбрано: {0} из {1}" -f $count, $apps.Count) -ForegroundColor DarkGray

        $key = [Console]::ReadKey($true)
        switch ($key.Key) {
            'UpArrow'   { if ($cur -gt 0) { $cur-- } else { $cur = $apps.Count - 1 } }
            'DownArrow' { if ($cur -lt $apps.Count - 1) { $cur++ } else { $cur = 0 } }
            'Spacebar'  { $sel[$cur] = -not $sel[$cur] }
            'Enter'     { return @(for ($i = 0; $i -lt $apps.Count; $i++) { if ($sel[$i]) { $apps[$i] } }) }
            'Escape'    { return @() }
            default {
                $ch = ([string]$key.KeyChar).ToLower()
                if     ($ch -eq 'a') { for ($i = 0; $i -lt $sel.Count; $i++) { $sel[$i] = $true } }
                elseif ($ch -eq 'n') { for ($i = 0; $i -lt $sel.Count; $i++) { $sel[$i] = $false } }
            }
        }
    }
}

function Select-Apps {
    param($apps, [switch]$All, [switch]$Console)
    if ($All) { return @($apps) }
    if (-not $Console) {
        try { return @(Select-AppsForm -apps $apps) }
        catch { Write-Host "Окно недоступно, переключаюсь на консольный выбор..." -ForegroundColor DarkGray }
    }
    return @(Select-AppsConsole -apps $apps)
}

# ====================== УСТАНОВКА ======================

function Invoke-WingetInstall {
    param($app, $haveWinget)
    $wid = [string]$app.id
    if (-not $haveWinget) {
        Write-Host "    winget недоступен — пропуск" -ForegroundColor Red
        return [pscustomobject]@{ Status = 'Ошибка'; Code = 'no-winget' }
    }
    $wargs = @('install', '--id', $wid, '--exact', '--silent',
               '--accept-package-agreements', '--accept-source-agreements')
    if ($app.source) { $wargs += @('--source', [string]$app.source) }
    if ($app.scope)  { $wargs += @('--scope',  [string]$app.scope)  }
    if ($app.args)   { $wargs += @($app.args) }

    $null = & winget @wargs 2>&1
    $code = $LASTEXITCODE
    if ($code -eq 0) {
        Write-Host "    OK — установлено" -ForegroundColor Green
        return [pscustomobject]@{ Status = 'Установлено'; Code = $code }
    }
    & winget list --id $wid --exact 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) {
        Write-Host "    уже установлено — пропуск" -ForegroundColor DarkGray
        return [pscustomobject]@{ Status = 'Уже стояло'; Code = $code }
    }
    Write-Host "    ОШИБКА (код $code)" -ForegroundColor Red
    return [pscustomobject]@{ Status = 'Ошибка'; Code = $code }
}

function Invoke-UrlInstall {
    param($app)
    $url = [string]$app.url
    if ($url -match 'REPLACE') {
        Write-Host "    пропуск: подставь реальную ссылку на установщик в apps.json" -ForegroundColor Yellow
        return [pscustomobject]@{ Status = 'Пропущено'; Code = 'no-url' }
    }

    $fileName = if ($app.file) { [string]$app.file } else {
        [System.IO.Path]::GetFileName( ($url -split '\?')[0] )
    }
    if ([string]::IsNullOrWhiteSpace($fileName)) { $fileName = 'installer.bin' }
    $dest = Join-Path $env:TEMP $fileName
    $ext  = [System.IO.Path]::GetExtension($fileName).ToLowerInvariant()

    Write-Host "    скачиваю: $url" -ForegroundColor Cyan
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $oldPP = $ProgressPreference
        $ProgressPreference = 'SilentlyContinue'   # иначе IWR в PS5.1 качает мучительно медленно
        Invoke-WebRequest -Uri $url -OutFile $dest -UseBasicParsing
        $ProgressPreference = $oldPP
    } catch {
        Write-Host "    ОШИБКА скачивания: $($_.Exception.Message)" -ForegroundColor Red
        return [pscustomobject]@{ Status = 'Ошибка'; Code = 'download' }
    }

    $sizeMB = [math]::Round((Get-Item $dest).Length / 1MB, 1)
    Write-Host "    скачано $sizeMB МБ, ставлю..." -ForegroundColor Cyan

    try {
        if ($ext -eq '.msi') {
            $silent = if ($app.args) { ($app.args -join ' ') } else { '/qn /norestart' }
            $p = Start-Process -FilePath 'msiexec.exe' -ArgumentList "/i `"$dest`" $silent" -Wait -PassThru
        }
        elseif ($ext -eq '.exe') {
            if ($app.args) {
                $p = Start-Process -FilePath $dest -ArgumentList ($app.args -join ' ') -Wait -PassThru
            } else {
                $p = Start-Process -FilePath $dest -Wait -PassThru
            }
        }
        else {
            Write-Host "    не знаю, как тихо ставить '$ext' — файл тут: $dest" -ForegroundColor Yellow
            return [pscustomobject]@{ Status = 'Вручную'; Code = $ext }
        }
    } catch {
        Write-Host "    ОШИБКА установки: $($_.Exception.Message)" -ForegroundColor Red
        return [pscustomobject]@{ Status = 'Ошибка'; Code = 'install' }
    }

    $code = $p.ExitCode
    Remove-Item $dest -ErrorAction SilentlyContinue
    if ($code -eq 0 -or $code -eq 3010) {
        $tail = if ($code -eq 3010) { ' (нужна перезагрузка)' } else { '' }
        Write-Host "    OK — установлено$tail" -ForegroundColor Green
        return [pscustomobject]@{ Status = 'Установлено'; Code = $code }
    }
    Write-Host "    ОШИБКА (код $code)" -ForegroundColor Red
    return [pscustomobject]@{ Status = 'Ошибка'; Code = $code }
}

# ====================== ОСНОВНОЙ ПОТОК ======================

# 1. Выбор приложений
$apps = @(Select-Apps -apps $apps -All:$All -Console:$Console)
if ($apps.Count -eq 0) {
    Write-Host "Ничего не выбрано — выход." -ForegroundColor Yellow
    Read-Host "Enter для выхода"; return
}

# 2. Проверка winget
$haveWinget = [bool](Get-Command winget -ErrorAction SilentlyContinue)
if (-not $haveWinget) {
    Write-Host "ВНИМАНИЕ: winget не найден — пакеты с 'id' будут пропущены." -ForegroundColor Yellow
    Write-Host "Обнови 'Установщик приложений' (App Installer) в Microsoft Store." -ForegroundColor Yellow
}

# 3. Установка выбранного
$total   = $apps.Count
$n       = 0
$results = @()

foreach ($app in $apps) {
    $n++
    $name = if ($app.name) { [string]$app.name } else { [string]$app.id }

    Write-Progress -Activity "Установка программ" -Status "[$n/$total] $name" -PercentComplete ([int](($n - 1) / $total * 100))
    Write-Host ("[{0}/{1}] {2}" -f $n, $total, $name) -ForegroundColor White

    if ($app.id) {
        $r = Invoke-WingetInstall -app $app -haveWinget $haveWinget
        $via = 'winget'
    }
    elseif ($app.url) {
        $r = Invoke-UrlInstall -app $app
        $via = 'url'
    }
    else {
        Write-Host "    пропуск: у записи нет ни 'id', ни 'url'" -ForegroundColor Yellow
        $r = [pscustomobject]@{ Status = 'Пропущено'; Code = '' }
        $via = '-'
    }

    $results += [pscustomobject]@{ No = $n; Name = $name; Via = $via; Status = $r.Status; Code = $r.Code }
}

Write-Progress -Activity "Установка программ" -Completed

# 4. Итог
Write-Host ""
Write-Host "===================== ИТОГ =====================" -ForegroundColor White
$results | Format-Table No, Name, Via, Status, Code -AutoSize | Out-Host

$ok  = @($results | Where-Object { $_.Status -eq 'Установлено' }).Count
$was = @($results | Where-Object { $_.Status -eq 'Уже стояло' -or $_.Status -eq 'Пропущено' }).Count
$err = @($results | Where-Object { $_.Status -eq 'Ошибка' }).Count
Write-Host ("Установлено: {0}    Уже было/пропущено: {1}    Ошибок: {2}" -f $ok, $was, $err) -ForegroundColor Cyan

Read-Host "`nГотово. Enter для выхода"
