# Экспортирует корневой сертификат локального антивируса/прокси, который
# перехватывает HTTPS (TLS inspection), в PEM-файл и кладёт его в backend/ и
# frontend/, чтобы Docker-сборка могла ему доверять (иначе pip/npm внутри
# контейнера получают "certificate verify failed").
#
# Используйте, если сборка Docker падает с ошибкой SSL/certificate verify
# failed, а `docker --version` при этом работает: значит на компьютере стоит
# антивирус или корпоративный прокси со своей TLS-инспекцией (AVG, Kaspersky,
# ESET, Zscaler, Netskope и т.п.), и нужно подставить его сертификат.
#
# Запуск: powershell -ExecutionPolicy Bypass -File export-root-ca.ps1 [-NamePattern "AVG"]

param(
    [string]$NamePattern = "AVG|Kaspersky|ESET|Zscaler|Netskope|Avast|McAfee|Norton|Bitdefender"
)

$cert = Get-ChildItem Cert:\LocalMachine\Root | Where-Object { $_.Subject -match $NamePattern } | Select-Object -First 1

if (-not $cert) {
    Write-Host "Подходящий сертификат не найден (искали по шаблону: $NamePattern)." -ForegroundColor Yellow
    Write-Host "Если сборка Docker всё равно падает с SSL-ошибкой, посмотрите весь список:"
    Write-Host "  Get-ChildItem Cert:\LocalMachine\Root | Select-Object Subject"
    Write-Host "и запустите этот скрипт с -NamePattern '<часть имени найденного сертификата>'."
    exit 1
}

$pem = "-----BEGIN CERTIFICATE-----`n" + [Convert]::ToBase64String($cert.RawData, 'InsertLineBreaks') + "`n-----END CERTIFICATE-----`n"

foreach ($dir in @("backend", "frontend")) {
    $path = Join-Path $PSScriptRoot "$dir\avg-root-ca.crt"
    [System.IO.File]::WriteAllText($path, $pem)
    Write-Host "Записано: $path"
}

Write-Host "`nГотово. Сертификат '$($cert.Subject)' сохранён." -ForegroundColor Green
Write-Host "Теперь запустите: docker compose build"
