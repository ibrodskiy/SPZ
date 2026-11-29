# Запрашивает карточку сотрудника по коду доступа и печатает ответ сервера.
#
# Что нужно до запуска:
#   $env:APPS_SCRIPT_URL — адрес веб-приложения (заканчивается на /exec)
#   $env:TEST_CODE       — демонстрационный код доступа из шаблона
#
# Пример (cmd):
#   set APPS_SCRIPT_URL=https://script.google.com/macros/s/ВАШ_АДРЕС/exec
#   set TEST_CODE=AAAAA-22222
#   powershell -ExecutionPolicy Bypass -File tests\get-card.ps1
#
# Код доступа в вывод не попадает: печатается только ответ сервера.
# Скрипт ничего не сохраняет и не отправляет POST.

$ErrorActionPreference = 'Stop'

$url = $env:APPS_SCRIPT_URL
$code = $env:TEST_CODE

if (-not $url) {
    throw 'Не задана переменная окружения APPS_SCRIPT_URL.'
}

if (-not $code) {
    throw 'Не задана переменная окружения TEST_CODE.'
}

$encodedCode = [uri]::EscapeDataString($code)
$requestUrl = "$url" + '?action=card&code=' + $encodedCode

Write-Host 'Адрес веб-приложения скрыт: он содержит код доступа.'
Write-Host 'Запрашиваю карточку...'

$response = & curl.exe -s -L $requestUrl
$curlExitCode = $LASTEXITCODE

Write-Host ''
Write-Host 'Ответ сервера:'
Write-Host $response

if ($curlExitCode -ne 0) {
    Write-Warning "curl.exe завершился с кодом $curlExitCode — проверьте адрес и сеть."
    exit 1
}
