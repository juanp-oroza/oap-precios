# Registra la tarea "\Scraping\OAP sincronizar" del Programador de tareas de Windows:
# todos los días a las 02:15 corre "oap_precios.py --sincronizar" (git pull de lo que dejó
# GitHub Actions y revisión de status.json). Después actualiza scrapers_registry.json y
# hace una primera corrida para comprobar que funciona.
#
# Uso (una sola vez):
#   powershell -ExecutionPolicy Bypass -File registrar_tarea.ps1

$ErrorActionPreference = "Stop"
$dir = $PSScriptRoot
$script = Join-Path $dir "oap_precios.py"

# python.exe real, con ruta absoluta (no el alias de la Microsoft Store)
$python = $null
foreach ($cmd in @("py", "python")) {
    try {
        $p = & $cmd -c "import sys; print(sys.executable)" 2>$null
        if ($LASTEXITCODE -eq 0 -and $p) {
            $p = $p.Trim()
            if ((Test-Path $p) -and ($p -notmatch "WindowsApps")) { $python = $p; break }
        }
    } catch {}
}
if (-not $python) { throw "No se encontró python.exe. Instala Python o agrega su carpeta al PATH." }
Write-Host "python.exe: $python"

# PYTHONUTF8=1: como variable de usuario y también con -X utf8 en la propia tarea
[Environment]::SetEnvironmentVariable("PYTHONUTF8", "1", "User")
$env:PYTHONUTF8 = "1"

$accion = New-ScheduledTaskAction -Execute $python `
    -Argument "-X utf8 `"$script`" --sincronizar" `
    -WorkingDirectory $dir
$disparador = New-ScheduledTaskTrigger -Daily -At "02:15"
$config = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 15)
$usuario = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskPath "\Scraping\" -TaskName "OAP sincronizar" `
    -Action $accion -Trigger $disparador -Settings $config -Principal $usuario `
    -Description "git pull de juanp-oroza/oap-precios (el scraper corre en GitHub Actions L-V 19:40) y revisión de status.json" `
    -Force | Out-Null
Write-Host "Tarea registrada: \Scraping\OAP sincronizar (todos los días 02:15)"

# Entrada oap-precios en scrapers_registry.json (solo la suya)
& $python -X utf8 $script --registrar
if ($LASTEXITCODE -ne 0) { throw "No se pudo actualizar scrapers_registry.json" }

# Primera corrida para probar
Start-ScheduledTask -TaskPath "\Scraping\" -TaskName "OAP sincronizar"
Start-Sleep -Seconds 5
for ($i = 0; $i -lt 24 -and (Get-ScheduledTask -TaskPath "\Scraping\" -TaskName "OAP sincronizar").State -eq "Running"; $i++) {
    Start-Sleep -Seconds 5
}
$info = Get-ScheduledTaskInfo -TaskPath "\Scraping\" -TaskName "OAP sincronizar"
Write-Host "Última corrida: $($info.LastRunTime)  Resultado: $($info.LastTaskResult)  (0 = ok, 1 = falló el pull o el bot está en error, 2 = el bot no ha corrido)"
Get-Content -Encoding UTF8 (Join-Path $dir "logs\ultima_sincronizacion.json")
