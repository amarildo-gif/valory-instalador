# Atualizacao semanal dos programas deste computador.
# O INSTALAR.bat copia este arquivo para C:\ProgramData\Valory e cria a tarefa
# "Valory - Atualizar programas" (toda segunda 12h; se o PC estiver desligado, roda quando ligar).

# Travados (nunca atualizam):
#  - Nitro 7: a versao nova (Nitro Pro 14) exige outra licenca
#  - SafeNet do token A3: a versao atual e a que funciona com o token
foreach ($id in 'NitroSoftware.NitroPro', 'Thales.SafeNetAuthenticationClient') {
    winget pin add --id $id -e --blocking --accept-source-agreements *> $null   # ja travado ou nao instalado: ignora
}

$log = "$PSScriptRoot\ultima-atualizacao.log"
$cron = [Diagnostics.Stopwatch]::StartNew()
winget upgrade --all --silent --accept-package-agreements --accept-source-agreements --disable-interactivity *> $log
$codigo = $LASTEXITCODE

# Uma versao nova do Driver Booster liga de novo os avisos e a propaganda: desliga outra vez (sem apagar nada).
# A tarefa "SkipUAC" fica: e so o atalho que abre o programa sem pedir administrador.
try {
    $svc = New-Object -ComObject Schedule.Service; $svc.Connect()
    $svc.GetFolder('\').GetTasks(1) | Where-Object { $_.Name -match '^Driver Booster (Scheduler|Update)$|^IObit ' -and $_.Enabled } | ForEach-Object { $_.Enabled = $false }
} catch { }

# Se o RustDesk se atualizar sozinho, ele recria o icone dele na Area de Trabalho: fica so o "Suporte Valory".
Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'RustDesk.lnk') -Force -ErrorAction SilentlyContinue

# VPN: se uma versao nova do WireGuard refizer o servico do tunel, devolve a quem entra no Windows a permissao de ligar/desligar
$sdVpn = (@(sc.exe sdshow 'WireGuardTunnel$Valory' 2>$null) | Where-Object { $_ }) -join ''
if ($sdVpn -like 'D:*' -and -not $sdVpn.Contains('(A;;LCRPWPRC;;;IU)')) {   # mesma permissao do instalar.ps1 ($AceVpn)
    sc.exe sdset 'WireGuardTunnel$Valory' $(if ($sdVpn.Contains('S:')) { $sdVpn.Replace('S:', '(A;;LCRPWPRC;;;IU)S:') } else { $sdVpn + '(A;;LCRPWPRC;;;IU)' }) | Out-Null
}

# Resumo para a planilha "Computadores Valory" (so envia; o instalador copia o relatorio.ps1 junto)
$rel = Join-Path $PSScriptRoot 'relatorio.ps1'
if (Test-Path -LiteralPath $rel) {
    . $rel
    $linhas = @(Get-Content -LiteralPath $log -ErrorAction SilentlyContinue)
    $falhas = @($linhas | Where-Object { $_ -match 'falh|fail|erro|error' } | Select-Object -First 5 | ForEach-Object { $_.Trim() })
    $atualizados = @($linhas | Where-Object { $_ -match 'xito|Successfully installed' }).Count
    Write-Registro "atualizacao semanal: $atualizados atualizados (codigo $codigo) em $(Format-Tempo $cron.Elapsed.TotalSeconds)"
    [void](Send-Relatorio 'Atualização semanal' "Atualizados: $atualizados (código $codigo)" $falhas $null '' @{ tempoTotalMin = [math]::Round($cron.Elapsed.TotalMinutes, 1) })
}
