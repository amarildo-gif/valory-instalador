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
winget upgrade --all --silent --accept-package-agreements --accept-source-agreements --disable-interactivity *> $log
$codigo = $LASTEXITCODE

# Se o RustDesk se atualizar sozinho, ele recria o icone dele na Area de Trabalho: fica so o "Suporte Valory".
Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'RustDesk.lnk') -Force -ErrorAction SilentlyContinue

# Resumo para a planilha "Computadores Valory" (so envia; o instalador copia o relatorio.ps1 junto)
$rel = Join-Path $PSScriptRoot 'relatorio.ps1'
if (Test-Path -LiteralPath $rel) {
    . $rel
    $linhas = @(Get-Content -LiteralPath $log -ErrorAction SilentlyContinue)
    $falhas = @($linhas | Where-Object { $_ -match 'falh|fail|erro|error' } | Select-Object -First 5 | ForEach-Object { $_.Trim() })
    $atualizados = @($linhas | Where-Object { $_ -match 'xito|Successfully installed' }).Count
    [void](Send-Relatorio 'Atualização semanal' "Atualizados: $atualizados (código $codigo)" $falhas $null '')
}
