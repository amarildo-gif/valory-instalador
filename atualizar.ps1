# Atualizacao semanal dos programas deste computador.
# O INSTALAR.bat copia este arquivo para C:\ProgramData\Valory e cria a tarefa
# "Valory - Atualizar programas" (toda segunda 12h; se o PC estiver desligado, roda quando ligar).

# Travados (nunca atualizam):
#  - Nitro 7: a versao nova (Nitro Pro 14) exige outra licenca
#  - SafeNet do token A3: a versao atual e a que funciona com o token
foreach ($id in 'NitroSoftware.NitroPro', 'Thales.SafeNetAuthenticationClient') {
    winget pin add --id $id -e --blocking --accept-source-agreements *> $null   # ja travado ou nao instalado: ignora
}

winget upgrade --all --silent --accept-package-agreements --accept-source-agreements --disable-interactivity *> "$PSScriptRoot\ultima-atualizacao.log"
