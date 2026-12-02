# Ajustes da Valory que valem POR USUARIO: plano de fundo, OneDrive fora da inicializacao, sugestoes e perguntas do
# Windows respondidas com "nao" e complemento do dashboard. O instalador registra este arquivo em HKLM\...\Run, entao
# ele roda sozinho, sem administrador, toda vez que alguem entra no Windows. Pode rodar quantas vezes for: so mexe
# no que ainda nao esta certo.
# -Raiz: grava so o registro noutra raiz. O instalador usa com o perfil modelo (C:\Users\Default), de onde nasce
#        cada usuario novo.
param([string]$Raiz = 'HKCU:')
$ErrorActionPreference = 'SilentlyContinue'
$modelo = $Raiz -ne 'HKCU:'
$pasta = Join-Path $env:ProgramData 'Valory'
function Reg($chave, $nome, $valor, $tipo = 'DWord') {
    $c = "$Raiz\$chave"
    if (-not (Test-Path -LiteralPath $c)) { New-Item -Path $c -Force | Out-Null }
    Set-ItemProperty -LiteralPath $c -Name $nome -Value $valor -Type $tipo
}
$cv = 'Software\Microsoft\Windows\CurrentVersion'

# ---- perguntas, dicas e propaganda do Windows: tudo "nao" ----
Reg "$cv\UserProfileEngagement" 'ScoobeSystemSettingEnabled' 0     # "Vamos concluir a configuracao do dispositivo"
foreach ($n in 'SubscribedContent-310093Enabled', 'SubscribedContent-338389Enabled', 'SubscribedContent-338393Enabled',
    'SubscribedContent-353694Enabled', 'SubscribedContent-353696Enabled', 'SoftLandingEnabled', 'SystemPaneSuggestionsEnabled') {
    Reg "$cv\ContentDeliveryManager" $n 0
}
Reg "$cv\Privacy" 'TailoredExperiencesWithDiagnosticDataEnabled' 0
Reg "$cv\AdvertisingInfo" 'Enabled' 0
Reg 'Software\Microsoft\Input\TIPC' 'Enabled' 0

# ---- OneDrive: so se o computador esta com a regra "OneDrive desligado" ----
if ((Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive').DisableFileSyncNGSC -eq 1) {
    if ($modelo) { Remove-ItemProperty -LiteralPath "$Raiz\$cv\Run" -Name 'OneDriveSetup' }   # usuario novo nem instala
    else {
        Get-Process OneDrive | Stop-Process -Force   # sem administrador so alcanca o do proprio usuario
        if ((Get-ItemProperty "HKCU:\$cv\Run").OneDrive) { Reg "$cv\Explorer\StartupApproved\Run" 'OneDrive' ([byte[]](3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)) 'Binary' }
    }
    foreach ($c in 'Software\Classes\CLSID\{018D5C66-4533-4307-9B53-224DE2ED1FE6}', 'Software\Classes\Wow6432Node\CLSID\{018D5C66-4533-4307-9B53-224DE2ED1FE6}') {
        Reg $c 'System.IsPinnedToNameSpaceTree' 0
    }
}

# ---- plano de fundo escolhido no instalador (fundo.txt = 1 a 4) ----
# Poe UMA vez por usuario; se a pessoa trocar depois, fica a dela. Se o instalador escolher outra imagem, troca de novo.
$n = "$(Get-Content -LiteralPath (Join-Path $pasta 'fundo.txt') -TotalCount 1)".Trim()
$img = Join-Path $pasta "planos-de-fundo\valory-$n.jpg"
if ($n -match '^[1-4]$' -and (Test-Path -LiteralPath $img)) {
    if ($modelo -or (Get-ItemProperty 'HKCU:\Software\Valory').Fundo -ne $img) {
        Reg 'Control Panel\Desktop' 'WallpaperStyle' '10' 'String'
        Reg 'Control Panel\Desktop' 'TileWallpaper' '0' 'String'
        if ($modelo) { Reg 'Control Panel\Desktop' 'Wallpaper' $img 'String' }
        else {
            Add-Type -Namespace Valory -Name FundoPerfil -MemberDefinition '[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern bool SystemParametersInfo(int acao, int p, string arquivo, int flags);'
            if ([Valory.FundoPerfil]::SystemParametersInfo(20, 0, $img, 3)) { Reg 'Software\Valory' 'Fundo' $img 'String' }
        }
    }
}

if (-not $modelo) {
    # ---- complemento do dashboard (botao de pasta): e por usuario ----
    $cmd = Join-Path $pasta 'abrir-pasta\instalar-abrir-pasta.cmd'
    $tem = (Test-Path 'HKCU:\Software\Classes\valory-pasta') -and (Test-Path -LiteralPath (Join-Path $env:LOCALAPPDATA 'Valory\abrir-pasta.vbs'))
    if (-not $tem -and (Test-Path -LiteralPath $cmd)) { Start-Process cmd.exe -ArgumentList "/c `"`"$cmd`" <nul`"" -WindowStyle Hidden -Wait }
    Reg 'Software\Valory' 'Perfil' (Get-Date -Format 's') 'String'   # quando rodou por ultimo (para conferir)
}
