# Preparar Windows (Valory): pula as telas de configuracao de um Windows novo de fabrica (Dell, Avell...).
# Usar SO na configuracao inicial do Windows, na TELA DE REDE ("Vamos conectar voce a uma rede"; ja passou
# a do teclado, entao \ e : saem certos): Shift+F10 (ou Fn+Shift+F10) abre a janela preta.
#   Pela internet: conecte o Wi-Fi nessa tela, NAO clique em Avancar (ele comecaria a baixar atualizacoes,
#   o que pode travar o sysprep) e digite:
#     powershell "irm https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/preparar.ps1 | iex"
#   Pelo pen drive:  D:\instalador-pcs\preparar   (troque D: pela letra do pen drive)
# Pergunta o nome do computador e o usuario do funcionario; o resto vai sozinho: portugues, teclado ABNT2,
# horario de Brasilia, termos aceitos, privacidade desligada, sem conta Microsoft, usuario local
# ADMINISTRADOR SEM SENHA (tenta fazer o Windows pedir a senha no login seguinte) e, ao entrar, abre o
# instalador Valory (espera a internet se precisar).
# Como funciona: grava um arquivo de respostas (so a parte oobeSystem) e roda "sysprep /oobe /unattend",
# o caminho oficial da Microsoft para isso. Sem senha no arquivo: nada sensivel fica gravado.
# Arquivo so com ASCII (roda tambem por "irm | iex"). Teste sem mexer em nada: $env:VALORY_PREPARAR_TESTE = 1
& {
    $ErrorActionPreference = 'Stop'
    $teste = [bool]$env:VALORY_PREPARAR_TESTE
    function Sair($msg) { Write-Host "`n$msg" -ForegroundColor Red; if (-not $teste) { [void](Read-Host 'Aperte Enter para fechar') } }

    Write-Host "`n=== PREPARAR WINDOWS - VALORY ===`n" -ForegroundColor Yellow

    # Trava: so roda na configuracao inicial. Num PC em uso, o sysprep o levaria de volta para as telas de configuracao.
    # Quem decide e o perfil de usuario: PC ja usado tem um (alem do defaultuser0 da configuracao); PC novo, nao.
    $perfis = @(Get-CimInstance Win32_UserProfile -Filter 'Special = False' | Where-Object { (Split-Path $_.LocalPath -Leaf) -notlike 'defaultuser*' })
    if ($perfis) {
        $setup = Get-ItemProperty 'HKLM:\SYSTEM\Setup' -ErrorAction SilentlyContinue   # so para a foto, se precisar
        $info = "(perfis: $((@($perfis | ForEach-Object { Split-Path $_.LocalPath -Leaf })) -join ', ') | OOBEInProgress=$($setup.OOBEInProgress) SystemSetupInProgress=$($setup.SystemSetupInProgress))"
        if (-not $teste) { Sair "Este computador ja foi configurado. O Preparar Windows so funciona na configuracao inicial de um Windows novo.`n$info"; return }
        Write-Host "(teste: este PC ja esta configurado - a trava pararia aqui) $info" -ForegroundColor DarkGray
    }

    do { $pc = "$(Read-Host 'Nome do computador (ate 15 letras/numeros e hifen, ex.: VALORY-SP-01)')".Trim().ToUpper() }
    until ($pc -match '^(?=.*[A-Z])[A-Z0-9-]{1,15}$')
    do { $usuario = "$(Read-Host 'Usuario do funcionario (ex.: joao.silva)')".Trim().ToLower() }
    until ($usuario -match '^[a-z0-9._-]{1,20}$' -and $usuario -notmatch '^(administrador|administrator|convidado|guest|defaultuser\d*)$')
    # Codigo da McAfee da Valory (opcional): o instalador usa para baixar a McAfee da assinatura e apaga depois.
    # Confere na hora se tiver internet; sem internet, aceita e o instalador confere depois.
    while ($true) {
        $codMcAfee = "$(Read-Host 'Codigo da McAfee da Valory (Enter para pular)')".Trim()
        if (-not $codMcAfee) { break }
        try {
            $resp = Invoke-RestMethod -Uri 'https://script.google.com/macros/s/AKfycbwGv4oq9X3QBFsBiNcWfc_fE_h3y9KlOmsh9kyX-0LYS5u2EyYYTT3VKkXYCsYrYkyV/exec' -Method Post -ContentType 'application/json' -TimeoutSec 30 `
                -Body ([Text.Encoding]::UTF8.GetBytes((@{ chave = 'valory-pcs-1'; acao = 'mcafee-verificar'; codigo = $codMcAfee } | ConvertTo-Json -Compress)))
            if ($resp.ok) { break }
            Write-Host 'Codigo da McAfee errado. Tente de novo (ou Enter para pular).' -ForegroundColor Yellow
        } catch { break }
    }

    # Nome do grupo de administradores no idioma deste Windows (Administradores, Administrators...)
    $adm = (New-Object Security.Principal.SecurityIdentifier 'S-1-5-32-544').Translate([Security.Principal.NTAccount]).Value.Split('\')[-1]
    # Abre o instalador ja na Expressa (padrao da empresa), comecando sozinho
    $instalador = '$env:VALORY_MODO=''Expressa''; $u=''https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/iniciar.ps1''; ' +
        'Write-Host ''Instalador Valory: esperando a internet (conecte o Wi-Fi ou o cabo)...''; ' +
        'while ($true) { try { $c = Invoke-RestMethod $u -UseBasicParsing; break } catch { Start-Sleep 5 } }; Invoke-Expression $c'

    $modelo = @'
<?xml version="1.0" encoding="utf-8"?>
<unattend xmlns="urn:schemas-microsoft-com:unattend" xmlns:wcm="http://schemas.microsoft.com/WMIConfig/2002/State">
  <settings pass="oobeSystem">
    <component name="Microsoft-Windows-International-Core" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS">
      <InputLocale>0416:00010416</InputLocale>
      <SystemLocale>pt-BR</SystemLocale>
      <UserLocale>pt-BR</UserLocale>
    </component>
    <component name="Microsoft-Windows-Shell-Setup" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS">
      <TimeZone>E. South America Standard Time</TimeZone>
      <OOBE>
        <HideEULAPage>true</HideEULAPage>
        <HideOEMRegistrationScreen>true</HideOEMRegistrationScreen>
        <HideOnlineAccountScreens>true</HideOnlineAccountScreens>
        <HideWirelessSetupInOOBE>true</HideWirelessSetupInOOBE>
        <HideLocalAccountScreen>true</HideLocalAccountScreen>
        <ProtectYourPC>3</ProtectYourPC>
      </OOBE>
      <UserAccounts>
        <LocalAccounts>
          <LocalAccount wcm:action="add">
            <Name>{USUARIO}</Name>
            <DisplayName>{USUARIO}</DisplayName>
            <Group>{ADM}</Group>
            <Password><Value></Value><PlainText>true</PlainText></Password>
          </LocalAccount>
        </LocalAccounts>
      </UserAccounts>
      <AutoLogon>
        <Username>{USUARIO}</Username>
        <Enabled>true</Enabled>
        <LogonCount>1</LogonCount>
        <Password><Value></Value><PlainText>true</PlainText></Password>
      </AutoLogon>
      <FirstLogonCommands>
        <SynchronousCommand wcm:action="add">
          <Order>1</Order>
          <Description>Pede para criar a senha no proximo login</Description>
          <CommandLine>net user "{USUARIO}" /logonpasswordchg:yes</CommandLine>
        </SynchronousCommand>
        <SynchronousCommand wcm:action="add">
          <Order>2</Order>
          <Description>Abre o instalador Valory</Description>
          <CommandLine>cmd /c start "Instalador Valory" powershell -NoProfile -ExecutionPolicy Bypass -Command "{INSTALADOR}"</CommandLine>
        </SynchronousCommand>
      </FirstLogonCommands>
    </component>
  </settings>
</unattend>
'@
    $esc = { param($t) [Security.SecurityElement]::Escape($t) }
    $xml = $modelo.Replace('{USUARIO}', (& $esc $usuario)).Replace('{ADM}', (& $esc $adm)).Replace('{INSTALADOR}', (& $esc $instalador))
    [void][xml]$xml   # confere que o arquivo saiu valido
    $arq = Join-Path $(if ($teste) { $env:TEMP } else { "$env:WINDIR\Temp" }) 'valory-unattend.xml'
    [IO.File]::WriteAllText($arq, $xml, (New-Object Text.UTF8Encoding $false))
    if ($teste) { Write-Host "`n(teste: arquivo de respostas em $arq; nada foi alterado)" -ForegroundColor DarkGray; return }

    # quem usa este computador (vai para a aba Inventario da planilha em todo relatorio)
    try { New-Item -ItemType Directory -Force "$env:ProgramData\Valory" | Out-Null; Set-Content -LiteralPath "$env:ProgramData\Valory\responsavel.txt" -Value $usuario } catch { }
    if ($codMcAfee) { try { Set-Content -LiteralPath "$env:ProgramData\Valory\mcafee-codigo.txt" -Value $codMcAfee } catch { } }
    try { Rename-Computer -NewName $pc -Force -WarningAction SilentlyContinue } catch { Write-Host "Nao consegui trocar o nome do computador ($($_.Exception.Message)). Troque depois." -ForegroundColor Yellow }
    # reforco para pular a conta Microsoft (o Windows ignora se nao precisar)
    try { [void](reg.exe add 'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\OOBE' /v BypassNRO /t REG_DWORD /d 1 /f) } catch { }

    Write-Host "`nPronto: o computador vai reiniciar e terminar sozinho (uns 5 minutos)." -ForegroundColor Green
    Write-Host "Depois entra como '$usuario' e abre o instalador Valory." -ForegroundColor Green
    $p = Start-Process "$env:WINDIR\System32\Sysprep\sysprep.exe" -ArgumentList "/oobe /reboot /quiet /unattend:$arq" -Wait -PassThru
    Start-Sleep -Seconds 25   # se der certo, o computador ja esta reiniciando
    $log = "$env:WINDIR\System32\Sysprep\Panther\setuperr.log"
    $detalhe = if (Test-Path -LiteralPath $log) { "`n" + ((Get-Content -LiteralPath $log -Tail 8) -join "`n") } else { '' }
    Sair "O Sysprep nao reiniciou o computador (codigo $($p.ExitCode)). Mande uma foto desta tela.$detalhe"
}
