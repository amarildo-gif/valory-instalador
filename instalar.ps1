# Instalador dos computadores da Valory: a lista de programas e a instalacao de cada um.
# Arquivo em UTF-8 COM BOM (tem acentos). No Bloco de Notas: Salvar como > Codificacao "UTF-8 com BOM".
#
#   Com tela (recomendado):  INSTALAR.bat            -> abre o instalador.ps1, que usa este arquivo
#   Sem tela, expressa:      INSTALACAO EXPRESSA.bat
#   Sem tela, completa:      powershell -ExecutionPolicy Bypass -File instalar.ps1
#   Teste sem instalar nada: powershell -ExecutionPolicy Bypass -File instalar.ps1 -Teste
param([switch]$Teste, [switch]$Expressa, [switch]$Carregar)

$Kit = $PSScriptRoot
. (Join-Path $Kit 'relatorio.ps1')   # Send-Relatorio: resumo para a planilha "Computadores Valory"
$VersaoKit = if (Test-Path -LiteralPath (Join-Path $Kit 'versao.txt')) { (Get-Content -LiteralPath (Join-Path $Kit 'versao.txt') -TotalCount 1).Trim() } else { 'pen drive' }

# ============================== LISTA DE PROGRAMAS ==============================
# A ordem da lista e a ordem de instalacao (Office primeiro, DWG TrueView por ultimo porque pede cliques).
# Grupo = cartao onde aparece na tela.  Icone = arquivo em icones\<Icone>.png ('valory' = V da Valory).
# Por padrao entra na Completa e na Expressa. Expressa=$false tira da expressa.
# Opcional=$true: nao entra em nenhuma das duas, so aparece para marcar na Personalizada.
# Tipo: winget | loja (Microsoft Store) | extra (arquivo em extras\) | msizip | token | mcafee | complemento | tarefa |
#       limpeza | suporte | fundo | onedrive | dbquieto | atalho | vpn   (cada tipo tem o seu trecho no Invoke-Item)
$Catalogo = @(
    @{ Nome = 'Microsoft Office';                  Grupo = 'Escritório e comunicação'; Icone = 'office';        Tipo = 'extra'; Arquivo = 'OfficeSetup.exe'; AppPath = 'WINWORD.EXE' }
    @{ Nome = 'Visual C++ (2012 e 2015+)';         Grupo = 'Componentes técnicos';     Icone = 'vcredist';      Tipo = 'winget'; Id = 'Microsoft.VCRedist.2012.x86', 'Microsoft.VCRedist.2012.x64', 'Microsoft.VCRedist.2015+.x86', 'Microsoft.VCRedist.2015+.x64' }
    @{ Nome = '.NET 8 e 10';                       Grupo = 'Componentes técnicos';     Icone = 'dotnet';        Tipo = 'winget'; Id = 'Microsoft.DotNet.DesktopRuntime.8', 'Microsoft.DotNet.DesktopRuntime.10' }
    @{ Nome = 'Java';                              Grupo = 'Componentes técnicos';     Icone = 'java';          Tipo = 'winget'; Id = 'Oracle.JavaRuntimeEnvironment' }
    @{ Nome = 'Google Chrome';                     Grupo = 'Navegadores';              Icone = 'chrome';        Tipo = 'winget'; Id = 'Google.Chrome' }
    @{ Nome = 'Mozilla Firefox';                   Grupo = 'Navegadores';              Icone = 'firefox';       Tipo = 'winget'; Id = 'Mozilla.Firefox.pt-BR'; Opcional = $true }
    @{ Nome = 'Brave';                             Grupo = 'Navegadores';              Icone = 'brave';         Tipo = 'winget'; Id = 'Brave.Brave'; Opcional = $true }
    @{ Nome = 'Google Drive';                      Grupo = 'Google';                   Icone = 'drive';         Tipo = 'winget'; Id = 'Google.GoogleDrive' }
    @{ Nome = 'Google Earth Pro';                  Grupo = 'Google';                   Icone = 'earth';         Tipo = 'winget'; Id = 'Google.EarthPro' }
    @{ Nome = 'Área de Trabalho Remota do Chrome'; Grupo = 'Google';                   Icone = 'remotedesktop'; Tipo = 'winget'; Id = 'Google.ChromeRemoteDesktopHost' }
    # precisa do Outlook do Office; o winget exige o pacote Microsoft.Office (que falha), por isso sem dependencias
    @{ Nome = 'Google Workspace Sync (Outlook)';   Grupo = 'Google';                   Icone = 'workspace';     Tipo = 'winget'; Id = 'Google.WorkspaceSyncForMicrosoftOutlook'; PrecisaOutlook = $true; SemDependencias = $true; Expressa = $false }
    @{ Nome = 'Outlook (novo)';                    Grupo = 'Escritório e comunicação'; Icone = 'outlook';       Tipo = 'winget'; Id = 'Microsoft.Outlook'; Expressa = $false }
    @{ Nome = 'WhatsApp';                          Grupo = 'Escritório e comunicação'; Icone = 'whatsapp';      Tipo = 'loja';   Id = '9NKSQGP7F2NH'; Expressa = $false }
    @{ Nome = 'Sped Contábil';                     Grupo = 'Trabalho';                 Icone = 'sped';          Tipo = 'winget'; Id = "ReceitaFederaldoBrasil.SpedCont$([char]0xE1)bil"; Expressa = $false }
    @{ Nome = 'Adobe Reader';                      Grupo = 'Trabalho';                 Icone = 'acrobat';       Tipo = 'winget'; Id = 'Adobe.Acrobat.Reader.64-bit' }
    # Reserva: versao usada so se a mais nova falhar (a 6.3.1 deu erro 404 em 23/11/2026)
    @{ Nome = 'PDF Creator';                       Grupo = 'Trabalho';                 Icone = 'pdfcreator';    Tipo = 'winget'; Id = 'Avanquestpdfforge.PDFCreator-Free'; Reserva = '6.3.0' }
    @{ Nome = 'Tesseract OCR';                     Grupo = 'Trabalho';                 Icone = '';              Tipo = 'winget'; Id = 'UB-Mannheim.TesseractOCR'; Expressa = $false }
    @{ Nome = 'Python';                            Grupo = 'Trabalho';                 Icone = 'python';        Tipo = 'winget'; Id = 'Python.PythonInstallManager'; Expressa = $false }
    # TS-Sisreg: instala em modo demonstracao; o usuario ativa depois (botao "Licenca" + login da Tecsys)
    @{ Nome = 'TS-Sisreg (Tecsys)';                Grupo = 'Trabalho';                 Icone = 'tecsys';        Tipo = 'msizip'; Arquivo = 'TS-Setup.zip'; Fabricante = 'Tecsys Engenharia LTDA'; Detecta = '*TS-Sisreg*'; Expressa = $false; Pendente = 'TS-Sisreg: abra, clique em "Licença" e entre com o login da Tecsys para ativar' }
    @{ Nome = '7-Zip';                             Grupo = 'Utilitários';              Icone = '7zip';          Tipo = 'winget'; Id = '7zip.7zip' }
    @{ Nome = 'Lightshot';                         Grupo = 'Utilitários';              Icone = 'lightshot';     Tipo = 'winget'; Id = 'Skillbrains.Lightshot' }
    @{ Nome = 'Image Resizer';                     Grupo = 'Utilitários';              Icone = '';              Tipo = 'winget'; Id = 'BriceLambson.ImageResizerforWindows' }
    @{ Nome = 'FastStone Photo Resizer';           Grupo = 'Utilitários';              Icone = 'faststone';     Tipo = 'extra'; Arquivo = 'FSResizerSetup44.exe'; Argumentos = '/S'; Detecta = 'FastStone Photo Resizer*' }
    @{ Nome = 'TreeSize Free';                     Grupo = 'Utilitários';              Icone = 'treesize';      Tipo = 'winget'; Id = 'JAMSoftware.TreeSize.Free'; Expressa = $false }
    @{ Nome = 'Driver Booster';                    Grupo = 'Utilitários';              Icone = 'driverbooster'; Tipo = 'winget'; Id = 'IObit.DriverBooster' }
    @{ Nome = 'Speccy';                            Grupo = 'Utilitários';              Icone = 'speccy';        Tipo = 'winget'; Id = 'Piriform.Speccy' }
    @{ Nome = 'Token A3 (SafeNet)';                Grupo = 'Valory';                   Icone = 'safenet';       Tipo = 'token'; Expressa = $false }
    @{ Nome = 'Complemento do dashboard';          Grupo = 'Valory';                   Icone = 'valory';        Tipo = 'complemento' }
    @{ Nome = 'Atualização automática semanal';    Grupo = 'Valory';                   Icone = 'valory';        Tipo = 'tarefa' }
    @{ Nome = 'Limpeza a cada 3 dias';             Grupo = 'Valory';                   Icone = 'limpeza';       Tipo = 'limpeza' }
    @{ Nome = 'Suporte remoto (RustDesk)';         Grupo = 'Valory';                   Icone = 'rustdesk';      Tipo = 'suporte'; Arquivo = 'rustdesk-1.5.3-x86_64.exe' }
    # VPN da Valory (sai pelo IP fixo da Vivo em Curitiba, exigencia do Santander): so para quem acessa de fora.
    # Nao entra em nenhum modo, marcar na lista. Pede o codigo da Valory: o numero do computador vem da planilha.
    @{ Nome = 'VPN da Valory (IP fixo)';           Grupo = 'Valory';                   Glifo = 'E705';          Tipo = 'vpn'; Opcional = $true }
    # Ajustes do Windows. Plano de fundo: do usuario que roda o instalador. OneDrive: regra do computador todo.
    # Glifo = desenho da fonte de icones do Windows (quando nao ha PNG).
    @{ Nome = 'Plano de fundo Valory';             Grupo = 'Ajustes do Windows';       Icone = 'valory';        Tipo = 'fundo' }
    @{ Nome = 'OneDrive desligado';                Grupo = 'Ajustes do Windows';       Glifo = 'E753';          Tipo = 'onedrive' }
    @{ Nome = 'Driver Booster sem notificações';   Grupo = 'Ajustes do Windows';       Icone = 'driverbooster'; Tipo = 'dbquieto' }
    @{ Nome = 'Atalho "Instalador Valory"';        Grupo = 'Ajustes do Windows';       Icone = 'valory';        Tipo = 'atalho' }
    # Leva os ajustes que sao de cada usuario (fundo, OneDrive, sugestoes, complemento) para TODOS os perfis e tira as
    # perguntas do primeiro acesso de um usuario novo. Detalhes no perfil.ps1.
    @{ Nome = 'Ajustes para todos os usuários';    Grupo = 'Ajustes do Windows';       Glifo = 'E716';          Tipo = 'perfil' }
    # McAfee: o instalador baixado da conta da assinatura traz o codigo dela NO NOME do arquivo (nao renomear).
    # Por isso fica so no pen drive/Drive (extras\McAfee_Installer...exe) e o nome nunca aparece aqui (repositorio publico).
    # A McAfee de fabrica (Dell) se vincula sozinha a conta do Windows e nao passa para a assinatura paga: sai antes.
    @{ Nome = 'McAfee (antivírus)';                Grupo = 'Utilitários';              Icone = 'mcafee';        Tipo = 'mcafee'; ArquivoPadrao = 'McAfee_Installer*.exe'; Interativo = $true }
    # Nitro 7: licenca da empresa; serial digitado a mao na 1a vez que abrir e NUNCA entra no kit nem no GitHub.
    # O instalador (programa pago) fica no pen drive/Drive (extras\). Pela internet so funciona se ele for
    # subido no release "instaladores" e ganhar uma linha em $Grandes.
    @{ Nome = 'Nitro Pro 7';                       Grupo = 'Trabalho';                 Icone = 'nitro';         Tipo = 'extra'; Arquivo = 'nitro_pdf_professional7_x64.exe'; Detecta = 'Nitro*'; Interativo = $true; Pendente = 'Nitro Pro 7: digite o serial da licença na primeira vez que abrir' }
    # ponytail: pede cliques; o instalador da Autodesk nao tem modo silencioso confirmado
    @{ Nome = 'DWG TrueView';                     Grupo = 'Trabalho';                 Icone = 'dwg';           Tipo = 'extra'; Arquivo = 'DWG trueView.exe'; Detecta = '*DWG TrueView*'; Interativo = $true }
)
$Grupos = 'Navegadores', 'Google', 'Escritório e comunicação', 'Trabalho', 'Ajustes do Windows', 'Utilitários', 'Valory', 'Componentes técnicos'
$PendenciasFixas = 'CertiPlugin', 'Login das contas: Google Drive, Office, Outlook, WhatsApp'
foreach ($it in $Catalogo) {
    if ($it.Opcional) { $it.Completa = $false; $it.Expressa = $false }
    if ($null -eq $it.Completa) { $it.Completa = $true }
    if ($null -eq $it.Expressa) { $it.Expressa = $it.Completa }
}

# ============================== INSTALACAO ==============================
$JaTinha    = -1978335189, -1978335135, -1978334963   # winget: sem atualizacao / ja instalado
$Reiniciar  = -1978334967, -1978334966                # winget: instalou, falta reiniciar
$NomeTarefa = 'Valory - Atualizar programas'
$NomeLimpeza = 'Valory - Limpeza do computador'
# VPN: o servidor e o balanceador ER605 do escritorio de Curitiba, saindo pelo IP fixo da Ligga (ate 30/12/2026 era a
# Vivo, 186.214.203.153, que mudou de numero e derrubou a VPN de todos). Nada disto e segredo: sem a chave
# privada de cada computador (gerada nele e que nunca sai dele) o balanceador nem responde.
$Vpn = @{ Servico = 'WireGuardTunnel$Valory'; Endpoint = 'vpn.valory.com.br:51820'; ChaveServidor = 'Jql2UKrM/vOiCTFwiCzJjf5wTR0ja/ww2VgVINtr9iE='; Pasta = Join-Path $env:ProgramFiles 'WireGuard' }
$MarcaVpn = Join-Path $env:ProgramData 'Valory\vpn-endereco.txt'   # para qual endereco o tunel deste computador aponta (o instalador grava)
$AceVpn = '(A;;LCRPWPRC;;;IU)'   # na ordem em que o Windows devolve (sc sdshow). Quem entra no Windows (Interactive Users) pode ligar, desligar e ver o estado do tunel; nada mais
$ComandoPerfil = "conhost.exe --headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $env:ProgramData 'Valory\perfil.ps1')`""   # roda em toda entrada no Windows
$PastaFundos = Join-Path $env:ProgramData 'Valory\planos-de-fundo'   # as 4 imagens ficam aqui em cada computador
$Saida      = if ($Carregar) { 'Out-Null' } else { 'Out-Host' }   # na tela, a saida do winget nao aparece

# Instaladores grandes: ficam fora do GitHub (so no pen drive/Drive). Rodando pelo comando da internet,
# o arquivo que faltar e baixado da area de downloads do repositorio e so e usado se a impressao digital
# (SHA256) bater. Para trocar um deles: suba o novo arquivo no release "instaladores" e atualize o Sha256 aqui.
$Downloads = 'https://github.com/amarildo-gif/valory-instalador/releases/download/instaladores'
$ZipToken  = 'token\SafeNet Authentication Client_10.9.4482.0_X64_msi_en-US.zip'
$Grandes = @{
    'extras\OfficeSetup.exe'      = @{ Nome = 'OfficeSetup.exe';             Sha256 = '9920F51DA68870E39767B850F8112ED23DAB5BD3F3328EB9D23654F35311A284' }
    'extras\FSResizerSetup44.exe' = @{ Nome = 'FSResizerSetup44.exe';        Sha256 = '3D82794FF316CE7BFFB8B0C4ED6FA18BBE46840040473AEFFED68D0E4D44198A' }
    'extras\DWG trueView.exe'     = @{ Nome = 'DWG-TrueView.exe';            Sha256 = '7F3EE5470C41A0713A45A8AD12BE79239838B943F5E5742B222D1D560D721FCA' }
    $ZipToken                     = @{ Nome = 'SafeNet-10.9.4482.0-x64.zip'; Sha256 = '570FDC4058CC85AB2C4579B4563E97E60E9FCFFD271DE57E52927D08A203A460' }
    # TS-Sisreg vem do site da Tecsys. O link nao tem versao (eles trocam o arquivo no mesmo endereco), entao
    # nao da para fixar a impressao digital: o instalador confere que o MSI e da Tecsys antes de rodar.
    'extras\TS-Setup.zip' = @{ Url = 'https://www.tecsys.eng.br/downloads/TS-Setup.zip' }
    # RustDesk vem direto do GitHub oficial deles (Url), nao do nosso release
    'extras\rustdesk-1.5.3-x86_64.exe' = @{ Url = 'https://github.com/rustdesk/rustdesk/releases/download/1.5.3/rustdesk-1.5.3-x86_64.exe'; Sha256 = '523BA0EFBF62A21739961B62C7DAAFFB44D3DA86139C546B364FD4E1333ED249' }
}
# Caminho do arquivo do kit; se faltar e for um dos grandes, baixa e confere. $null = nao tem.
function Get-ArquivoKit($rel) {
    $f = Join-Path $Kit $rel
    if (Test-Path -LiteralPath $f) { return $f }
    $g = $Grandes[$rel]; if (-not $g) { return $null }
    New-Item -ItemType Directory -Force (Split-Path $f) | Out-Null
    $tmp = "$f.baixando"
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $url = if ($g.Url) { $g.Url } else { "$Downloads/$($g.Nome)" }
    $baixou = $false
    foreach ($tentativa in 1..3) {   # falha passageira de rede acontece (vista em 01/12 no site da Tecsys)
        try { (New-Object Net.WebClient).DownloadFile($url, $tmp); $baixou = $true; break } catch { Start-Sleep -Seconds 5 }
    }
    if (-not $baixou) { return $null }
    # arquivo trocado: nao usa. Sem Sha256 = link do fabricante sem versao no nome (confere de outro jeito, ex.: fabricante do MSI)
    if ($g.Sha256 -and (Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash -ne $g.Sha256) { return $null }
    Move-Item -LiteralPath $tmp -Destination $f -Force
    $f
}

# Tira do .zip o primeiro .msi que casa com o filtro (para a pasta TEMP). $null se nao achar.
function Expand-MsiDoZip($zip, $filtro) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($zip)
    try {
        $e = $z.Entries | Where-Object FullName -like $filtro | Select-Object -First 1
        if (-not $e) { return $null }
        $msi = Join-Path $env:TEMP $e.Name
        [IO.Compression.ZipFileExtensions]::ExtractToFile($e, $msi, $true)
        $msi
    } finally { $z.Dispose() }
}
# Uma propriedade do MSI (ex.: Manufacturer), lida sem instalar nada
function Get-MsiPropriedade($msi, $nome) {
    $wi = New-Object -ComObject WindowsInstaller.Installer
    $db = $wi.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $wi, @([string]$msi, 0))   # [string]: o COM recusa o texto "embrulhado" do PowerShell
    $v = $db.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $db, @("SELECT Value FROM Property WHERE Property='$nome'"))
    [void]$v.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $v, $null)
    $l = $v.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $v, $null)
    $valor = if ($l) { $l.GetType().InvokeMember('StringData', 'GetProperty', $null, $l, 1) }
    [void]$v.GetType().InvokeMember('Close', 'InvokeMethod', $null, $v, $null)
    foreach ($o in $l, $v, $db, $wi) { if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }   # solta o arquivo para o msiexec
    "$valor".Trim()
}

function Initialize-Winget {
    # computador novo: o winget pode ainda nao estar ativo
    if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
        Add-AppxPackage -RegisterByFamilyName -MainPackage Microsoft.DesktopAppInstaller_8wekyb3d8bbwe -ErrorAction SilentlyContinue
    }
    [bool](Get-Command winget -ErrorAction SilentlyContinue)
}

# Lista de "Adicionar ou remover programas". Ler leva 0,3 s, entao e lida UMA vez e guardada
# (antes eram 7 leituras seguidas, com a tela parada). -Atualizar le de novo.
$script:CacheProgramas = $null
function Get-ProgramasInstalados([switch]$Atualizar) {
    if ($Atualizar -or $null -eq $script:CacheProgramas) {
        $script:CacheProgramas = @(Get-ItemProperty HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*, HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*, HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\* -ErrorAction SilentlyContinue |
            Where-Object DisplayName | Select-Object DisplayName, UninstallString)
    }
    $script:CacheProgramas
}
function Test-Registro($padrao) { [bool](Get-ProgramasInstalados | Where-Object DisplayName -like $padrao) }
# Tarefa agendada pelo nome, do jeito rapido (o Get-ScheduledTask leva 2 s na primeira consulta). $null = nao existe.
function Get-Tarefa($nome) {
    try { $svc = New-Object -ComObject Schedule.Service; $svc.Connect(); $svc.GetFolder('\').GetTask($nome) } catch { $null }
}
# Roda um instalador e espera SO ele (o -Wait do Start-Process esperaria tambem o que ele deixa aberto,
# como o V da bandeja do complemento, e a instalacao travaria). Devolve o codigo de saida.
function Invoke-Processo($arquivo, $argumentos, [switch]$Oculto) {
    $o = @{ FilePath = $arquivo; PassThru = $true }
    if ($argumentos) { $o.ArgumentList = $argumentos }
    if ($Oculto) { $o.WindowStyle = 'Hidden' }
    $p = Start-Process @o
    $null = $p.Handle   # sem isso o ExitCode pode vir vazio
    $p.WaitForExit()
    $p.ExitCode
}
function Test-AppPath($exe) { Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$exe" }
function Test-Complemento { (Test-Path 'HKCU:\Software\Classes\valory-pasta') -and (Test-Path (Join-Path $env:LOCALAPPDATA 'Valory\abrir-pasta.vbs')) }

# Codigos dos pacotes do winget/Loja instalados (uma consulta so; usada pela tela)
function Get-IdsWinget {
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $f = Join-Path $env:TEMP 'valory-instalados.json'
    winget export -o $f --accept-source-agreements *> $null
    if (Test-Path $f) {
        (Get-Content $f -Raw -Encoding UTF8 | ConvertFrom-Json).Sources | ForEach-Object { $_.Packages } | ForEach-Object { [void]$set.Add($_.PackageIdentifier) }
    }
    , $set
}

# Nome do arquivo do item em extras\. ArquivoPadrao = nome com parte que muda (McAfee: o nome traz o codigo
# da conta e NAO pode ficar escrito aqui, no repositorio publico). $null = nao tem o arquivo.
function Get-NomeArquivo($it) {
    if (-not $it.ArquivoPadrao) { return $it.Arquivo }
    (Get-ChildItem -LiteralPath (Join-Path $Kit 'extras') -Filter $it.ArquivoPadrao -ErrorAction SilentlyContinue | Select-Object -First 1).Name
}

# McAfee instalada (menos o WebAdvisor, que e so do navegador). A marca diz que foi este instalador que pos a McAfee
# da assinatura; McAfee sem a marca e a de fabrica (ou de antes do instalador).
$MarcaMcAfee = Join-Path $env:ProgramData 'Valory\mcafee-assinatura.txt'
$ArqCodigoMcAfee = Join-Path $env:ProgramData 'Valory\mcafee-codigo.txt'   # gravado pelo Preparar Windows; apagado depois de usar

# McAfee pela internet: o arquivo (com o codigo da assinatura no nome) fica numa planilha privada da conta Google da
# Valory e o web app dos relatorios so entrega com o "codigo da Valory". Devolve 'ok' | 'codigo' | 'aguarde' | 'rede'.
function Send-AcaoMcAfee($dados) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $dados.chave = 'valory-pcs-1'
    Invoke-RestMethod -Uri $UrlRelatorio -Method Post -Body ([Text.Encoding]::UTF8.GetBytes(($dados | ConvertTo-Json -Compress))) -ContentType 'application/json; charset=utf-8' -TimeoutSec 120
}
function Test-CodigoMcAfee([string]$codigo) {
    try { $r = Send-AcaoMcAfee @{ acao = 'mcafee-verificar'; codigo = "$codigo" }; if ($r.ok) { 'ok' } else { "$($r.erro)" } } catch { 'rede' }
}
# Baixa para extras\ e so devolve o caminho se a assinatura digital for da McAfee
function Get-McAfeeDaValory([string]$codigo) {
    try {
        $sb = New-Object Text.StringBuilder; $nome = $null; $partes = 1
        for ($p = 0; $p -lt $partes; $p++) {
            $r = $null
            foreach ($tentativa in 1..3) {   # o Google as vezes falha num pedaco: tenta de novo
                try { $r = Send-AcaoMcAfee @{ acao = 'mcafee-parte'; codigo = "$codigo"; parte = $p } } catch { $r = $null }
                if ($r.ok -or $r.erro -in 'codigo', 'aguarde') { break }
                Start-Sleep -Seconds 3
            }
            if (-not $r.ok) { return $null }
            $nome = "$($r.nome)"; $partes = [int]$r.partes; [void]$sb.Append("$($r.dados)")
        }
        if ($nome -notmatch '^McAfee_Installer[\w\-]*\.exe$') { return $null }   # nome esperado, sem caminho
        $f = Join-Path $Kit "extras\$nome"
        New-Item -ItemType Directory -Force (Split-Path $f) | Out-Null
        [IO.File]::WriteAllBytes($f, [Convert]::FromBase64String($sb.ToString()))
        $s = Get-AuthenticodeSignature -LiteralPath $f
        if ($s.Status -ne 'Valid' -or $s.SignerCertificate.Subject -notlike '*McAfee*') { Remove-Item -LiteralPath $f -Force; return $null }
        $f
    } catch { $null }
}
# -Guardada: usa a lista ja lida (para a tela); sem isso le de novo (durante a instalacao a lista muda)
function Get-McAfeeInstalada([switch]$Guardada) {
    Get-ProgramasInstalados -Atualizar:(-not $Guardada) |
        Where-Object { $_.DisplayName -like 'McAfee*' -and $_.DisplayName -notlike '*WebAdvisor*' -and $_.UninstallString }
}
# O instalador (e o desinstalador) da McAfee continua trabalhando depois que a primeira janela fecha: espera a McAfee
# aparecer ($true) ou sumir ($false) da lista de programas. Para de esperar se ninguem da McAfee estiver trabalhando
# ha 1 minuto (a pessoa cancelou). -SoJanela: so conta programa da McAfee com janela aberta (na desinstalacao os
# servicos dela ficam rodando ate o fim). $EsperaMcAfeeMin troca o limite (testes).
function Wait-McAfee([bool]$instalada, [switch]$SoJanela, [int]$Minutos = 25) {
    if ($EsperaMcAfeeMin) { $Minutos = $EsperaMcAfeeMin }
    $ate = (Get-Date).AddMinutes($Minutos); $parado = 0
    while ((Get-Date) -lt $ate) {
        if ([bool](Get-McAfeeInstalada) -eq $instalada) { return $true }
        $vivos = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
            $c = try { $_.Company } catch { '' }
            ($c -like '*McAfee*' -or $_.ProcessName -like 'McAfee*' -or $_.ProcessName -like 'mc-*') -and (-not $SoJanela -or $_.MainWindowHandle -ne 0)
        })
        if ($vivos) { $parado = 0 } else { $parado++; if ($parado -ge 6) { break } }
        Start-Sleep -Seconds 10
    }
    [bool](Get-McAfeeInstalada) -eq $instalada
}

# ---- Ajustes do Windows ----
# Grava um valor no registro criando a chave SO se ela nao existir (New-Item -Force numa chave que existe apaga o que ha nela)
function Set-Reg($chave, $nome, $valor, $tipo) {
    if (-not (Test-Path -LiteralPath $chave)) { New-Item -Path $chave -Force -ErrorAction SilentlyContinue | Out-Null }
    Set-ItemProperty -LiteralPath $chave -Name $nome -Value $valor -Type $tipo -ErrorAction SilentlyContinue
}
# Plano de fundo do usuario atual, no estilo "preencher". Devolve se o Windows aceitou.
function Set-PlanoDeFundo($arquivo) {
    Set-Reg 'HKCU:\Control Panel\Desktop' 'WallpaperStyle' '10' 'String'
    Set-Reg 'HKCU:\Control Panel\Desktop' 'TileWallpaper' '0' 'String'
    if (-not ('Valory.Fundo' -as [type])) {
        Add-Type -Namespace Valory -Name Fundo -MemberDefinition '[DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)] public static extern bool SystemParametersInfo(int acao, int p, string arquivo, int flags);'
    }
    [Valory.Fundo]::SystemParametersInfo(20, 0, $arquivo, 3)
}
function Test-OneDriveDesligado { (Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive' -ErrorAction SilentlyContinue).DisableFileSyncNGSC -eq 1 }
# Alguem neste computador usa o OneDrive? (pasta do OneDrive com arquivos, ou Area de Trabalho/Documentos/Imagens dentro dele).
# Nesse caso NAO se desliga: arquivo que so existe na nuvem ficaria inacessivel.
function Test-OneDriveEmUso {
    foreach ($p in 'Desktop', 'MyDocuments', 'MyPictures') { if ([Environment]::GetFolderPath($p) -like '*\OneDrive*') { return $true } }
    foreach ($u in Get-ChildItem -LiteralPath (Split-Path $env:USERPROFILE) -Directory -ErrorAction SilentlyContinue) {
        foreach ($o in Get-ChildItem -LiteralPath $u.FullName -Directory -Filter 'OneDrive*' -ErrorAction SilentlyContinue) {
            if (Get-ChildItem -LiteralPath $o.FullName -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne 'desktop.ini' } | Select-Object -First 1) { return $true }
        }
    }
    $false
}
# Desliga sem desinstalar. Para ligar de novo: apagar o valor DisableFileSyncNGSC em
# HKLM\SOFTWARE\Policies\Microsoft\Windows\OneDrive e abrir o OneDrive pelo menu Iniciar.
function Set-OneDriveDesligado {
    Get-Process OneDrive -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Set-Reg 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OneDrive' 'DisableFileSyncNGSC' 1 'DWord'   # computador todo: nao sincroniza nem abre sozinho
    # usuario atual: fora da inicializacao (igual ao "Desabilitar" do Gerenciador de Tarefas) e fora da lateral do Explorer
    if ((Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).OneDrive) {
        Set-Reg 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run' 'OneDrive' ([byte[]](3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)) 'Binary'
    }
    foreach ($c in 'HKCU:\Software\Classes\CLSID\{018D5C66-4533-4307-9B53-224DE2ED1FE6}', 'HKCU:\Software\Classes\Wow6432Node\CLSID\{018D5C66-4533-4307-9B53-224DE2ED1FE6}') {
        Set-Reg $c 'System.IsPinnedToNameSpaceTree' 0 'DWord'
    }
}
# Tarefas do Driver Booster que abrem avisos e propaganda. A "SkipUAC" fica: e so o atalho que abre sem pedir administrador.
function Get-TarefasDriverBooster {
    try {
        $svc = New-Object -ComObject Schedule.Service; $svc.Connect()
        @($svc.GetFolder('\').GetTasks(1) | Where-Object { $_.Name -match '^Driver Booster (Scheduler|Update)$|^IObit ' })
    } catch { @() }
}
function New-AtalhoInstalador($pasta = [Environment]::GetFolderPath('CommonDesktopDirectory')) {
    $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $pasta 'Instalador Valory.lnk'))
    $lnk.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    $lnk.Arguments = '-NoProfile -ExecutionPolicy Bypass -Command "irm https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/iniciar.ps1 | iex"'
    $lnk.IconLocation = (Join-Path $env:ProgramData 'Valory\valory.ico') + ',0'
    $lnk.WindowStyle = 7
    $lnk.Description = 'Abre o Instalador Valory (baixa sempre a versao mais nova)'
    $lnk.Save()
}

# VPN: o app do WireGuard so deixa administrador ligar. Por isso o tunel vira um servico que quem entra no Windows pode
# ligar e desligar (so esse), pelos atalhos "Ligar VPN" / "Desligar VPN" / "Status VPN" (vpn.ps1 mostra o resultado).
function Get-SdVpn { (@(sc.exe sdshow $Vpn.Servico) | Where-Object { $_ }) -join '' }
function Test-AcessoVpn { (Get-SdVpn).Contains($AceVpn) }
function Set-AcessoVpn {   # $true = permissao dada e atalhos prontos
    $sd = Get-SdVpn
    if (-not $sd.Contains($AceVpn)) {
        $novo = if ($sd.Contains('S:')) { $sd.Replace('S:', "${AceVpn}S:") } else { $sd + $AceVpn }
        sc.exe sdset $Vpn.Servico $novo | Out-Null
    }
    $pasta = Join-Path $env:ProgramData 'Valory'
    New-Item -ItemType Directory -Force $pasta | Out-Null
    Copy-Item -LiteralPath (Join-Path $Kit 'vpn.ps1') -Destination $pasta -Force
    $w = New-Object -ComObject WScript.Shell
    foreach ($a in 'Ligar', 'Desligar', 'Status') {
        $l = $w.CreateShortcut((Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) "$a VPN.lnk"))
        $l.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
        $l.Arguments = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$pasta\vpn.ps1`" -Acao $a"
        $l.IconLocation = (Join-Path $Vpn.Pasta 'wireguard.exe') + ',0'
        $l.Save()
    }
    Test-AcessoVpn
}
function Test-EnderecoVpn { (Test-Path -LiteralPath $MarcaVpn) -and ("$(Get-Content -LiteralPath $MarcaVpn -TotalCount 1)".Trim() -eq $Vpn.Endpoint) }
function Set-MarcaVpn { New-Item -ItemType Directory -Force (Split-Path $MarcaVpn) | Out-Null; Set-Content -LiteralPath $MarcaVpn -Value $Vpn.Endpoint }
# A configuracao protegida (.dpapi) pertence so ao SISTEMA: nem o administrador apaga ou renomeia ("Acesso negado").
# Entao o administrador assume a posse antes de mover. Devolve se o arquivo saiu do lugar.
function Move-ConfigVpn([string]$de, [string]$para) {
    if (-not (Test-Path -LiteralPath $de)) { return $true }
    takeown.exe /f $de /a 2>&1 | Out-Null
    icacls.exe $de /grant '*S-1-5-32-544:F' 2>&1 | Out-Null
    Remove-Item -LiteralPath $para -Force -ErrorAction SilentlyContinue
    Move-Item -LiteralPath $de -Destination $para -Force -ErrorAction SilentlyContinue
    -not (Test-Path -LiteralPath $de)
}
# Tunel que ja existe apontando para o endereco antigo: troca SO o endereco. A chave e o numero 10.66.66.N continuam os
# mesmos (o cadastro no balanceador segue valendo) e o servico nao e recriado (permissao e atalhos ficam como estao).
# A configuracao guardada so o WireGuard abre; entao liga o tunel um instante, le dele a chave e o numero, desliga e
# grava a configuracao nova. A antiga fica guardada ate a nova estar pronta: se algo falhar, volta como estava.
function Repair-EnderecoVpn {   # devolve '' se deu certo, ou o motivo da falha
    $wg = Join-Path $Vpn.Pasta 'wg.exe'
    $dir = Join-Path $Vpn.Pasta 'Data\Configurations'; $conf = Join-Path $dir 'Valory.conf'; $dpapi = "$conf.dpapi"; $velha = "$dpapi.antiga"
    if (-not (Test-Path -LiteralPath $wg) -or -not (Test-Path -LiteralPath $dpapi)) { return 'não achei a configuração da VPN deste computador' }
    $estava = (Get-Service $Vpn.Servico).Status -eq 'Running'
    $priv = ''; $end = ''
    try {
        if (-not $estava) { Start-Service $Vpn.Servico -ErrorAction Stop }
        [void](Wait-Ate { (Get-Service $Vpn.Servico).Status -eq 'Running' } 30)
        [void](Wait-Ate { [bool](Get-NetIPAddress -InterfaceAlias 'Valory' -AddressFamily IPv4 -ErrorAction SilentlyContinue) } 15)
        $priv = "$(& $wg show Valory private-key)".Trim()
        $end = "$(@(Get-NetIPAddress -InterfaceAlias 'Valory' -AddressFamily IPv4 -ErrorAction SilentlyContinue)[0].IPAddress)"
    } catch { }
    Stop-Service $Vpn.Servico -Force -ErrorAction SilentlyContinue
    if (-not (Wait-Ate { (Get-Service $Vpn.Servico).Status -eq 'Stopped' } 30)) { return 'a VPN não desligou; reinicie o computador e rode de novo' }
    if ($priv -notmatch '^[A-Za-z0-9+/]{43}=$' -or $end -notmatch '^10\.66\.66\.\d{1,3}$') { return 'não consegui ler a chave e o número da VPN deste computador' }
    Remove-Item -LiteralPath $conf -Force -ErrorAction SilentlyContinue   # sobra aberta de tentativa anterior
    if (-not (Move-ConfigVpn $dpapi $velha)) { return 'o Windows não deixou trocar a configuração antiga da VPN' }
    if (-not (Get-Service WireGuardManager -ErrorAction SilentlyContinue)) { Start-Process (Join-Path $Vpn.Pasta 'wireguard.exe') '/installmanagerservice'; [void](Wait-Ate { (Get-Service WireGuardManager -ErrorAction SilentlyContinue).Status -eq 'Running' } 30) }
    [IO.File]::WriteAllText($conf, "[Interface]`r`nPrivateKey = $priv`r`nAddress = $end/32`r`nDNS = 1.1.1.1`r`n`r`n[Peer]`r`nPublicKey = $($Vpn.ChaveServidor)`r`nEndpoint = $($Vpn.Endpoint)`r`nAllowedIPs = 0.0.0.0/0, ::/0`r`nPersistentKeepalive = 25`r`n")
    $priv = $null
    if (-not (Wait-Ate { Test-Path -LiteralPath $dpapi } 25)) {
        Restart-Service WireGuardManager -Force -ErrorAction SilentlyContinue   # ao abrir ele confere a pasta
        if (-not (Wait-Ate { Test-Path -LiteralPath $dpapi } 25)) {
            Remove-Item -LiteralPath $conf -Force -ErrorAction SilentlyContinue   # a chave privada nao fica aberta no disco
            [void](Move-ConfigVpn $velha $dpapi)
            return 'o WireGuard não protegeu a configuração nova (a antiga foi mantida)'
        }
    }
    Remove-Item -LiteralPath $velha -Force -ErrorAction SilentlyContinue
    Set-MarcaVpn
    if ($estava) { Start-Service $Vpn.Servico -ErrorAction SilentlyContinue }
    ''
}
function Wait-Ate([scriptblock]$cond, [int]$segundos) {
    $ate = (Get-Date).AddSeconds($segundos)
    while (-not (& $cond) -and (Get-Date) -lt $ate) { Start-Sleep -Seconds 2 }
    [bool](& $cond)
}

# Item que so instala pelo pen drive/Drive e cujo arquivo nao esta aqui (ex.: Nitro pela internet)
function Test-SoPenDrive($it) {
    if ($it.Tipo -ne 'extra') { return $false }
    $nome = Get-NomeArquivo $it
    -not ($nome -and ((Test-Path -LiteralPath (Join-Path $Kit "extras\$nome")) -or $Grandes["extras\$nome"]))
}

# Ja esta instalado? (rapido; para winget/Loja precisa da lista do Get-IdsWinget)
function Test-JaInstalado($it, $ids) {
    switch ($it.Tipo) {
        { $_ -in 'winget', 'loja' } { if (-not $ids) { return $false }; foreach ($id in @($it.Id)) { if (-not $ids.Contains($id)) { return $false } }; return $true }
        'extra'       { if ($it.AppPath) { return (Test-AppPath $it.AppPath) }; return (Test-Registro $it.Detecta) }
        'msizip'      { return (Test-Registro $it.Detecta) }
        'mcafee'      { return [bool](Get-McAfeeInstalada -Guardada) -and (Test-Path -LiteralPath $MarcaMcAfee) }
        'token'       { return (Test-Registro 'SafeNet Authentication Client*') }
        'complemento' { return (Test-Complemento) }
        'tarefa'      { return [bool](Get-Tarefa $NomeTarefa) }
        'limpeza'     { return [bool](Get-Tarefa $NomeLimpeza) -and (Test-Path -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'Limpeza do computador.lnk')) }
        'perfil'      {
            $a = Join-Path $env:ProgramData 'Valory\perfil.ps1'; $k = Join-Path $Kit 'perfil.ps1'
            if (-not (Test-Path -LiteralPath $a)) { return $false }
            if ((Test-Path -LiteralPath $k) -and (Get-FileHash -LiteralPath $a).Hash -ne (Get-FileHash -LiteralPath $k).Hash) { return $false }   # versao nova: grava de novo
            return ((Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).ValoryPerfil -eq $ComandoPerfil) -and
                ((Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OOBE' -ErrorAction SilentlyContinue).DisablePrivacyExperience -eq 1)
        }
        'suporte'     { return [bool](Get-Service RustDesk -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'Suporte Valory.lnk')) -and (Test-Path -LiteralPath (Join-Path $env:ProgramData 'Valory\suporte.ico')) }
        'fundo'       { return ("$((Get-ItemProperty 'HKCU:\Control Panel\Desktop' -ErrorAction SilentlyContinue).Wallpaper)" -like "$PastaFundos\*") }
        'onedrive'    { return [bool](Test-OneDriveDesligado) }
        'dbquieto'    { $t = @(Get-TarefasDriverBooster); return ($t.Count -gt 0 -and -not ($t | Where-Object { $_.Enabled })) }
        'atalho'      { return (Test-Path -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'Instalador Valory.lnk')) }
        'vpn'         { return [bool](Get-Service $Vpn.Servico -ErrorAction SilentlyContinue) -and (Test-AcessoVpn) -and (Test-Path -LiteralPath (Join-Path ([Environment]::GetFolderPath('CommonDesktopDirectory')) 'Ligar VPN.lnk')) -and (Test-EnderecoVpn) }
    }
    $false
}

# Situacao de todos os itens de uma vez, para a tela. Roda em SEGUNDO PLANO (antes era feito na propria tela e ela
# ficava parada uns 6 segundos). Devolve o que ja esta instalado, o que so vem pelo pen drive e a situacao da McAfee.
function Get-SituacaoItens {
    $temWinget = Initialize-Winget
    $ids = if ($temWinget) { Get-IdsWinget }
    [void](Get-ProgramasInstalados -Atualizar)
    $itens = @{}
    foreach ($it in $Catalogo) { $itens[$it.Nome] = @{ Instalado = [bool](Test-JaInstalado $it $ids); SoPenDrive = [bool](Test-SoPenDrive $it) } }
    $mc = $Catalogo | Where-Object Tipo -eq 'mcafee' | Select-Object -First 1
    @{
        Winget        = $temWinget
        Itens         = $itens
        McAfeeAntiga  = [bool](Get-McAfeeInstalada -Guardada) -and -not (Test-Path -LiteralPath $MarcaMcAfee)   # de fabrica ou de outra conta
        PrecisaCodigo = [bool]$mc -and -not (Get-NomeArquivo $mc) -and -not (Test-Path -LiteralPath $ArqCodigoMcAfee) -and -not $itens[$mc.Nome].Instalado
    }
}

# Modo teste: confere se da para instalar, sem instalar. Devolve $null (ok) ou o motivo.
function Test-Item($it) {
    switch ($it.Tipo) {
        { $_ -in 'winget', 'loja' } {
            $fonte = if ($it.Tipo -eq 'loja') { 'msstore' } else { 'winget' }
            foreach ($id in @($it.Id)) {
                winget show --id $id -e --source $fonte --accept-source-agreements *> $null
                if ($LASTEXITCODE -ne 0) { return "$id nao encontrado" }
                if ($it.Reserva) {
                    winget show --id $id -e --version $it.Reserva --source $fonte --accept-source-agreements *> $null
                    if ($LASTEXITCODE -ne 0) { return "$id versao $($it.Reserva) nao encontrada" }
                }
            }
        }
        { $_ -in 'extra', 'msizip', 'mcafee' } {
            $nome = Get-NomeArquivo $it
            if (-not $nome) { return "falta extras\$($it.ArquivoPadrao) (so no pen drive/Drive)" }
            $rel = "extras\$nome"
            if (-not (Test-Path -LiteralPath (Join-Path $Kit $rel)) -and -not $Grandes[$rel]) { return "falta $rel" }
        }
        'token' {
            $zip = Get-ChildItem "$Kit\token\*.zip" -ErrorAction SilentlyContinue | Select-Object -First 1
            if (-not $zip) { if ($Grandes[$ZipToken]) { return $null }; return 'falta o .zip na pasta token' }   # baixa na hora
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $z = [IO.Compression.ZipFile]::OpenRead($zip.FullName)
            $tem = [bool]($z.Entries | Where-Object FullName -like '*/Msi/x64/*.msi'); $z.Dispose()
            if (-not $tem) { return 'MSI x64 nao encontrado no .zip' }
        }
        'complemento' {
            $f = Join-Path $Kit 'extras\valory-abrir-pasta.zip'
            if (-not (Test-Path -LiteralPath $f)) { return 'falta extras\valory-abrir-pasta.zip' }
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $z = [IO.Compression.ZipFile]::OpenRead($f); $tem = [bool]$z.GetEntry('Valory-abrir-pasta/instalar-abrir-pasta.cmd'); $z.Dispose()
            if (-not $tem) { return 'instalador nao encontrado no .zip' }
        }
        'tarefa' { if (-not (Test-Path -LiteralPath (Join-Path $Kit 'atualizar.ps1'))) { return 'falta o atualizar.ps1' } }
        'limpeza' { foreach ($f in 'limpeza.bat', 'limpeza.ico') { if (-not (Test-Path -LiteralPath (Join-Path $Kit "extras\$f"))) { return "falta extras\$f" } } }
        'fundo'   { foreach ($n in 1..4) { if (-not (Test-Path -LiteralPath (Join-Path $Kit "fundos\valory-$n.jpg"))) { return "falta fundos\valory-$n.jpg" } } }
        'atalho'  { if (-not (Test-Path -LiteralPath (Join-Path $Kit 'icones\valory.ico'))) { return 'falta icones\valory.ico' } }
        'perfil'  { if (-not (Test-Path -LiteralPath (Join-Path $Kit 'perfil.ps1'))) { return 'falta o perfil.ps1' } }
        'vpn'     {
            if (-not (Test-Path -LiteralPath (Join-Path $Kit 'vpn.ps1'))) { return 'falta o vpn.ps1' }
            winget show --id WireGuard.WireGuard -e --source winget --accept-source-agreements *> $null
            if ($LASTEXITCODE -ne 0) { return 'WireGuard.WireGuard nao encontrado' }
        }
        'suporte' {
            if (-not (Test-Path -LiteralPath (Join-Path $Kit 'icones\suporte.ico'))) { return 'falta icones\suporte.ico' }
            $rel = "extras\$($it.Arquivo)"
            if (-not (Test-Path -LiteralPath (Join-Path $Kit $rel)) -and -not $Grandes[$rel]) { return "falta $rel" }
        }
    }
    $null
}

# Instala um item. Devolve @{ Estado = ok|tinha|pulado|falhou; Detalhe; Reiniciar; Pendente }
function Invoke-Item($it) {
    $r = @{ Estado = 'tinha'; Detalhe = ''; Reiniciar = $false; Pendente = $null }
    $script:CacheProgramas = $null   # durante a instalacao a lista de programas muda: le de novo
    switch ($it.Tipo) {
        { $_ -in 'winget', 'loja' } {
            $fonte = if ($it.Tipo -eq 'loja') { 'msstore' } else { 'winget' }
            $erros = @(); $instalou = $false
            foreach ($id in @($it.Id)) {
                winget list --id $id -e --source $fonte --accept-source-agreements *> $null
                if ($LASTEXITCODE -eq 0) { continue }
                if ($it.PrecisaOutlook -and -not (Test-AppPath 'OUTLOOK.EXE')) {
                    $r.Estado = 'pulado'; $r.Detalhe = 'precisa do Office instalado antes'
                    $r.Pendente = "$($it.Nome): instale o Office e rode o instalador de novo"
                    return $r
                }
                $mais = @(); if ($it.SemDependencias) { $mais += '--skip-dependencies' }
                winget install --id $id -e @mais --source $fonte --silent --accept-package-agreements --accept-source-agreements | & $Saida
                $c = $LASTEXITCODE
                if ($c -ne 0 -and $JaTinha -notcontains $c -and $Reiniciar -notcontains $c -and $it.Reserva) {
                    "a versao mais nova falhou; instalando a versao reserva $($it.Reserva)" | & $Saida
                    winget install --id $id -e @mais --version $it.Reserva --source $fonte --silent --accept-package-agreements --accept-source-agreements | & $Saida
                    $c = $LASTEXITCODE
                }
                if ($c -eq 0) { $instalou = $true }
                elseif ($Reiniciar -contains $c) { $instalou = $true; $r.Reiniciar = $true }
                elseif ($JaTinha -notcontains $c) { $erros += "$id (codigo $c)" }
            }
            if ($erros) { $r.Estado = 'falhou'; $r.Detalhe = $erros -join ', ' } elseif ($instalou) { $r.Estado = 'ok' }
        }
        'extra' {
            if (Test-JaInstalado $it) { return $r }
            $nome = Get-NomeArquivo $it
            $f = if ($nome) { Get-ArquivoKit "extras\$nome" }
            if (-not $f -and (-not $nome -or -not $Grandes["extras\$nome"])) {   # so existe no pen drive/Drive (hoje: Nitro e McAfee)
                $r.Estado = 'pulado'; $r.Detalhe = 'só pelo pen drive'
                $r.Pendente = "$($it.Nome): instale pelo pen drive ou pela pasta Instaladores do Drive"
                return $r
            }
            if (-not $f) { $r.Estado = 'falhou'; $r.Detalhe = "falta o arquivo extras\$nome (ou o download falhou)"; return $r }
            $c = Invoke-Processo $f $it.Argumentos
            if ($it.AppPath) {
                # Office: o instalador pode sair antes de registrar o Word/Outlook; espera ate 15 min
                $ate = (Get-Date).AddMinutes(15)
                while (-not (Test-AppPath $it.AppPath) -and (Get-Date) -lt $ate) { Start-Sleep -Seconds 10 }
            }
            if (0, 3010, 1641 -contains $c) { $r.Estado = 'ok'; $r.Reiniciar = $c -ne 0; $r.Pendente = $it.Pendente }
            else { $r.Estado = 'falhou'; $r.Detalhe = "codigo $c" }
        }
        'token' {
            # Pelo winget o MSI falhou com codigo 2; aqui o msiexec e chamado direto, com log.
            if (Test-JaInstalado $it) { return $r }
            $zip = (Get-ChildItem "$Kit\token\*.zip" -ErrorAction SilentlyContinue | Select-Object -First 1).FullName
            if (-not $zip) { $zip = Get-ArquivoKit $ZipToken }
            if (-not $zip) { $r.Estado = 'falhou'; $r.Detalhe = 'falta o .zip na pasta token (ou o download falhou)'; return $r }
            $msi = Expand-MsiDoZip $zip '*/Msi/x64/*.msi'
            if (-not $msi) { $r.Estado = 'falhou'; $r.Detalhe = 'MSI x64 nao encontrado no .zip'; return $r }
            $log = Join-Path ([Environment]::GetFolderPath('Desktop')) 'instalacao-token.log'
            $c = Invoke-Processo 'msiexec.exe' "/i `"$msi`" /qn /norestart /l*v `"$log`""
            if (0, 3010, 1641 -contains $c) { $r.Estado = 'ok'; $r.Reiniciar = $true }
            else { $r.Estado = 'falhou'; $r.Detalhe = "codigo $c; mande o instalacao-token.log da Area de Trabalho" }
        }
        'mcafee' {
            $antigas = @(Get-McAfeeInstalada)
            if ($antigas -and (Test-Path -LiteralPath $MarcaMcAfee)) { return $r }   # ja e a da assinatura
            if ($antigas) {
                # Tira a McAfee que ja esta la (sem a marca = de fabrica ou de conta errada) no computador novo
                # (Preparar Windows), pelo "INSTALAR MCAFEE.bat" ou quando o codigo da Valory foi digitado no app
                # (a pessoa quer a da assinatura; se a antiga ja fosse a certa, so e reinstalada).
                # Rodando a mao sem codigo, nao mexe.
                if (-not $env:VALORY_MODO -and $env:VALORY_TROCAR_MCAFEE -ne '1' -and -not $CodigoMcAfee) {
                    $r.Pendente = 'McAfee: se a deste computador não for a da assinatura paga, abra o instalador de novo e digite o código da McAfee (ele troca)'
                    return $r
                }
                foreach ($a in $antigas) {   # abre o desinstalador da propria McAfee (pede cliques)
                    if (-not (Get-McAfeeInstalada | Where-Object DisplayName -eq $a.DisplayName)) { continue }   # ja saiu junto com outra
                    $u = "$($a.UninstallString)".Trim()
                    if ($u -match '^"([^"]+)"\s*(.*)$') { $exe = $Matches[1]; $arg = $Matches[2] } elseif ($u -match '^(.+?\.exe)\s*(.*)$') { $exe = $Matches[1]; $arg = $Matches[2] } else { $exe = $u; $arg = '' }
                    try { [void](Invoke-Processo $exe $arg) } catch { }
                }
                [void](Wait-McAfee $false -SoJanela -Minutos 15)   # o desinstalador continua depois que a 1a janela fecha
                $r.Estado = 'pulado'; $r.Detalhe = 'McAfee antiga removida; falta reiniciar'; $r.Reiniciar = $true
                # o codigo digitado fica guardado ate a McAfee da assinatura entrar (na proxima rodada nao precisa digitar)
                if ($CodigoMcAfee) { try { New-Item -ItemType Directory -Force (Split-Path $ArqCodigoMcAfee) | Out-Null; Set-Content -LiteralPath $ArqCodigoMcAfee -Value "$CodigoMcAfee" } catch { } }
                $r.Pendente = if (Get-McAfeeInstalada) { 'McAfee antiga: termine de desinstalar em Configurações > Aplicativos, reinicie e rode o instalador de novo' }
                              else { 'McAfee: reinicie e rode o instalador de novo para instalar a da assinatura paga (o código já ficou guardado)' }
                return $r
            }
            $nome = Get-NomeArquivo $it
            $f = if ($nome) { Get-ArquivoKit "extras\$nome" }
            $baixado = $false
            if (-not $f) {   # pela internet: baixa com o codigo da Valory (digitado na tela ou gravado pelo Preparar)
                $cod = if ($CodigoMcAfee) { "$CodigoMcAfee" } elseif (Test-Path -LiteralPath $ArqCodigoMcAfee) { "$(Get-Content -LiteralPath $ArqCodigoMcAfee -TotalCount 1)".Trim() }
                if ($cod) { $f = Get-McAfeeDaValory $cod; $baixado = [bool]$f }
                if (-not $f) {
                    $r.Estado = 'pulado'; $r.Detalhe = $(if ($cod) { 'código da Valory errado ou sem internet' } else { 'faltou o código da Valory' })
                    $r.Pendente = 'McAfee: rode o instalador de novo digitando o código da McAfee da Valory (ou use o INSTALAR MCAFEE.bat do pen drive)'
                    return $r
                }
            }
            $c = Invoke-Processo $f
            # O instalador da McAfee fecha a 1a janela e continua por conta propria: espera ela aparecer instalada
            # (em 01/12 o app conferiu cedo demais e nao gravou a marca).
            $instalou = Wait-McAfee $true
            # o arquivo baixado tem o codigo da assinatura no nome: nao fica no computador
            if ($baixado) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
            if ($instalou) {
                New-Item -ItemType Directory -Force (Split-Path $MarcaMcAfee) | Out-Null
                "Instalada pelo instalador Valory em $(Get-Date -Format 'dd/MM/yyyy HH:mm') (arquivo da assinatura)" | Set-Content -LiteralPath $MarcaMcAfee
                Remove-Item -LiteralPath $ArqCodigoMcAfee -Force -ErrorAction SilentlyContinue   # o codigo nao fica no PC
                $r.Estado = 'ok'
            } else { $r.Estado = 'falhou'; $r.Detalhe = "a instalação da McAfee não terminou (cancelada? código $c). Rode de novo" }
        }
        'msizip' {
            # .zip com um .msi dentro (ex.: TS-Sisreg, do site da Tecsys): instala sem cliques, so se o MSI for do fabricante certo
            if (Test-JaInstalado $it) { return $r }
            $zip = Get-ArquivoKit "extras\$($it.Arquivo)"
            if (-not $zip) { $r.Estado = 'falhou'; $r.Detalhe = "nao consegui baixar extras\$($it.Arquivo)"; return $r }
            $msi = Expand-MsiDoZip $zip '*.msi'
            if (-not $msi) { $r.Estado = 'falhou'; $r.Detalhe = 'nao achei o .msi dentro do .zip'; return $r }
            $fab = Get-MsiPropriedade $msi 'Manufacturer'
            if ($fab -ne $it.Fabricante) { $r.Estado = 'falhou'; $r.Detalhe = "o instalador nao e da $($it.Fabricante) (veio: $fab)"; return $r }
            $log = Join-Path $env:TEMP "instalacao-$($it.Icone).log"
            $c = Invoke-Processo 'msiexec.exe' "/i `"$msi`" /qn /norestart /l*v `"$log`""
            if (0, 3010, 1641 -contains $c) { $r.Estado = 'ok'; $r.Reiniciar = $c -ne 0; $r.Pendente = $it.Pendente }
            else { $r.Estado = 'falhou'; $r.Detalhe = "codigo $c (log: $log)" }
        }
        'complemento' {
            # Copia da pasta utilitario do dashboard (la o arquivo pede login).
            # So para o usuario atual. O .cmd dele termina com "pause"; o "<nul" pula a pausa.
            if (Test-Complemento) { return $r }
            $tmp = Join-Path $env:TEMP 'valory-abrir-pasta'
            Expand-Archive -LiteralPath (Join-Path $Kit 'extras\valory-abrir-pasta.zip') -DestinationPath $tmp -Force
            $cmd = Join-Path $tmp 'Valory-abrir-pasta\instalar-abrir-pasta.cmd'
            [void](Invoke-Processo 'cmd.exe' "/c `"`"$cmd`" <nul`"" -Oculto)
            if (Test-Complemento) { $r.Estado = 'ok'; $r.Pendente = 'Chrome: na primeira vez que abrir uma pasta pelo dashboard, marque "Sempre permitir"' }
            else { $r.Estado = 'falhou'; $r.Detalhe = 'o atalho valory-pasta:// nao foi registrado' }
        }
        'tarefa' {
            # Toda segunda 12h (se o PC estiver desligado, roda quando ligar). Detalhes no atualizar.ps1.
            $pasta = Join-Path $env:ProgramData 'Valory'
            New-Item -ItemType Directory -Force $pasta | Out-Null
            Copy-Item -LiteralPath (Join-Path $Kit 'atualizar.ps1'), (Join-Path $Kit 'relatorio.ps1') -Destination $pasta -Force
            $existia = [bool](Get-ScheduledTask -TaskName $NomeTarefa -ErrorAction SilentlyContinue)
            # conhost --headless: roda sem abrir janela (o Terminal do Windows 11 ignora o -WindowStyle Hidden)
            $acao   = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$pasta\atualizar.ps1`""
            $quando = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At '12:00'
            $quem   = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Highest
            $regras = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 2)
            try {
                Register-ScheduledTask -TaskName $NomeTarefa -Action $acao -Trigger $quando -Principal $quem -Settings $regras -Force -ErrorAction Stop | Out-Null
                if (-not $existia) { $r.Estado = 'ok' }
            } catch { $r.Estado = 'falhou'; $r.Detalhe = $_.Exception.Message }
        }
        'limpeza' {
            # A cada 3 dias 12:30, a partir de amanha (se o PC estiver desligado, roda quando ligar), sem janela.
            # E o atalho "Limpeza do computador" na Area de Trabalho, com o icone proprio (vassoura da Valory).
            $pasta = Join-Path $env:ProgramData 'Valory'
            New-Item -ItemType Directory -Force $pasta | Out-Null
            $bat = Join-Path $pasta 'limpeza.bat'
            Copy-Item -LiteralPath (Join-Path $Kit 'extras\limpeza.bat') -Destination $bat -Force
            Copy-Item -LiteralPath (Join-Path $Kit 'extras\limpeza.ico') -Destination $pasta -Force
            $existia = [bool](Get-ScheduledTask -TaskName $NomeLimpeza -ErrorAction SilentlyContinue)
            $acao   = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless cmd.exe /c `"`"$bat`" /auto`""
            $quando = New-ScheduledTaskTrigger -Daily -DaysInterval 3 -At ((Get-Date).Date.AddDays(1).AddHours(12.5))
            $quem   = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Highest
            $regras = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 1)
            try {
                Register-ScheduledTask -TaskName $NomeLimpeza -Action $acao -Trigger $quando -Principal $quem -Settings $regras -Force -ErrorAction Stop | Out-Null
                New-AtalhoLimpeza $bat
                if (-not $existia) { $r.Estado = 'ok' }
            } catch { $r.Estado = 'falhou'; $r.Detalhe = $_.Exception.Message }
        }
        'suporte' {
            # RustDesk instalado COMO SERVICO: assim quem ajuda consegue clicar "Sim" nas telas de administrador
            # (o Chrome Remote Desktop e a Assistencia Rapida ficam com a tela preta nelas).
            # Atalho "Suporte Valory": o funcionario clica, ve o ID e a senha do atendimento (muda a cada vez)
            # e manda para o suporte. Sem senha fixa: ninguem entra sem a pessoa passar a senha da hora.
            if (Test-JaInstalado $it) { Remove-IconeRustDesk; return $r }
            $exe = Join-Path $env:ProgramFiles 'RustDesk\rustdesk.exe'
            if (-not (Test-Path -LiteralPath $exe)) {
                $f = Get-ArquivoKit "extras\$($it.Arquivo)"
                if (-not $f) { $r.Estado = 'falhou'; $r.Detalhe = 'nao consegui baixar o RustDesk'; return $r }
                [void](Invoke-Processo $f '--silent-install')
                $ate = (Get-Date).AddMinutes(3)
                while (-not (Test-Path -LiteralPath $exe) -and (Get-Date) -lt $ate) { Start-Sleep -Seconds 3 }
                if (-not (Test-Path -LiteralPath $exe)) { $r.Estado = 'falhou'; $r.Detalhe = 'o RustDesk nao instalou'; return $r }
            }
            if (-not (Get-Service RustDesk -ErrorAction SilentlyContinue)) {   # passo do guia de instalacao do RustDesk
                [void](Invoke-Processo $exe '--install-service')
                $ate = (Get-Date).AddMinutes(1)
                while (-not (Get-Service RustDesk -ErrorAction SilentlyContinue) -and (Get-Date) -lt $ate) { Start-Sleep -Seconds 3 }
            }
            if (-not (Get-Service RustDesk -ErrorAction SilentlyContinue)) { $r.Estado = 'falhou'; $r.Detalhe = 'o servico do RustDesk nao foi criado'; return $r }
            $pasta = Join-Path $env:ProgramData 'Valory'
            New-Item -ItemType Directory -Force $pasta | Out-Null
            Copy-Item -LiteralPath (Join-Path $Kit 'icones\suporte.ico') -Destination $pasta -Force
            New-AtalhoSuporte $exe (Join-Path $pasta 'suporte.ico')
            Remove-IconeRustDesk
            $r.Estado = 'ok'
        }
        'fundo' {
            # Plano de fundo do usuario que esta rodando o instalador. As 4 imagens ficam em C:\ProgramData\Valory\planos-de-fundo;
            # para trocar depois: botao direito na imagem > "Definir como plano de fundo". $FundoEscolhido (1 a 4) vem da tela.
            $n = if ($FundoEscolhido -in 1..4) { [int]$FundoEscolhido } else { 1 }
            $origem = Join-Path $Kit 'fundos'
            if (-not (Test-Path -LiteralPath (Join-Path $origem "valory-$n.jpg"))) { $r.Estado = 'falhou'; $r.Detalhe = 'faltam as imagens da pasta fundos'; return $r }
            New-Item -ItemType Directory -Force $PastaFundos | Out-Null
            Copy-Item -Path (Join-Path $origem 'valory-*.jpg') -Destination $PastaFundos -Force
            $alvo = Join-Path $PastaFundos "valory-$n.jpg"
            Set-Content -LiteralPath (Join-Path $env:ProgramData 'Valory\fundo.txt') -Value $n   # o perfil.ps1 poe a mesma imagem nos outros usuarios
            if ("$((Get-ItemProperty 'HKCU:\Control Panel\Desktop' -ErrorAction SilentlyContinue).Wallpaper)" -eq $alvo) { return $r }
            if (Set-PlanoDeFundo $alvo) { $r.Estado = 'ok' } else { $r.Estado = 'falhou'; $r.Detalhe = 'o Windows recusou a imagem' }
        }
        'onedrive' {
            if (Test-OneDriveDesligado) { return $r }
            if (Test-OneDriveEmUso) {
                $r.Estado = 'pulado'; $r.Detalhe = 'há arquivos no OneDrive'
                $r.Pendente = 'OneDrive: NÃO desliguei, porque há arquivos nele (ou a Área de Trabalho/Documentos ficam dentro dele). Tire os arquivos de lá antes'
                return $r
            }
            Set-OneDriveDesligado
            if (Test-OneDriveDesligado) { $r.Estado = 'ok' } else { $r.Estado = 'falhou'; $r.Detalhe = 'não consegui gravar a regra (precisa de administrador)' }
        }
        'dbquieto' {
            # Desliga (sem apagar) as tarefas do Driver Booster que abrem avisos e propaganda. A atualizacao de segunda repete isto,
            # porque uma versao nova do Driver Booster liga tudo de novo.
            $t = @(Get-TarefasDriverBooster)
            if (-not $t) { $r.Estado = 'pulado'; $r.Detalhe = 'o Driver Booster não está instalado ou ainda não criou os avisos (a atualização de segunda-feira desliga)'; return $r }
            if (-not ($t | Where-Object { $_.Enabled })) { return $r }
            foreach ($x in $t) { try { $x.Enabled = $false } catch { } }
            if (@(Get-TarefasDriverBooster) | Where-Object { $_.Enabled }) { $r.Estado = 'falhou'; $r.Detalhe = 'não consegui desligar os avisos (precisa de administrador)' } else { $r.Estado = 'ok' }
        }
        'atalho' {
            # Atalho na Area de Trabalho de TODOS os usuarios; abre o instalador sempre na versao mais nova.
            if (Test-JaInstalado $it) { return $r }
            $pasta = Join-Path $env:ProgramData 'Valory'
            New-Item -ItemType Directory -Force $pasta | Out-Null
            Copy-Item -LiteralPath (Join-Path $Kit 'icones\valory.ico') -Destination $pasta -Force
            try { New-AtalhoInstalador; $r.Estado = 'ok' } catch { $r.Estado = 'falhou'; $r.Detalhe = $_.Exception.Message }
        }
        'vpn' {
            # 1) WireGuard; 2) chave gerada AQUI: a privada nunca sai do computador (nem para o registro, nem para a planilha);
            # 3) a planilha da o endereco 10.66.66.N (com o codigo da Valory) e guarda a chave publica na aba VPN;
            # 4) tunel "Valory" como servico, comecando desligado; 5) permissao + atalhos (Set-AcessoVpn).
            # Sempre falta um passo a mao: cadastrar a chave publica no balanceador. Computador que ja tem o tunel so
            # confere permissao e atalhos: chave nova derrubaria o cadastro que ja funciona. Se o tunel ainda aponta para
            # o endereco antigo, troca so o endereco (Repair-EnderecoVpn).
            function Falha($msg) { $r.Estado = 'falhou'; $r.Detalhe = $msg; $r }
            # O tunel sumiu mas a configuracao protegida (com a chave JA cadastrada no balanceador) continua no computador:
            # recoloca o tunel a partir dela. Chave nova so quando nao ha configuracao nenhuma. (Em usuario administrador,
            # Sair do WireGuard pelo icone perto do relogio apaga o tunel e o gerenciador; a configuracao fica.)
            $guardada = Join-Path $Vpn.Pasta 'Data\Configurations\Valory.conf.dpapi'
            if (-not (Get-Service $Vpn.Servico -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $guardada)) {
                [void](Invoke-Processo (Join-Path $Vpn.Pasta 'wireguard.exe') "/installtunnelservice `"$guardada`"" -Oculto)
                if (-not (Wait-Ate { [bool](Get-Service $Vpn.Servico -ErrorAction SilentlyContinue) } 30)) { return (Falha 'não consegui recolocar a VPN que já existia neste computador') }
                [void](Wait-Ate { (Get-Service $Vpn.Servico).Status -notin 'StartPending', 'StopPending' } 30)
                Stop-Service $Vpn.Servico -Force -ErrorAction SilentlyContinue
                if (-not (Wait-Ate { (Get-Service $Vpn.Servico).Status -eq 'Stopped' } 30)) { return (Falha 'a VPN recolocada não desligou; reinicie o computador e rode de novo') }
                sc.exe config $Vpn.Servico start= demand | Out-Null
                $r.Estado = 'ok'; $r.Detalhe = 'VPN recolocada com a chave que já estava cadastrada'
            }
            if (-not (Get-Service $Vpn.Servico -ErrorAction SilentlyContinue)) {
                if (-not $CodigoMcAfee) { $r.Estado = 'pulado'; $r.Detalhe = 'faltou o código da Valory'; $r.Pendente = 'VPN: não instalada, faltou o código da Valory'; return $r }
                $wg = Join-Path $Vpn.Pasta 'wg.exe'; $app = Join-Path $Vpn.Pasta 'wireguard.exe'
                if (-not (Test-Path -LiteralPath $wg)) {
                    winget install --id WireGuard.WireGuard -e --source winget --silent --accept-package-agreements --accept-source-agreements | & $Saida
                    if (-not (Test-Path -LiteralPath $wg)) { return (Falha 'o WireGuard não instalou') }
                }
                $priv = "$(& $wg genkey)".Trim(); $pub = "$($priv | & $wg pubkey)".Trim()
                if ($pub -notmatch '^[A-Za-z0-9+/]{43}=$') { return (Falha 'não consegui gerar a chave') }
                $serie = "$((Get-CimInstance Win32_BIOS).SerialNumber)".Trim()
                if ($serie -match '^(To be filled.*|Default string|System Serial Number|0+|None)?$') { $serie = '' }
                $fq = Join-Path $env:ProgramData 'Valory\responsavel.txt'
                $quem = if (Test-Path -LiteralPath $fq) { "$(Get-Content -LiteralPath $fq -TotalCount 1)".Trim() } else { '' }
                try { $resp = Send-AcaoMcAfee @{ acao = 'vpn-numero'; codigo = "$CodigoMcAfee"; computador = $env:COMPUTERNAME; numeroSerie = $serie; responsavel = $quem; chavePublica = $pub } } catch { $resp = $null }
                $end = "$($resp.endereco)"
                if (-not $resp.ok -or $end -notmatch '^10\.66\.66\.([3-9]|[1-9]\d|1\d\d|2[0-4]\d|25[0-4])$') {
                    return (Falha "a planilha não deu o número da VPN ($(if ($resp) { $resp.erro } else { 'sem internet' }))")
                }
                # O gerenciador do WireGuard criptografa o que cai nesta pasta (.conf -> .conf.dpapi, so este computador abre);
                # o tunel e instalado a partir do criptografado, como o proprio app faz
                # Antes de gravar a chave: o gerenciador cria a pasta so para SISTEMA e administradores. Se ela nao aparecer,
                # cria com essa mesma restricao (herdando de Arquivos de Programas, qualquer usuario leria a chave).
                if (-not (Get-Service WireGuardManager -ErrorAction SilentlyContinue)) { Start-Process $app '/installmanagerservice' }
                $dir = Join-Path $Vpn.Pasta 'Data\Configurations'
                if (-not (Wait-Ate { Test-Path -LiteralPath $dir } 25)) {
                    New-Item -ItemType Directory -Force $dir | Out-Null
                    icacls.exe (Join-Path $Vpn.Pasta 'Data') /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F' /T /Q | Out-Null
                }
                $conf = Join-Path $dir 'Valory.conf'; $dpapi = "$conf.dpapi"
                # sobra de tentativa anterior (chave que nao vale mais): se ficar, o tunel nasce com a configuracao velha
                if (-not (Move-ConfigVpn $dpapi "$dpapi.antiga")) { return (Falha 'o Windows não deixou tirar a configuração antiga da VPN') }
                [IO.File]::WriteAllText($conf, "[Interface]`r`nPrivateKey = $priv`r`nAddress = $end/32`r`nDNS = 1.1.1.1`r`n`r`n[Peer]`r`nPublicKey = $($Vpn.ChaveServidor)`r`nEndpoint = $($Vpn.Endpoint)`r`nAllowedIPs = 0.0.0.0/0, ::/0`r`nPersistentKeepalive = 25`r`n")
                $priv = $null
                if (-not (Wait-Ate { Test-Path -LiteralPath $dpapi } 25)) {
                    Restart-Service WireGuardManager -Force -ErrorAction SilentlyContinue   # ao abrir ele confere a pasta
                    if (-not (Wait-Ate { Test-Path -LiteralPath $dpapi } 25)) {
                        Remove-Item -LiteralPath $conf -Force -ErrorAction SilentlyContinue   # a chave privada nao fica aberta no disco
                        return (Falha 'o WireGuard não protegeu a configuração')
                    }
                }
                [void](Invoke-Processo $app "/installtunnelservice `"$dpapi`"" -Oculto)
                if (-not (Wait-Ate { [bool](Get-Service $Vpn.Servico -ErrorAction SilentlyContinue) } 30)) { return (Falha 'o túnel não foi criado') }
                # O WireGuard ja liga o tunel ao criar, e sem o cadastro no balanceador ligado = computador sem internet.
                # Entao: espera terminar de ligar, desliga e CONFERE; se nao desligar, tira o tunel.
                [void](Wait-Ate { (Get-Service $Vpn.Servico).Status -notin 'StartPending', 'StopPending' } 30)
                Stop-Service $Vpn.Servico -Force -ErrorAction SilentlyContinue
                if (-not (Wait-Ate { (Get-Service $Vpn.Servico).Status -eq 'Stopped' } 30)) {
                    [void](Invoke-Processo $app '/uninstalltunnelservice Valory' -Oculto)
                    return (Falha 'o túnel não desligou depois de criado (tirei de novo, para não ficar sem internet)')
                }
                sc.exe config $Vpn.Servico start= demand | Out-Null
                Set-MarcaVpn
                $r.Estado = 'ok'
                $r.Pendente = "VPN: cadastrar no balanceador o endereço $end/32 com a chave pública $pub (aba VPN da planilha Computadores Valory). Até lá ela liga mas não navega. No WireGuard do administrador, nunca clicar em Desativar (apaga o túnel)"
            } elseif (-not (Test-EnderecoVpn)) {
                $erro = Repair-EnderecoVpn
                if ($erro) { return (Falha "não troquei o endereço da VPN: $erro") }
                $r.Estado = 'ok'; $r.Detalhe = 'endereço da VPN trocado para o IP fixo novo'
            }
            if (-not (Set-AcessoVpn)) { return (Falha 'não consegui dar a permissão de ligar a VPN (precisa de administrador)') }
        }
        'perfil' {
            # 1) perfil.ps1 em toda entrada no Windows (qualquer usuario, sem administrador);
            # 2) usuario novo nao ve as perguntas de privacidade nem a animacao do primeiro acesso;
            # 3) o perfil modelo (de onde nasce cada usuario novo) ja sai com os mesmos ajustes.
            $tinha = Test-JaInstalado $it
            $pasta = Join-Path $env:ProgramData 'Valory'; $arq = Join-Path $pasta 'perfil.ps1'
            New-Item -ItemType Directory -Force $pasta | Out-Null
            Copy-Item -LiteralPath (Join-Path $Kit 'perfil.ps1') -Destination $arq -Force
            $zip = Join-Path $Kit 'extras\valory-abrir-pasta.zip'   # complemento do dashboard: cada usuario instala o seu na entrada
            if (Test-Path -LiteralPath $zip) {
                $tmp = Join-Path $env:TEMP 'valory-abrir-pasta'
                Expand-Archive -LiteralPath $zip -DestinationPath $tmp -Force
                New-Item -ItemType Directory -Force (Join-Path $pasta 'abrir-pasta') | Out-Null
                Copy-Item -Path (Join-Path $tmp 'Valory-abrir-pasta\*') -Destination (Join-Path $pasta 'abrir-pasta') -Force
            }
            # computador onde o fundo ja estava posto antes desta versao: guarda qual imagem e
            $arqFundo = Join-Path $pasta 'fundo.txt'
            if (-not (Test-Path -LiteralPath $arqFundo) -and "$((Get-ItemProperty 'HKCU:\Control Panel\Desktop' -ErrorAction SilentlyContinue).Wallpaper)" -match ([regex]::Escape($PastaFundos) + '\\valory-([1-4])\.jpg$')) {
                Set-Content -LiteralPath $arqFundo -Value $Matches[1]
            }
            Set-Reg 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run' 'ValoryPerfil' $ComandoPerfil 'String'
            Set-Reg 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\OOBE' 'DisablePrivacyExperience' 1 'DWord'
            Set-Reg 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' 'EnableFirstLogonAnimation' 0 'DWord'
            $ps = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
            $modeloOk = $false
            $ntuser = Join-Path "$((Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' -ErrorAction SilentlyContinue).Default)" 'NTUSER.DAT'
            if (Test-Path -LiteralPath $ntuser) {
                reg.exe load 'HKU\ValoryModelo' $ntuser *> $null
                if ($LASTEXITCODE -eq 0) {   # em outro processo: quando ele fecha, solta o registro e o "unload" funciona
                    & $ps -NoProfile -ExecutionPolicy Bypass -File $arq -Raiz 'Registry::HKEY_USERS\ValoryModelo' *> $null
                    reg.exe unload 'HKU\ValoryModelo' *> $null; $modeloOk = $LASTEXITCODE -eq 0
                }
            }
            & $ps -NoProfile -ExecutionPolicy Bypass -File $arq *> $null   # quem esta instalando recebe ja
            if (-not (Test-JaInstalado $it)) { $r.Estado = 'falhou'; $r.Detalhe = 'não consegui gravar (precisa de administrador)' }
            else {
                if (-not $tinha) { $r.Estado = 'ok' }
                if (-not $modeloOk) { $r.Pendente = 'Ajustes para todos: não consegui preparar o perfil modelo; usuário novo recebe os ajustes ao entrar, mas pode ver as perguntas do Windows' }
            }
        }
    }
    $r
}
# O instalador do RustDesk cria o proprio icone na Area de Trabalho (a de todos os usuarios);
# a empresa quer so o "Suporte Valory". O menu Iniciar do RustDesk fica.
function Remove-IconeRustDesk($pastas = @([Environment]::GetFolderPath('CommonDesktopDirectory'), [Environment]::GetFolderPath('Desktop'))) {
    foreach ($d in $pastas) { Remove-Item -LiteralPath (Join-Path $d 'RustDesk.lnk') -Force -ErrorAction SilentlyContinue }
}
# Na Area de Trabalho PUBLICA: aparece para todos (o colaborador padrao tambem). O atalho antigo, que o instalador
# punha so na Area de Trabalho de quem instalava, sai (senao o administrador ve dois).
function New-AtalhoSuporte($exe, $ico, $pasta = [Environment]::GetFolderPath('CommonDesktopDirectory')) {
    Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Suporte Valory.lnk') -Force -ErrorAction SilentlyContinue
    $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $pasta 'Suporte Valory.lnk'))
    $lnk.TargetPath = $exe
    $lnk.WorkingDirectory = Split-Path $exe
    $lnk.IconLocation = "$ico,0"
    $lnk.Description = 'Suporte Valory: mostra o ID e a senha do atendimento para mandar ao suporte'
    $lnk.Save()
}
function New-AtalhoLimpeza($bat, $pasta = [Environment]::GetFolderPath('CommonDesktopDirectory')) {   # de TODOS os usuarios; o antigo (so de quem instalou) sai
    Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Limpeza do computador.lnk') -Force -ErrorAction SilentlyContinue
    $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $pasta 'Limpeza do computador.lnk'))
    $lnk.TargetPath = $bat
    $lnk.WorkingDirectory = Split-Path $bat
    $lnk.IconLocation = (Join-Path (Split-Path $bat) 'limpeza.ico') + ',0'
    $lnk.Description = 'Limpa os arquivos temporarios (tambem roda sozinha a cada 3 dias)'
    $lnk.Save()
}

# ============================== NOME DO COMPUTADOR ==============================
# O nome novo so vale depois de reiniciar; ate la o Windows guarda o nome "a caminho".
function Get-NomePcPendente { $n = "$((Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName' -ErrorAction SilentlyContinue).ComputerName)"; if ($n -and $n -ne $env:COMPUTERNAME) { $n } }
function Test-NomePc($nome) {
    $n = "$nome".Trim()
    if (-not $n) { return 'Digite o nome novo do computador.' }
    if ($n.Length -gt 15) { return 'O nome pode ter no máximo 15 caracteres.' }
    if ($n -notmatch '^[A-Za-z0-9-]+$') { return 'Use só letras sem acento, números e hífen (sem espaço).' }
    if ($n -match '^-|-$') { return 'O nome não pode começar nem terminar com hífen.' }
    if ($n -match '^\d+$') { return 'O nome não pode ser só números.' }
    if ($n -eq $env:COMPUTERNAME -and -not (Get-NomePcPendente)) { return 'Este já é o nome do computador.' }
    if ($n -eq (Get-NomePcPendente)) { return 'Este nome já está gravado: falta só reiniciar.' }
}
function Set-NomePc($nome) {
    $m = Test-NomePc $nome
    if ($m) { return @{ Ok = $false; Msg = $m } }
    $n = "$nome".Trim().ToUpper()
    try {
        Rename-Computer -NewName $n -Force -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null
        @{ Ok = $true; Msg = "Nome gravado: $n. Passa a valer depois de reiniciar o computador." }
    } catch { @{ Ok = $false; Msg = "O Windows não aceitou: $($_.Exception.Message)" } }
}

# ============================== USUARIOS ==============================
# Modelo da empresa nos computadores de colaborador: so@valory.com.br (conta Microsoft) e administrador; cada
# colaborador tem uma conta LOCAL padrao. Com isso o administrador redefine senha e desativa conta.
# Computador de socio: nao se usa nada disto. So pela tela Usuarios, a mao: nenhuma instalacao mexe em contas.
$ContaAdminValory = 'so@valory.com.br'
function Get-NomeGrupo($sid) { ([Security.Principal.SecurityIdentifier]$sid).Translate([Security.Principal.NTAccount]).Value.Split('\')[-1] }
# Membros do grupo Administradores pelo ADSI: o Get-LocalGroupMember da erro quando o grupo tem conta Microsoft
# que ainda nao entrou no computador (justamente o caso do so@). Se nao der para ler, da erro: as travas nao
# podem achar que "ninguem e administrador".
function Get-MembrosAdmin {
    $g = [adsi]"WinNT://$env:COMPUTERNAME/$(Get-NomeGrupo 'S-1-5-32-544'),group"
    @($g.Invoke('Members') | ForEach-Object {
        $bytes = $_.GetType().InvokeMember('objectSid', 'GetProperty', $null, $_, $null)
        @{ Sid = ([Security.Principal.SecurityIdentifier]::new([byte[]]$bytes, 0)).Value; Caminho = "$($_.GetType().InvokeMember('ADsPath', 'GetProperty', $null, $_, $null))" }
    })
}
# Contas de pessoas deste computador (sem as internas do Windows: Administrador, Convidado etc.)
function Get-ContasLocais {
    $adm = @(Get-MembrosAdmin | ForEach-Object { $_.Sid })
    Get-LocalUser | Where-Object { "$($_.SID)" -notmatch '-(500|501|503|504)$' } | ForEach-Object {
        @{ Usuario = $_.Name; Nome = "$($_.FullName)"; Microsoft = ("$($_.PrincipalSource)" -eq 'MicrosoftAccount'); Admin = ($adm -contains "$($_.SID)")
           Ativa = [bool]$_.Enabled; UltimoAcesso = $_.LastLogon; Atual = ($_.Name -eq $env:USERNAME) }
    }
}
# Antes do 1o acesso o grupo guarda o e-mail; depois, a conta vira local com o comeco do e-mail (ate 5 letras: "so").
# ponytail: o nome curto pode repetir com outra conta Microsoft; so serve para o aviso da tela, nao para as travas.
# Devolve 'email' (incluido, ainda nao entrou), 'conta:<nome>' (provavel: conta Microsoft administradora com esse nome) ou $null.
function Test-AdminValory($contas = @(Get-ContasLocais)) {
    if (Get-MembrosAdmin | Where-Object { $_.Caminho -like "*$ContaAdminValory" }) { return 'email' }
    $curto = $ContaAdminValory.Split('@')[0]; $curto = $curto.Substring(0, [Math]::Min(5, $curto.Length))
    if ($contas | Where-Object { $_.Usuario -eq $curto -and $_.Microsoft -and $_.Admin }) { return "conta:$curto" }
    $null
}
# $null = nome de usuario valido; senao, o motivo
function Test-NomeUsuario($usuario, $contas) {
    $u = "$usuario"
    if (-not $u) { return 'Digite o usuário (ex.: claudio.souza).' }
    if ($u -cnotmatch '^[a-z0-9][a-z0-9._-]{0,19}$') { return 'Usuário: só letras minúsculas sem acento, números, ponto, hífen e sublinhado (até 20), sem espaço.' }
    if ($u -match '^(administrador|administrator|convidado|guest|defaultaccount|defaultuser\d*|wdagutilityaccount|system|so)$') { return "O nome ""$u"" é reservado." }
    if ($contas | Where-Object { $_.Usuario -eq $u }) { return "Já existe o usuário ""$u"" neste computador." }
    $null
}
# senha em branco + "troca a senha no proximo acesso" (separado para o teste poder simular)
function Set-SenhaVazia($usuario) { ([adsi]"WinNT://$env:COMPUTERNAME/$usuario,user").SetPassword('') }
function Set-TrocaSenha($usuario) { net.exe user $usuario /logonpasswordchg:yes *> $null; $LASTEXITCODE -eq 0 }
function Add-NoGrupo($sid, $membro) {   # $true = entrou agora ou ja estava
    try { Add-LocalGroupMember -SID $sid -Member $membro -ErrorAction Stop; $true }
    catch { "$($_.FullyQualifiedErrorId)" -like 'MemberExists*' }
}
# Acao: criar | senha | padrao | desativar | reativar | admin-valory. Devolve @{ Ok; Msg }. As travas existem para
# ninguem ficar sem entrar no computador: nunca tira o ultimo administrador ativo, nunca desativa quem esta logado.
function Invoke-AcaoUsuario($acao, $usuario, $nome) {
    function Resp($ok, $msg) { @{ Ok = $ok; Msg = $msg } }
    try {
        $contas = @(Get-ContasLocais)
        $c = $contas | Where-Object { $_.Usuario -eq $usuario } | Select-Object -First 1
        $outrosAdmins = @($contas | Where-Object { $_.Admin -and $_.Ativa -and $_.Usuario -ne $usuario })
        if ($acao -in 'senha', 'padrao', 'desativar', 'reativar' -and -not $c) { return (Resp $false "Não achei o usuário ""$usuario"".") }
        $semTroca = ' (o Windows não aceitou marcar "trocar senha no próximo acesso": peça para ele criar a senha em Configurações > Contas)'
        switch ($acao) {
            'criar' {
                $motivo = Test-NomeUsuario $usuario $contas
                if ($motivo) { return (Resp $false $motivo) }
                if (-not "$nome".Trim()) { return (Resp $false 'Digite o nome da pessoa.') }
                New-LocalUser -Name $usuario -FullName "$nome".Trim() -NoPassword -ErrorAction Stop | Out-Null
                if (-not (Add-NoGrupo 'S-1-5-32-545' $usuario)) { return (Resp $false "Usuário ""$usuario"" criado, mas não entrou no grupo Usuários: confira em Configurações > Contas.") }
                if (-not (Set-TrocaSenha $usuario)) { return (Resp $true "Usuário ""$usuario"" criado como padrão, sem senha$semTroca.") }
                return (Resp $true "Usuário ""$usuario"" criado como padrão, sem senha: ele cria a senha no primeiro acesso (o Windows pede a senha atual: deixar em BRANCO).")
            }
            'senha' {
                if ($c.Microsoft) { return (Resp $false "A conta ""$usuario"" é Microsoft: a senha dela só se redefine no site da Microsoft (account.microsoft.com).") }
                Set-SenhaVazia $usuario
                if (-not (Set-TrocaSenha $usuario)) { return (Resp $true "Senha de ""$usuario"" apagada$semTroca.") }
                return (Resp $true "Senha de ""$usuario"" apagada: no próximo acesso ele cria uma nova (o Windows pede a senha atual: deixar em BRANCO).")
            }
            'padrao' {
                if (-not $c.Admin) { return (Resp $true """$usuario"" já é usuário padrão.") }
                if (-not $outrosAdmins) { return (Resp $false """$usuario"" é o único administrador ativo. Inclua o $ContaAdminValory como administrador e entre uma vez com ele antes.") }
                Remove-LocalGroupMember -SID 'S-1-5-32-544' -Member $usuario -ErrorAction Stop
                [void](Add-NoGrupo 'S-1-5-32-545' $usuario)
                return (Resp $true """$usuario"" agora é usuário padrão (os arquivos dele continuam iguais). Vale a partir do próximo acesso.")
            }
            'desativar' {
                if ($c.Atual) { return (Resp $false 'Não dá para desativar a conta que está em uso agora.') }
                if ($c.Admin -and -not $outrosAdmins) { return (Resp $false """$usuario"" é o único administrador ativo: não pode ser desativado.") }
                Disable-LocalUser -Name $usuario -ErrorAction Stop
                return (Resp $true "Conta ""$usuario"" desativada (os arquivos ficam; para voltar: Reativar).")
            }
            'reativar' { Enable-LocalUser -Name $usuario -ErrorAction Stop; return (Resp $true "Conta ""$usuario"" reativada.") }
            'admin-valory' {
                if (Add-NoGrupo 'S-1-5-32-544' "MicrosoftAccount\$ContaAdminValory") { }
                else {   # plano B: o net.exe aceita conta Microsoft que ainda nao entrou no computador
                    net.exe localgroup "$(Get-NomeGrupo 'S-1-5-32-544')" "MicrosoftAccount\$ContaAdminValory" /add *> $null
                    if (-not (Test-AdminValory)) { return (Resp $false "O Windows não aceitou incluir o $ContaAdminValory por aqui. Faça em Configurações > Contas > Outros usuários > Adicionar conta, e mude o tipo para Administrador.") }
                }
                return (Resp $true "$ContaAdminValory é administrador. Entre uma vez com ele neste computador antes de passar o colaborador para padrão.")
            }
            default { return (Resp $false "Ação desconhecida: $acao") }
        }
    } catch { return (Resp $false "Não consegui: $($_.Exception.Message)") }
}

# ============================== SUPORTE SEM NINGUEM NO PC (RustDesk) ==============================
# Senha FIXA do RustDesk: quem ajuda conecta pelo ID + essa senha mesmo na tela de entrada do Windows (ninguem
# logado) e entra com o so@. A senha e digitada na tela, vai direto para o RustDesk (que guarda cifrada) e nao fica
# em arquivo nosso nem no GitHub. O ID vai para o inventario.
$RustDeskExe = Join-Path $env:ProgramFiles 'RustDesk\rustdesk.exe'
function Get-SuporteId { if (-not (Test-Path -LiteralPath $RustDeskExe)) { return '' }; $id = "$(& $RustDeskExe --get-id | Out-String)".Trim(); if ($id -match '^\d{6,12}$') { $id } else { '' } }
# $true / $false; $null = nao deu para ler (precisa de administrador)
function Test-SenhaFixaSuporte {
    $cfg = 'C:\Windows\ServiceProfiles\LocalService\AppData\Roaming\RustDesk\config\RustDesk.toml'
    try { $t = [IO.File]::ReadAllText($cfg) } catch { return $null }
    $t -match "(?m)^password\s*=\s*'[^']+'"
}
# $null = senha aceitavel; senao, o motivo
function Test-SenhaSuporte($senha, $repete) {
    $s = "$senha"
    if (-not $s) { return 'Digite a senha fixa.' }
    if ($s.Length -lt 10) { return 'A senha fixa precisa de pelo menos 10 caracteres.' }
    if ($s -notmatch '[A-Za-z]' -or $s -notmatch '\d') { return 'Use letras e números na senha fixa.' }
    if ($s -match '[\s''"`]') { return 'A senha fixa não pode ter espaço nem aspas.' }
    if ($s -cne "$repete") { return 'As duas senhas estão diferentes: digite de novo.' }
    $null
}
function Invoke-RustDesk($argumentos) { "$(& $RustDeskExe @argumentos 2>&1 | Out-String)".Trim() }   # separado para o teste poder simular
function Set-SuporteSemNinguem($senha, $repete) {
    $motivo = Test-SenhaSuporte $senha $repete
    if ($motivo) { return @{ Ok = $false; Msg = $motivo } }
    if (-not (Test-Path -LiteralPath $RustDeskExe)) { return @{ Ok = $false; Msg = 'O RustDesk não está instalado: instale o "Suporte remoto (RustDesk)" na tela Programas antes.' } }
    $saida = Invoke-RustDesk @('--password', "$senha")
    if ($saida -notmatch 'Done') { return @{ Ok = $false; Msg = "O RustDesk não aceitou a senha ($saida). Ele precisa estar instalado como serviço; reinstale e tente de novo." } }
    # sem isto o PC dorme e ninguem conecta (so na tomada; na bateria continua economizando)
    powercfg.exe /change standby-timeout-ac 0 *> $null
    powercfg.exe /change hibernate-timeout-ac 0 *> $null
    @{ Ok = $true; Msg = "Senha fixa gravada. Para conectar sem ninguém: RustDesk > ID $(Get-SuporteId) > essa senha. Na tomada o computador não dorme mais." }
}

if ($Carregar) { return }   # a tela (instalador.ps1) so precisa da lista e das funcoes

# ============================== SEM TELA ==============================
if (-not (Initialize-Winget)) {
    Write-Host 'O winget nao foi encontrado. Abra a Microsoft Store, atualize o "Instalador de Aplicativo" e rode de novo.' -ForegroundColor Red
    exit 1
}
$lista = if ($Teste) { $Catalogo } elseif ($Expressa) { @($Catalogo | Where-Object { $_.Expressa }) } else { @($Catalogo | Where-Object { $_.Completa }) }
if ($Expressa) { Write-Host 'INSTALACAO EXPRESSA (sem Sped Contabil, Tesseract, Python, TS-Sisreg, TreeSize, token A3, Workspace Sync, Outlook novo e WhatsApp)' -ForegroundColor Yellow }
if (-not $Teste) { Write-Host 'Deixe o token A3 DESCONECTADO ate o fim da instalacao.' -ForegroundColor Yellow }

$ok = @(); $tinha = @(); $falhou = @(); $pendente = @(); $pedeReinicio = $false; $n = 0
$relogio = [Diagnostics.Stopwatch]::StartNew(); $tempos = @()
if (-not $Teste) { Write-Registro "---- instalacao sem tela ($(if ($Expressa) { 'Expressa' } else { 'Completa' }), $($lista.Count) itens, versao $VersaoKit)" }
foreach ($it in $lista) {
    $n++
    Write-Host "`n[$n/$($lista.Count)] $($it.Nome)" -ForegroundColor Cyan
    if ($Teste) {
        $m = Test-Item $it
        if ($m) { $falhou += "$($it.Nome) ($m)" } else { $ok += $it.Nome }
        continue
    }
    if ($it.Interativo) { Write-Host 'Siga a janela do instalador (aceite e clique em Instalar).' -ForegroundColor Yellow }
    $cron = [Diagnostics.Stopwatch]::StartNew()
    $r = Invoke-Item $it
    $seg = [int]$cron.Elapsed.TotalSeconds
    Write-Registro "item: $($it.Nome) -> $($r.Estado) em $seg s $($r.Detalhe)"
    if ($r.Estado -eq 'ok') { $tempos += @{ Nome = $it.Nome; Seg = $seg } }
    switch ($r.Estado) {
        'ok'     { $ok += $it.Nome; Write-Host 'instalado' -ForegroundColor Green }
        'tinha'  { $tinha += $it.Nome; Write-Host 'ja instalado' }
        'pulado' { Write-Host "pulado: $($r.Detalhe)" -ForegroundColor Yellow }
        'falhou' { $falhou += "$($it.Nome) ($($r.Detalhe))"; Write-Host "falhou: $($r.Detalhe)" -ForegroundColor Red }
    }
    if ($r.Pendente) { $pendente += $r.Pendente }
    if ($r.Reiniciar) { $pedeReinicio = $true }
}

Write-Host "`n================ RESUMO ================" -ForegroundColor Yellow
if ($Teste) {
    Write-Host "Encontrados: $($ok.Count) de $($lista.Count)" -ForegroundColor Green
    if ($falhou) { Write-Host "NAO encontrados: $($falhou -join ', ')" -ForegroundColor Red }
    exit $falhou.Count
}
Write-Host "Instalados agora: $($ok.Count)" -ForegroundColor Green
Write-Host "Ja estavam instalados: $($tinha.Count)"
if ($falhou) {
    Write-Host "Falharam ($($falhou.Count)):" -ForegroundColor Red
    $falhou | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red }
    Write-Host 'Rode de novo; o que ja foi instalado e pulado.'
}
Write-Host "`nFalta fazer a mao:" -ForegroundColor Yellow
$pendente + $PendenciasFixas | ForEach-Object { Write-Host "  - $_" -ForegroundColor Yellow }
if ($pedeReinicio) { Write-Host "`nREINICIE o computador e so depois conecte o token." -ForegroundColor Yellow }
$modoNome = if ($Expressa) { 'Expressa' } else { 'Completa' }
$extra = @{ tempoTotalMin = [math]::Round($relogio.Elapsed.TotalMinutes, 1); maisDemorados = (@($tempos | Sort-Object { $_.Seg } -Descending | Select-Object -First 3 | ForEach-Object { "$($_.Nome) $(Format-Tempo $_.Seg)" }) -join ' | ') }
Write-Host "Tempo total: $(Format-Tempo $relogio.Elapsed.TotalSeconds)"
Write-Registro "fim: $($ok.Count) instalados, $($tinha.Count) ja tinha, $($falhou.Count) falharam, em $(Format-Tempo $relogio.Elapsed.TotalSeconds)"
[void](Send-Relatorio "Instalação $modoNome (sem tela)" "Instalados agora: $($ok.Count) · Já tinha: $($tinha.Count) · Falharam: $($falhou.Count)" $falhou ($pendente + $PendenciasFixas) $VersaoKit $extra)
