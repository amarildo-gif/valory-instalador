# Instalador dos computadores da Valory - comando de uma linha (PowerShell):
#   irm https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/iniciar.ps1 | iex
# Pede administrador, baixa o kit para a pasta temporaria e abre a tela do instalador.
# Os instaladores grandes (Office, DWG, FastStone, token) so sao baixados quando forem instalados.
# Cada passo vai para o registro C:\ProgramData\Valory\instalador.log: se a tela nao abrir, ele mostra onde parou.
& {
    $ErrorActionPreference = 'Stop'
    $url = 'https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/iniciar.ps1'
    # $env:VALORY_MODO = 'Expressa' (o Preparar Windows usa): a instalacao comeca sozinha, sem clique
    $modo = if ($env:VALORY_MODO -in 'Expressa', 'Completa') { $env:VALORY_MODO } else { '' }
    function Registrar($texto) {
        foreach ($f in "$env:ProgramData\Valory\instalador.log", "$env:TEMP\valory-instalador.log") {
            try {
                $d = Split-Path $f
                if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Force $d -ErrorAction Stop | Out-Null }
                Add-Content -LiteralPath $f -Value "$(Get-Date -Format 'dd/MM HH:mm:ss.fff')  comando: $texto" -Encoding UTF8 -ErrorAction Stop
                return
            } catch { }
        }
    }
    $cron = [Diagnostics.Stopwatch]::StartNew()
    try {
        $eu = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
        if (-not $eu.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
            Write-Host 'Pedindo permissao de administrador...'
            Registrar "pedindo administrador (usuario $env:USERNAME)"
            $cmd = "irm '$url' | iex"
            if ($modo) { $cmd = "`$env:VALORY_MODO='$modo'; $cmd" }   # a janela de administrador nao herda a variavel
            Start-Process powershell.exe -Verb RunAs -ArgumentList "-NoProfile -ExecutionPolicy Bypass -Command `"$cmd`""
            return
        }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Write-Host 'Abrindo o instalador da Valory...'
        # Pede ao GitHub o codigo da versao mais nova e baixa exatamente ela: o main.zip as vezes vem
        # do cache com a versao anterior. Se a consulta falhar, usa o main.zip mesmo.
        $ref = 'main'; $versao = ''
        try {
            $ultima = Invoke-RestMethod 'https://api.github.com/repos/amarildo-gif/valory-instalador/commits/main' -Headers @{ 'User-Agent' = 'valory-instalador' }
            $ref = $ultima.sha
            $versao = ([datetime]$ultima.commit.committer.date).ToLocalTime().ToString('dd/MM/yyyy HH:mm')
        } catch { Registrar "nao consegui perguntar a versao ao GitHub ($($_.Exception.Message)); usando o main.zip" }
        $kit = Join-Path $env:TEMP "valory-instalador-$ref"
        # versao.txt so e gravado depois de extrair tudo: se ele existe, esta versao ja esta inteira aqui e nao baixa de novo
        if ($versao -and (Test-Path -LiteralPath (Join-Path $kit 'versao.txt')) -and (Test-Path -LiteralPath (Join-Path $kit 'instalador.ps1'))) {
            Registrar "versao $versao ja estava baixada"
        } else {
            $zip = Join-Path $env:TEMP "valory-instalador-$ref.zip"
            (New-Object Net.WebClient).DownloadFile("https://github.com/amarildo-gif/valory-instalador/archive/$ref.zip", $zip)
            Expand-Archive -LiteralPath $zip -DestinationPath $env:TEMP -Force
            if ($versao) { Set-Content -LiteralPath (Join-Path $kit 'versao.txt') -Value $versao }
            Registrar "versao $(if ($versao) { $versao } else { 'main (sem data)' }) baixada em $($cron.ElapsedMilliseconds) ms"
        }
        if (-not (Test-Path -LiteralPath (Join-Path $kit 'instalador.ps1'))) { throw "o arquivo instalador.ps1 nao apareceu em $kit (antivirus?)" }
        # conhost --headless: a tela abre sem janela preta atras
        $extra = if ($modo) { " -Auto $modo" } else { '' }
        Start-Process conhost.exe -ArgumentList "--headless powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File `"$kit\instalador.ps1`"$extra"
        Registrar "tela chamada em $($cron.ElapsedMilliseconds) ms"
        Write-Host $(if ($modo) { "Pronto: a instalacao $modo vai comecar sozinha." } else { 'Pronto: a tela do instalador vai abrir.' })
    } catch {
        $msg = "Nao consegui baixar ou abrir o instalador: $($_.Exception.Message)"
        Registrar "ERRO: $($_.Exception.Message)"
        try { $msg | Set-Content (Join-Path ([Environment]::GetFolderPath('Desktop')) 'ERRO-instalador-valory.txt') } catch { }
        Write-Host $msg -ForegroundColor Red
        Read-Host 'Aperte Enter para fechar'
    }
}
