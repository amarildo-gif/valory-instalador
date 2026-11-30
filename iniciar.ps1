# Instalador dos computadores da Valory - comando de uma linha (PowerShell):
#   irm https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/iniciar.ps1 | iex
# Pede administrador, baixa o kit para a pasta temporaria e abre a tela do instalador.
# Os instaladores grandes (Office, DWG, FastStone, token) so sao baixados quando forem instalados.
& {
    $ErrorActionPreference = 'Stop'
    $url = 'https://raw.githubusercontent.com/amarildo-gif/valory-instalador/main/iniciar.ps1'
    # $env:VALORY_MODO = 'Expressa' (o Preparar Windows usa): a instalacao comeca sozinha, sem clique
    $modo = if ($env:VALORY_MODO -in 'Expressa', 'Completa') { $env:VALORY_MODO } else { '' }
    try {
        $eu = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
        if (-not $eu.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
            Write-Host 'Pedindo permissao de administrador...'
            $cmd = "irm '$url' | iex"
            if ($modo) { $cmd = "`$env:VALORY_MODO='$modo'; $cmd" }   # a janela de administrador nao herda a variavel
            Start-Process powershell.exe -Verb RunAs -ArgumentList "-NoProfile -ExecutionPolicy Bypass -Command `"$cmd`""
            return
        }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Write-Host 'Baixando o instalador da Valory...'
        # Pede ao GitHub o codigo da versao mais nova e baixa exatamente ela: o main.zip as vezes vem
        # do cache com a versao anterior. Se a consulta falhar, usa o main.zip mesmo.
        $ref = 'main'; $versao = ''
        try {
            $ultima = Invoke-RestMethod 'https://api.github.com/repos/amarildo-gif/valory-instalador/commits/main' -Headers @{ 'User-Agent' = 'valory-instalador' }
            $ref = $ultima.sha
            $versao = ([datetime]$ultima.commit.committer.date).ToLocalTime().ToString('dd/MM/yyyy HH:mm')
        } catch { }
        $zip = Join-Path $env:TEMP "valory-instalador-$ref.zip"
        (New-Object Net.WebClient).DownloadFile("https://github.com/amarildo-gif/valory-instalador/archive/$ref.zip", $zip)
        Expand-Archive -LiteralPath $zip -DestinationPath $env:TEMP -Force
        $kit = Join-Path $env:TEMP "valory-instalador-$ref"
        if ($versao) { Set-Content -LiteralPath (Join-Path $kit 'versao.txt') -Value $versao }
        # conhost --headless: a tela abre sem janela preta atras
        $extra = if ($modo) { " -Auto $modo" } else { '' }
        Start-Process conhost.exe -ArgumentList "--headless powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File `"$kit\instalador.ps1`"$extra"
        Write-Host $(if ($modo) { "Pronto: a instalacao $modo vai comecar sozinha." } else { 'Pronto: a tela do instalador vai abrir.' })
    } catch {
        $msg = "Nao consegui baixar ou abrir o instalador: $($_.Exception.Message)"
        try { $msg | Set-Content (Join-Path ([Environment]::GetFolderPath('Desktop')) 'ERRO-instalador-valory.txt') } catch { }
        Write-Host $msg -ForegroundColor Red
        Read-Host 'Aperte Enter para fechar'
    }
}
