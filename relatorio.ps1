# Envia um resumo deste computador para a planilha "Computadores Valory" (Google, conta amarildo@).
# So ENVIA: o computador nunca recebe comando por aqui. Sem internet ou com erro, segue em silencio.
# Usado pelo instalador (fim da instalacao) e pela atualizacao semanal (atualizar.ps1).
# O receptor (Apps Script) fica em Valory\instalador-pcs-relatorios, fora deste repositorio.
# Arquivo em UTF-8 COM BOM (tem acentos).
$UrlRelatorio = 'https://script.google.com/macros/s/AKfycbwGv4oq9X3QBFsBiNcWfc_fE_h3y9KlOmsh9kyX-0LYS5u2EyYYTT3VKkXYCsYrYkyV/exec'

# Uma coleta que falhar vira '' e nao derruba as outras.
function Get-Seguro([scriptblock]$bloco) { try { & $bloco } catch { '' } }

# Registro do instalador: hora + o que aconteceu + quanto demorou. Serve para medir e para achar onde algo parou.
# Fica em C:\ProgramData\Valory\instalador.log (sem administrador, cai na pasta TEMP do usuario).
function Write-Registro($texto) {
    $linha = "$(Get-Date -Format 'dd/MM HH:mm:ss.fff')  $texto"
    foreach ($f in (Join-Path $env:ProgramData 'Valory\instalador.log'), (Join-Path $env:TEMP 'valory-instalador.log')) {
        try {
            $d = Split-Path $f
            if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Force $d -ErrorAction Stop | Out-Null }
            Add-Content -LiteralPath $f -Value $linha -Encoding UTF8 -ErrorAction Stop
            return
        } catch { }
    }
}
function Get-ArquivoRegistro {
    foreach ($f in (Join-Path $env:TEMP 'valory-instalador.log'), (Join-Path $env:ProgramData 'Valory\instalador.log')) { if (Test-Path -LiteralPath $f) { $ultimo = $f } }
    $ultimo
}
# "75" -> "1 min 15 s"
function Format-Tempo($segundos) {
    $s = [int]$segundos
    if ($s -lt 60) { "$s s" } else { '{0} min {1:00} s' -f [math]::Floor($s / 60), ($s % 60) }
}

# Discos fisicos direto pelo CIM (o Get-PhysicalDisk leva 3 s so para carregar o modulo dele)
function Get-Discos {
    $tipo = @{ 3 = 'HDD'; 4 = 'SSD'; 5 = 'SCM' }; $saude = @{ 0 = 'Healthy'; 1 = 'Warning'; 2 = 'Unhealthy' }
    Get-CimInstance -Namespace root\Microsoft\Windows\Storage -ClassName MSFT_PhysicalDisk -ErrorAction Stop | ForEach-Object {
        $m = $_.MediaType; $h = $_.HealthStatus
        [pscustomobject]@{
            FriendlyName = "$($_.FriendlyName)".Trim(); Size = $_.Size
            MediaType    = if ($m -is [string]) { $m } elseif ($tipo[[int]$m]) { $tipo[[int]$m] } else { 'Disco' }
            HealthStatus = if ($h -is [string]) { $h } elseif ($saude[[int]$h]) { $saude[[int]$h] } else { "$h" }
        }
    }
}

# Inventario: quem usa (digitado na tela do app ou no Preparar Windows) e o hardware. Rapido (sem os erros do Windows).
function Get-Hardware {
    [ordered]@{
        responsavel   = Get-Seguro { $f = Join-Path $env:ProgramData 'Valory\responsavel.txt'; if (Test-Path -LiteralPath $f) { "$(Get-Content -LiteralPath $f -TotalCount 1)".Trim() } else { '' } }
        # "Alienware" + "Alienware 16 Aurora" nao vira "Alienware Alienware 16 Aurora"
        modelo        = Get-Seguro { $c = Get-CimInstance Win32_ComputerSystem; $(if ("$($c.Model)" -like "$($c.Manufacturer)*") { "$($c.Model)" } else { "$($c.Manufacturer) $($c.Model)" }).Trim() }
        # numero de serie (na Dell, o Service Tag); valores genericos de placa-mae viram vazio
        numeroSerie   = Get-Seguro { $n = "$((Get-CimInstance Win32_BIOS).SerialNumber)".Trim(); if ($n -match '^(To be filled.*|Default string|System Serial Number|0+|None)?$') { '' } else { $n } }
        # nome do processador pelo registro (a consulta Win32_Processor leva mais de 1 s)
        processador   = Get-Seguro { ("$((Get-ItemProperty 'HKLM:\HARDWARE\DESCRIPTION\System\CentralProcessor\0' -ErrorAction Stop).ProcessorNameString)" -replace '\s+', ' ').Trim() }
        memoriaGB     = Get-Seguro { [math]::Round(((Get-CimInstance Win32_PhysicalMemory | Measure-Object Capacity -Sum).Sum) / 1GB) }
        armazenamento = Get-Seguro { @(Get-Discos | ForEach-Object { "$($_.MediaType) $([math]::Round($_.Size / 1GB)) GB ($($_.FriendlyName))" }) -join ' | ' }
        discoLivreGB  = Get-Seguro { [math]::Round((Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='C:'").FreeSpace / 1GB, 1) }
        windows       = Get-Seguro { $os = Get-CimInstance Win32_OperatingSystem; "$($os.Caption) $($os.Version)" }
        # ID do RustDesk (Suporte Valory): para achar o PC na hora de conectar sem ninguem
        suporteId     = Get-Seguro { $r = Join-Path $env:ProgramFiles 'RustDesk\rustdesk.exe'; if (Test-Path -LiteralPath $r) { $i = "$(& $r --get-id | Out-String)".Trim(); if ($i -match '^\d{6,12}$') { $i } else { '' } } else { '' } }
    }
}

# Inventario + saude do computador nos ultimos 7 dias (so le; leva alguns segundos por causa dos registros de erro).
function Get-Diagnostico {
    $desde = (Get-Date).AddDays(-7)
    $erros = @(Get-WinEvent -FilterHashtable @{ LogName = 'System', 'Application'; Level = 1, 2; StartTime = $desde } -MaxEvents 2000 -ErrorAction SilentlyContinue)
    $d = Get-Hardware
    $d.errosWindows7d  = @($erros | Where-Object LogName -eq 'System').Count
    $d.desligamentos7d = Get-Seguro { @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 41; StartTime = $desde } -MaxEvents 99 -ErrorAction SilentlyContinue).Count }
    # os 5 erros que mais se repetem (Sistema + Aplicativos), com a 1a linha da mensagem
    $d.errosComuns = Get-Seguro {
        @($erros | Group-Object ProviderName, Id | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
            $m = ("$($_.Group[0].Message)" -split "`r?`n")[0].Trim(); if ($m.Length -gt 110) { $m = $m.Substring(0, 110) + '…' }
            "$($_.Count)x $($_.Group[0].ProviderName) $($_.Group[0].Id): $m"
        }) -join ' | '
    }
    # dispositivos com erro de verdade (22 = desativado de proposito e 45 = desconectado ficam de fora)
    $d.driversProblema = Get-Seguro {
        $nomes = @{ 1 = 'mal configurado'; 3 = 'driver corrompido'; 10 = 'não inicia'; 18 = 'reinstalar driver'; 19 = 'registro com defeito'; 28 = 'sem driver'; 31 = 'não funciona'; 39 = 'driver não carrega'; 43 = 'parou com erro'; 52 = 'driver sem assinatura' }
        @(Get-CimInstance Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0' | Where-Object { $_.ConfigManagerErrorCode -notin 22, 45 } | ForEach-Object {
            $c = [int]$_.ConfigManagerErrorCode; $t = if ($nomes[$c]) { $nomes[$c] } else { "código $c" }
            "$($_.Name) ($t)"
        }) -join ' | '
    }
    # telas azuis: quantas e o codigo de cada uma
    $d.telasAzuis = Get-Seguro {
        $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WER-SystemErrorReporting'; StartTime = $desde } -ErrorAction SilentlyContinue)
        if (-not $ev) { 0 } else { "$($ev.Count) (" + ((@($ev | ForEach-Object { if ($_.Message -match '0x[0-9a-fA-F]{8}') { $Matches[0] } }) | Select-Object -Unique) -join ', ') + ')' }
    }
    $d.programasTravaram = Get-Seguro {
        @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $desde } -MaxEvents 300 -ErrorAction SilentlyContinue |
            ForEach-Object { $_.Properties[0].Value } | Group-Object | Sort-Object Count -Descending | Select-Object -First 5 |
            ForEach-Object { "$($_.Name) $($_.Count)x" }) -join ' | '
    }
    $d.saudeDisco = Get-Seguro {
        $txt = @{ Healthy = 'boa'; Warning = 'ATENÇÃO'; Unhealthy = 'COM DEFEITO' }
        @(Get-Discos | ForEach-Object { $s = "$($_.HealthStatus)"; "$($_.FriendlyName): $(if ($txt[$s]) { $txt[$s] } else { $s })" }) -join ' | '
    }
    $d
}

# $extra: campos a mais (ex.: @{ tempoTotalMin = 12.5; maisDemorados = 'Office 8 min | ...' })
function Send-Relatorio($tipo, $resultado, $falhas, $pendencias, $versao, $extra) {
    try {
        $d = [ordered]@{
            chave      = 'valory-pcs-1'
            computador = $env:COMPUTERNAME
            usuario    = $env:USERNAME
            tipo       = $tipo
            resultado  = $resultado
            falhas     = @($falhas) -join ' | '
            pendencias = @($pendencias) -join ' | '
            versao     = $versao
        }
        $diag = Get-Diagnostico; foreach ($k in $diag.Keys) { $d[$k] = $diag[$k] }
        if ($extra) { foreach ($k in $extra.Keys) { $d[$k] = $extra[$k] } }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $corpo = [Text.Encoding]::UTF8.GetBytes(($d | ConvertTo-Json -Compress))
        $resp = Invoke-RestMethod -Uri $UrlRelatorio -Method Post -Body $corpo -ContentType 'application/json; charset=utf-8' -TimeoutSec 30
        "$resp" -like 'ok*'   # 'ok novo' / 'ok atualizado' (linha do inventario)
    } catch { $false }
}
