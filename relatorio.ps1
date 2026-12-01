# Envia um resumo deste computador para a planilha "Computadores Valory" (Google, conta amarildo@).
# So ENVIA: o computador nunca recebe comando por aqui. Sem internet ou com erro, segue em silencio.
# Usado pelo instalador (fim da instalacao) e pela atualizacao semanal (atualizar.ps1).
# O receptor (Apps Script) fica em Valory\instalador-pcs-relatorios, fora deste repositorio.
# Arquivo em UTF-8 COM BOM (tem acentos).
$UrlRelatorio = 'https://script.google.com/macros/s/AKfycbwGv4oq9X3QBFsBiNcWfc_fE_h3y9KlOmsh9kyX-0LYS5u2EyYYTT3VKkXYCsYrYkyV/exec'

# Uma coleta que falhar vira '' e nao derruba as outras.
function Get-Seguro([scriptblock]$bloco) { try { & $bloco } catch { '' } }

# Saude do computador nos ultimos 7 dias (so le; roda em poucos segundos).
function Get-Diagnostico {
    $desde = (Get-Date).AddDays(-7)
    $erros = @(Get-WinEvent -FilterHashtable @{ LogName = 'System', 'Application'; Level = 1, 2; StartTime = $desde } -MaxEvents 2000 -ErrorAction SilentlyContinue)
    [ordered]@{
        # inventario: quem usa (digitado na tela do app ou no Preparar Windows) e o hardware
        responsavel       = Get-Seguro { $f = Join-Path $env:ProgramData 'Valory\responsavel.txt'; if (Test-Path -LiteralPath $f) { "$(Get-Content -LiteralPath $f -TotalCount 1)".Trim() } else { '' } }
        modelo            = Get-Seguro { $c = Get-CimInstance Win32_ComputerSystem; "$($c.Manufacturer) $($c.Model)".Trim() }
        # numero de serie (na Dell, o Service Tag); valores genericos de placa-mae viram vazio
        numeroSerie       = Get-Seguro { $n = "$((Get-CimInstance Win32_BIOS).SerialNumber)".Trim(); if ($n -match '^(To be filled.*|Default string|System Serial Number|0+|None)?$') { '' } else { $n } }
        processador       = Get-Seguro { ("$((Get-CimInstance Win32_Processor | Select-Object -First 1).Name)" -replace '\s+', ' ').Trim() }
        memoriaGB         = Get-Seguro { [math]::Round(((Get-CimInstance Win32_PhysicalMemory | Measure-Object Capacity -Sum).Sum) / 1GB) }
        armazenamento     = Get-Seguro { @(Get-PhysicalDisk | ForEach-Object { "$($_.MediaType) $([math]::Round($_.Size / 1GB)) GB ($($_.FriendlyName))" }) -join ' | ' }
        discoLivreGB      = Get-Seguro { [math]::Round((Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='C:'").FreeSpace / 1GB, 1) }
        errosWindows7d    = @($erros | Where-Object LogName -eq 'System').Count
        desligamentos7d   = Get-Seguro { @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 41; StartTime = $desde } -MaxEvents 99 -ErrorAction SilentlyContinue).Count }
        windows           = Get-Seguro { $os = Get-CimInstance Win32_OperatingSystem; "$($os.Caption) $($os.Version)" }
        # os 5 erros que mais se repetem (Sistema + Aplicativos), com a 1a linha da mensagem
        errosComuns       = Get-Seguro {
            @($erros | Group-Object ProviderName, Id | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
                $m = ("$($_.Group[0].Message)" -split "`r?`n")[0].Trim(); if ($m.Length -gt 110) { $m = $m.Substring(0, 110) + '…' }
                "$($_.Count)x $($_.Group[0].ProviderName) $($_.Group[0].Id): $m"
            }) -join ' | '
        }
        # dispositivos com erro de verdade (22 = desativado de proposito e 45 = desconectado ficam de fora)
        driversProblema   = Get-Seguro {
            $nomes = @{ 1 = 'mal configurado'; 3 = 'driver corrompido'; 10 = 'não inicia'; 18 = 'reinstalar driver'; 19 = 'registro com defeito'; 28 = 'sem driver'; 31 = 'não funciona'; 39 = 'driver não carrega'; 43 = 'parou com erro'; 52 = 'driver sem assinatura' }
            @(Get-CimInstance Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0' | Where-Object { $_.ConfigManagerErrorCode -notin 22, 45 } | ForEach-Object {
                $c = [int]$_.ConfigManagerErrorCode; $t = if ($nomes[$c]) { $nomes[$c] } else { "código $c" }
                "$($_.Name) ($t)"
            }) -join ' | '
        }
        # telas azuis: quantas e o codigo de cada uma
        telasAzuis        = Get-Seguro {
            $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WER-SystemErrorReporting'; StartTime = $desde } -ErrorAction SilentlyContinue)
            if (-not $ev) { 0 } else { "$($ev.Count) (" + ((@($ev | ForEach-Object { if ($_.Message -match '0x[0-9a-fA-F]{8}') { $Matches[0] } }) | Select-Object -Unique) -join ', ') + ')' }
        }
        programasTravaram = Get-Seguro {
            @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $desde } -MaxEvents 300 -ErrorAction SilentlyContinue |
                ForEach-Object { $_.Properties[0].Value } | Group-Object | Sort-Object Count -Descending | Select-Object -First 5 |
                ForEach-Object { "$($_.Name) $($_.Count)x" }) -join ' | '
        }
        saudeDisco        = Get-Seguro {
            $txt = @{ Healthy = 'boa'; Warning = 'ATENÇÃO'; Unhealthy = 'COM DEFEITO' }
            @(Get-PhysicalDisk | ForEach-Object { $s = "$($_.HealthStatus)"; "$($_.FriendlyName): $(if ($txt[$s]) { $txt[$s] } else { $s })" }) -join ' | '
        }
    }
}

function Send-Relatorio($tipo, $resultado, $falhas, $pendencias, $versao) {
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
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $corpo = [Text.Encoding]::UTF8.GetBytes(($d | ConvertTo-Json -Compress))
        $resp = Invoke-RestMethod -Uri $UrlRelatorio -Method Post -Body $corpo -ContentType 'application/json; charset=utf-8' -TimeoutSec 30
        "$resp" -like 'ok*'   # 'ok novo' / 'ok atualizado' (linha do inventario)
    } catch { $false }
}
