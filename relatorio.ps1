# Envia um resumo deste computador para a planilha "Computadores Valory" (Google, conta amarildo@).
# So ENVIA: o computador nunca recebe comando por aqui. Sem internet ou com erro, segue em silencio.
# Usado pelo instalador (fim da instalacao) e pela atualizacao semanal (atualizar.ps1).
# O receptor (Apps Script) fica em Valory\instalador-pcs-relatorios, fora deste repositorio.
$UrlRelatorio = 'https://script.google.com/macros/s/AKfycbwGv4oq9X3QBFsBiNcWfc_fE_h3y9KlOmsh9kyX-0LYS5u2EyYYTT3VKkXYCsYrYkyV/exec'

function Send-Relatorio($tipo, $resultado, $falhas, $pendencias, $versao) {
    try {
        $desde = (Get-Date).AddDays(-7)
        $disco = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='C:'"
        $os = Get-CimInstance Win32_OperatingSystem
        $d = [ordered]@{
            chave           = 'valory-pcs-1'
            computador      = $env:COMPUTERNAME
            usuario         = $env:USERNAME
            tipo            = $tipo
            resultado       = $resultado
            falhas          = @($falhas) -join ' | '
            pendencias      = @($pendencias) -join ' | '
            discoLivreGB    = [math]::Round($disco.FreeSpace / 1GB, 1)
            errosWindows7d  = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Level = 1, 2; StartTime = $desde } -MaxEvents 999 -ErrorAction SilentlyContinue).Count
            desligamentos7d = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 41; StartTime = $desde } -MaxEvents 99 -ErrorAction SilentlyContinue).Count
            windows         = "$($os.Caption) $($os.Version)"
            versao          = $versao
        }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $corpo = [Text.Encoding]::UTF8.GetBytes(($d | ConvertTo-Json -Compress))
        $resp = Invoke-RestMethod -Uri $UrlRelatorio -Method Post -Body $corpo -ContentType 'application/json; charset=utf-8' -TimeoutSec 30
        "$resp" -eq 'ok'
    } catch { $false }
}
