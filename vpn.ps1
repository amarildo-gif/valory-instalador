# VPN da Valory: os atalhos "Ligar VPN", "Desligar VPN" e "Status VPN" da Area de Trabalho chamam este arquivo
# (copiado pelo instalador para C:\ProgramData\Valory). Liga e desliga o tunel do WireGuard sem ser administrador:
# o instalador deu a quem entra no Windows so a permissao de ligar e desligar esse servico.
param([ValidateSet('Ligar', 'Desligar', 'Status')]$Acao = 'Status')
Add-Type -AssemblyName System.Windows.Forms
[Net.ServicePointManager]::SecurityProtocol = 'Tls12'
$svc = 'WireGuardTunnel$Valory'
$erro = ''
try {
    if ($Acao -eq 'Ligar')    { Start-Service $svc -ErrorAction Stop; Start-Sleep 4 }
    if ($Acao -eq 'Desligar') { Stop-Service  $svc -ErrorAction Stop; Start-Sleep 2 }
} catch { $erro = "Erro: $($_.Exception.Message)`n`n" }
$st = (Get-Service $svc -ErrorAction SilentlyContinue).Status
$ip = try { Invoke-RestMethod 'https://api.ipify.org' -TimeoutSec 8 } catch { 'sem internet' }
$ok = ($st -eq 'Running' -and $ip -eq '186.214.203.153')
if ($ok) { $txt = "VPN LIGADA`nIP: $ip (Valory)" }
elseif ($st -eq 'Running') { $txt = "VPN ligada, mas o IP esta $ip.`nClique em Desligar VPN e avise o suporte." }
elseif (-not $st) { $txt = "A VPN nao esta instalada neste computador.`nAvise o suporte." }
else { $txt = "VPN DESLIGADA`nIP: $ip" }
$icone = if ($ok) { 'Information' } else { 'Warning' }
[System.Windows.Forms.MessageBox]::Show($erro + $txt, 'VPN Valory', 'OK', $icone) | Out-Null
