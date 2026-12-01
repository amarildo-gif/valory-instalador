# Instala a McAfee da assinatura paga (conta do Gregorio) neste computador. Abra pelo "INSTALAR MCAFEE.bat".
# Se ja houver outra McAfee (a de fabrica, vencida ou na conta errada), abre o desinstalador dela primeiro;
# depois de reiniciar, rode de novo para instalar a da assinatura. Precisa do arquivo extras\McAfee_Installer...exe
# (so no pen drive/Drive: o nome dele traz o codigo da assinatura).
. (Join-Path $PSScriptRoot 'instalar.ps1') -Carregar
$env:VALORY_TROCAR_MCAFEE = '1'   # aqui a troca e de proposito: pode tirar a McAfee que estiver la
$it = $Catalogo | Where-Object Tipo -eq 'mcafee'

Write-Host "`n=== McAFEE DA ASSINATURA - VALORY ===`n" -ForegroundColor Yellow
if (Test-JaInstalado $it) { Write-Host 'Este computador ja tem a McAfee da assinatura (instalada por este kit). Nada a fazer.' -ForegroundColor Green; return }
if (Get-McAfeeInstalada) { Write-Host 'Achei outra McAfee: vai abrir o desinstalador dela. Confirme a remocao na janela da McAfee.' -ForegroundColor Yellow }
else { Write-Host 'Vai abrir o instalador da McAfee da assinatura. Siga a janela dele ate o fim.' -ForegroundColor Yellow }

$r = Invoke-Item $it
switch ($r.Estado) {
    'ok'     { Write-Host "`nPronto: McAfee da assinatura instalada." -ForegroundColor Green }
    'pulado' { Write-Host "`n$($r.Detalhe)." -ForegroundColor Yellow }
    'falhou' { Write-Host "`nNao deu certo: $($r.Detalhe)" -ForegroundColor Red }
    default  { Write-Host "`nNada a fazer." }
}
if ($r.Pendente) { Write-Host $r.Pendente -ForegroundColor Yellow }
if ($r.Reiniciar) { Write-Host 'REINICIE o computador e abra o "INSTALAR MCAFEE.bat" de novo.' -ForegroundColor Yellow }
