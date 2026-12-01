# Tela do instalador Valory. Abre pelo INSTALAR.bat (que pede administrador).
# A lista de programas e a instalacao de cada um ficam no instalar.ps1.
# Arquivo em UTF-8 COM BOM (tem acentos).
# Conferir a janela sem instalar nada (ela abre, clica sozinha, gera tela-1..4.png e ensaio.txt e fecha):
#   powershell -STA -ExecutionPolicy Bypass -File instalador.ps1 -Captura C:\alguma\pasta
# -Auto Expressa: comeca a instalacao sozinha, sem clique (usado depois do Preparar Windows).
param([string]$Captura, [ValidateSet('Expressa', 'Completa')][string]$Auto)

$erroLog = if ($Captura) { Join-Path $Captura 'erro.txt' } else { Join-Path ([Environment]::GetFolderPath('Desktop')) 'ERRO-instalador-valory.txt' }
try {
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. (Join-Path $PSScriptRoot 'instalar.ps1') -Carregar

$xamlTexto = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Instalador Valory" Width="940" Height="680" MinWidth="780" MinHeight="580"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13" Foreground="#191C22">
  <Window.Resources>
    <Style x:Key="Bt" TargetType="Button">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#191C22"/>
      <Setter Property="BorderBrush" Value="#C9CCD3"/>
      <Setter Property="Padding" Value="16,8"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="1" CornerRadius="8" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.85"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="BtPri" TargetType="Button" BasedOn="{StaticResource Bt}">
      <Setter Property="Background" Value="#FF5921"/>
      <Setter Property="BorderBrush" Value="#FF5921"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
    <Style x:Key="Cartao" TargetType="Border">
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#E1E3E8"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="12"/>
      <Setter Property="Padding" Value="16"/>
    </Style>
  </Window.Resources>

  <DockPanel Name="Raiz" Background="#F1F2F5">
    <Border DockPanel.Dock="Top" Background="#191C22" Padding="22,12">
      <StackPanel Orientation="Horizontal">
        <Viewbox Width="32" Height="32">
          <Path Fill="#FF5921" Data="M903 1140 441 426 903 902 1364 426ZM903 1622 203 663 903 1324 1602 663Z"/>
        </Viewbox>
        <StackPanel Margin="12,0,0,0" VerticalAlignment="Center">
          <TextBlock Text="VALORY" Foreground="White" FontSize="17" FontWeight="Bold"/>
          <TextBlock Name="Subtitulo" Text="INSTALADOR" Foreground="#8A8F99" FontSize="10.5"/>
        </StackPanel>
      </StackPanel>
    </Border>

    <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E1E3E8" BorderThickness="0,1,0,0" Padding="22,12">
      <Grid>
        <Button Name="BtVoltar" Style="{StaticResource Bt}" HorizontalAlignment="Left" Content="&#x2190;  Voltar"/>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Center" VerticalAlignment="Center">
          <Ellipse Name="P1" Width="8" Height="8" Margin="3,0"/>
          <Ellipse Name="P2" Width="8" Height="8" Margin="3,0"/>
          <Ellipse Name="P3" Width="8" Height="8" Margin="3,0"/>
        </StackPanel>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
          <Button Name="BtReiniciar" Style="{StaticResource Bt}" Content="Reiniciar agora" Margin="0,0,10,0" Visibility="Collapsed"/>
          <Button Name="BtProximo" Style="{StaticResource BtPri}" Content="Próximo  &#x2192;"/>
        </StackPanel>
      </Grid>
    </Border>

    <Grid Margin="26,20,26,14">
      <!-- Tela 1: tipo de instalacao -->
      <StackPanel Name="Tela1">
        <TextBlock Text="Como quer configurar este computador?" FontSize="20" FontWeight="SemiBold"/>
        <TextBlock Text="Clique numa opção: Completa e Expressa já começam a instalar. Deixe o token A3 desconectado até o fim." Foreground="#5F6470" Margin="0,4,0,14" TextWrapping="Wrap"/>
        <StackPanel Orientation="Horizontal" Margin="0,0,0,16">
          <TextBlock Text="Quem usa este computador?" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,10,0"/>
          <TextBox Name="Responsavel" Width="260" Padding="8,6" BorderBrush="#C9CCD3" VerticalContentAlignment="Center"/>
          <TextBlock Text="ex.: Claudio (vai para o inventário)" Foreground="#8A8F99" VerticalAlignment="Center" Margin="10,0,0,0"/>
        </StackPanel>
        <StackPanel Name="LinhaCodigo" Orientation="Horizontal" Margin="0,-6,0,16" Visibility="Collapsed">
          <TextBlock Text="Código da McAfee:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,10,0"/>
          <TextBox Name="CodigoMcAfee" Width="140" Padding="8,6" BorderBrush="#C9CCD3" VerticalContentAlignment="Center" CharacterCasing="Upper"/>
          <TextBlock Text="peça ao Amarildo · em branco = instala tudo, menos a McAfee" Foreground="#8A8F99" VerticalAlignment="Center" Margin="10,0,0,0"/>
        </StackPanel>
        <UniformGrid Columns="4">
          <Border Name="Card1" Style="{StaticResource Cartao}" Margin="0,0,8,0" Cursor="Hand">
            <StackPanel>
              <TextBlock Text="&#xE7B8;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="26" Foreground="#FF5921"/>
              <TextBlock Text="Completa" FontSize="15" FontWeight="SemiBold" Margin="0,10,0,4"/>
              <TextBlock Name="Desc1" TextWrapping="Wrap" Foreground="#5F6470"/>
            </StackPanel>
          </Border>
          <Border Name="Card2" Style="{StaticResource Cartao}" Margin="4,0,4,0" Cursor="Hand">
            <StackPanel>
              <TextBlock Text="&#xE945;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="26" Foreground="#FF5921"/>
              <TextBlock Text="Expressa" FontSize="15" FontWeight="SemiBold" Margin="0,10,0,4"/>
              <TextBlock Name="Desc2" TextWrapping="Wrap" Foreground="#5F6470"/>
            </StackPanel>
          </Border>
          <Border Name="Card3" Style="{StaticResource Cartao}" Margin="4,0,4,0" Cursor="Hand">
            <StackPanel>
              <TextBlock Text="&#xE9E9;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="26" Foreground="#FF5921"/>
              <TextBlock Text="Personalizada" FontSize="15" FontWeight="SemiBold" Margin="0,10,0,4"/>
              <TextBlock Name="Desc3" TextWrapping="Wrap" Foreground="#5F6470"/>
            </StackPanel>
          </Border>
          <Border Name="Card4" Style="{StaticResource Cartao}" Margin="8,0,0,0" Cursor="Hand">
            <StackPanel>
              <TextBlock Text="&#xE8A5;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="26" Foreground="#FF5921"/>
              <TextBlock Text="Só inventário" FontSize="15" FontWeight="SemiBold" Margin="0,10,0,4"/>
              <TextBlock Text="Manda os dados deste computador para a planilha. Não instala nada." TextWrapping="Wrap" Foreground="#5F6470"/>
            </StackPanel>
          </Border>
        </UniformGrid>
        <TextBlock Name="T1Aviso" Foreground="#96280D" Margin="0,16,0,0" TextWrapping="Wrap"/>
      </StackPanel>

      <!-- Tela 2: escolher os programas -->
      <DockPanel Name="Tela2" Visibility="Collapsed">
        <StackPanel DockPanel.Dock="Top">
          <TextBlock Text="Escolha os programas" FontSize="20" FontWeight="SemiBold"/>
          <TextBlock Name="T2Sub" Foreground="#5F6470" Margin="0,4,0,12"/>
          <Grid Margin="0,0,0,12">
            <StackPanel Orientation="Horizontal">
              <Button Name="BtPadrao" Style="{StaticResource Bt}" Content="Padrão da empresa" Padding="12,6"/>
              <Button Name="BtCompleta" Style="{StaticResource Bt}" Content="Completa" Padding="12,6" Margin="8,0,0,0"/>
              <Button Name="BtLimpar" Style="{StaticResource Bt}" Content="Limpar seleção" Padding="12,6" Margin="8,0,0,0"/>
            </StackPanel>
            <Grid HorizontalAlignment="Right" Width="230">
              <TextBox Name="Busca" Padding="8,6" BorderBrush="#C9CCD3" VerticalContentAlignment="Center"/>
              <TextBlock Name="BuscaDica" Text="Buscar programa" Foreground="#8A8F99" Margin="11,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
            </Grid>
          </Grid>
        </StackPanel>
        <TextBlock Name="T2Aviso" DockPanel.Dock="Bottom" Foreground="#96280D" Margin="0,6,0,0"/>
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
          <WrapPanel Name="Grupos"/>
        </ScrollViewer>
      </DockPanel>

      <!-- Tela 3: instalando -->
      <DockPanel Name="Tela3" Visibility="Collapsed">
        <StackPanel DockPanel.Dock="Top">
          <TextBlock Name="T3Titulo" Text="Instalando" FontSize="20" FontWeight="SemiBold"/>
          <TextBlock Name="T3Sub" Foreground="#5F6470" Margin="0,4,0,10"/>
          <ProgressBar Name="Barra" Height="6" Foreground="#FF5921" Background="#E1E3E8" BorderThickness="0" Margin="0,0,0,12"/>
        </StackPanel>
        <Border Name="Resumo" DockPanel.Dock="Bottom" Style="{StaticResource Cartao}" Margin="0,12,0,0" Padding="16,12" Visibility="Collapsed">
          <StackPanel Name="ResumoLinhas"/>
        </Border>
        <Border Style="{StaticResource Cartao}" Padding="16,6">
          <ScrollViewer VerticalScrollBarVisibility="Auto"><StackPanel Name="Linhas"/></ScrollViewer>
        </Border>
      </DockPanel>
    </Grid>
  </DockPanel>
</Window>
'@

$win = [Windows.Markup.XamlReader]::Parse($xamlTexto)
$ui = @{}
foreach ($m in [regex]::Matches($xamlTexto, ' Name="(\w+)"')) { $ui[$m.Groups[1].Value] = $win.FindName($m.Groups[1].Value) }

$conv = New-Object Windows.Media.BrushConverter
function Get-Cor($hex) { $conv.ConvertFromString($hex) }
function New-Margem($e, $c, $d, $b) { [Windows.Thickness]::new($e, $c, $d, $b) }
function New-Texto($texto, $cor = '#191C22', $tam = 13, $peso = 'Normal') {
    New-Object Windows.Controls.TextBlock -Property @{ Text = $texto; Foreground = (Get-Cor $cor); FontSize = $tam; FontWeight = $peso; TextWrapping = 'Wrap'; VerticalAlignment = 'Center' }
}

$ico = Join-Path $Kit 'icones\valory.ico'
if (Test-Path -LiteralPath $ico) { $win.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri]$ico) }

# Icone do programa: PNG da pasta icones, o V da Valory, ou as iniciais
$GeoV = [Windows.Media.Geometry]::Parse('M903 1140 441 426 903 902 1364 426ZM903 1622 203 663 903 1324 1602 663Z')
function New-Icone($it, [double]$tam = 22) {
    if ($it.Icone -eq 'valory') {
        $p = New-Object Windows.Shapes.Path -Property @{ Data = $GeoV; Fill = (Get-Cor '#FF5921') }
        return (New-Object Windows.Controls.Viewbox -Property @{ Width = $tam; Height = $tam; Child = $p })
    }
    $png = Join-Path $Kit "icones\$($it.Icone).png"
    if ($it.Icone -and (Test-Path -LiteralPath $png)) {
        $bmp = New-Object Windows.Media.Imaging.BitmapImage
        $bmp.BeginInit(); $bmp.UriSource = [Uri]$png; $bmp.CacheOption = 'OnLoad'; $bmp.EndInit()
        $img = New-Object Windows.Controls.Image -Property @{ Source = $bmp; Width = $tam; Height = $tam }
        [Windows.Media.RenderOptions]::SetBitmapScalingMode($img, 'HighQuality')
        return $img
    }
    $ini = (($it.Nome -replace '[^\p{L}\p{N} ]', '').Split(' ', [StringSplitOptions]::RemoveEmptyEntries) | Select-Object -First 2 | ForEach-Object { $_[0] }) -join ''
    $t = New-Object Windows.Controls.TextBlock -Property @{ Text = $ini.ToUpper(); FontSize = 10; FontWeight = 'SemiBold'; Foreground = (Get-Cor '#B5350A'); HorizontalAlignment = 'Center'; VerticalAlignment = 'Center' }
    New-Object Windows.Controls.Border -Property @{ Width = $tam; Height = $tam; CornerRadius = [Windows.CornerRadius]::new(5); Background = (Get-Cor '#FFEEE8'); Child = $t }
}

# Roda um bloco em segundo plano (a tela nao trava)
function New-SegundoPlano($bloco, $argumentos) {
    $iss = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $iss.ExecutionPolicy = 'Bypass'
    $p = [powershell]::Create($iss)
    [void]$p.AddScript($bloco)
    foreach ($a in $argumentos) { [void]$p.AddArgument($a) }
    $p
}

# Versao (o iniciar.ps1 grava a data da versao baixada do GitHub; pelo pen drive nao tem)
$fVersao = Join-Path $PSScriptRoot 'versao.txt'
if (Test-Path -LiteralPath $fVersao) { $ui.Subtitulo.Text = "INSTALADOR  ·  versão de $((Get-Content -LiteralPath $fVersao -TotalCount 1).Trim())" }

# ---------------- Tela 1 ----------------
$ui.Desc1.Text = "Padrão da empresa + extras: Sped Contábil, Tesseract, Python, TreeSize e o token ($(@($Catalogo | Where-Object { $_.Completa }).Count) itens)."
$ui.Desc2.Text = "O padrão da empresa ($(@($Catalogo | Where-Object { $_.Expressa }).Count) itens)."
$ui.Desc3.Text = 'Você marca o que instalar, inclusive Firefox e Brave.'
$cards = @{ 1 = $ui.Card1; 2 = $ui.Card2; 3 = $ui.Card3; 4 = $ui.Card4 }
# Quem usa este computador: fica em ProgramData\Valory\responsavel.txt e vai em todo relatorio (aba Inventario)
$fResp = Join-Path $env:ProgramData 'Valory\responsavel.txt'
if (Test-Path -LiteralPath $fResp) { $ui.Responsavel.Text = "$(Get-Content -LiteralPath $fResp -TotalCount 1)".Trim() }
function Set-Aviso($texto, $cor = '#96280D') { $ui.T1Aviso.Foreground = Get-Cor $cor; $ui.T1Aviso.Text = $texto }
# McAfee pela internet: o arquivo so vem com o codigo da Valory. O campo so aparece quando precisa
# (sem o arquivo no kit, sem codigo gravado pelo Preparar e sem a McAfee da assinatura instalada).
$itMcAfee = $Catalogo | Where-Object Tipo -eq 'mcafee' | Select-Object -First 1
$script:precisaCodigo = [bool]$itMcAfee -and -not (Get-NomeArquivo $itMcAfee) -and -not (Test-Path -LiteralPath $ArqCodigoMcAfee) -and -not (Test-JaInstalado $itMcAfee)
if ($script:precisaCodigo) { $ui.LinhaCodigo.Visibility = 'Visible' }
$script:codigoMcAfee = ''
function Set-Destaque($card, $sim) {
    $card.BorderBrush = Get-Cor $(if ($sim) { '#FF5921' } else { '#E1E3E8' })
    $card.BorderThickness = [Windows.Thickness]::new($(if ($sim) { 2 } else { 1 }))
    $card.Padding = [Windows.Thickness]::new($(if ($sim) { 15 } else { 16 }))
}
# Clicar no cartao ja age: Completa e Expressa comecam a instalar; Personalizada abre a lista; Só inventário envia.
function Invoke-Modo($m) {
    if (-not $script:autoLigado) {   # na instalacao automatica (Preparar Windows) o nome ja veio de la
        $nome = $ui.Responsavel.Text.Trim()
        if (-not $nome) { Set-Aviso 'Digite quem usa este computador (ex.: Claudio) antes de escolher.'; [void]$ui.Responsavel.Focus(); return }
        if (-not $Captura) { try { New-Item -ItemType Directory -Force (Split-Path $fResp) | Out-Null; Set-Content -LiteralPath $fResp -Value $nome } catch { } }
        $script:codigoMcAfee = ''
        $cod = $ui.CodigoMcAfee.Text.Trim()
        if ($script:precisaCodigo -and $cod -and $m -ne 4 -and -not $Captura) {   # confere o codigo antes de comecar
            $win.Cursor = [Windows.Input.Cursors]::Wait
            $v = Test-CodigoMcAfee $cod
            $win.Cursor = $null
            if ($v -eq 'codigo') { Set-Aviso 'Código da McAfee errado. Confira com o Amarildo, ou deixe em branco para instalar tudo menos a McAfee.'; [void]$ui.CodigoMcAfee.Focus(); return }
            if ($v -eq 'aguarde') { Set-Aviso 'Muitas tentativas erradas do código da McAfee: espere 10 minutos.'; return }
            if ($v -eq 'rede') { Set-Aviso 'Sem internet para conferir o código da McAfee. Conecte e clique de novo.'; return }
            $script:codigoMcAfee = $cod
        }
    }
    if ($m -eq 4) { Start-Inventario; return }
    if (-not $script:wingetOk) { return }
    $script:modo = $m
    if ($m -eq 3) { Show-Tela 2 }
    elseif ($m -eq 1) { Start-Instalacao @($Catalogo | Where-Object { $_.Completa }) }
    else { Start-Instalacao @($Catalogo | Where-Object { $_.Expressa }) }
}
# Só inventário: manda o relatorio agora (em segundo plano) e mostra se chegou. Nao instala nada.
function Start-Inventario {
    if ($script:invH) { return }   # ja esta enviando
    if ($Captura) { Set-Aviso '(ensaio: nada enviado)' '#5F6470'; return }
    Set-Aviso 'Enviando os dados deste computador para a planilha…' '#5F6470'
    $script:invPs = New-SegundoPlano { param($kit, $v) . (Join-Path $kit 'instalar.ps1') -Carregar; Send-Relatorio 'Inventário' 'Só inventário (nada instalado)' $null $null $v } @($Kit, $VersaoKit)
    $script:invH = $script:invPs.BeginInvoke()
}
foreach ($k in 1..4) {
    $cards[$k].Tag = $k
    $cards[$k].Add_MouseEnter({ param($s) Set-Destaque $s $true })
    $cards[$k].Add_MouseLeave({ param($s) Set-Destaque $s $false })
    $cards[$k].Add_MouseLeftButtonUp({ param($s, $e) Set-Destaque $s $false; Invoke-Modo $s.Tag })
}
$script:modo = 0

# ---------------- Tela 2 ----------------
$checks = New-Object System.Collections.Generic.List[object]
foreach ($g in $Grupos) {
    $itens = @($Catalogo | Where-Object { $_.Grupo -eq $g }); if (-not $itens) { continue }
    $pilha = New-Object Windows.Controls.StackPanel
    $cab = New-Texto $g '#B5350A' 13 'SemiBold'; $cab.Margin = New-Margem 0 0 0 6
    [void]$pilha.Children.Add($cab)
    foreach ($it in $itens) {
        # icone | nome (quebra linha se for longo) | selo
        $linha = New-Object Windows.Controls.Grid
        $linha.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition -Property @{ Width = [Windows.GridLength]::new(28) }))
        $linha.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition))
        $linha.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition -Property @{ Width = [Windows.GridLength]::Auto }))
        $ic = New-Icone $it 20; $ic.HorizontalAlignment = 'Left'
        [void]$linha.Children.Add($ic)
        $nome = New-Texto $it.Nome; [Windows.Controls.Grid]::SetColumn($nome, 1)
        [void]$linha.Children.Add($nome)
        $selo = New-Texto '' '#8A8F99' 11; $selo.Margin = New-Margem 6 0 0 0; $selo.TextWrapping = 'NoWrap'; [Windows.Controls.Grid]::SetColumn($selo, 2)
        $foraPenDrive = Test-SoPenDrive $it
        if ($foraPenDrive) { $selo.Text = 'só pen drive'; $selo.Foreground = Get-Cor '#8A5300' }
        elseif ($it.Tipo -eq 'mcafee' -and $script:precisaCodigo) { $selo.Text = 'pede o código'; $selo.Foreground = Get-Cor '#8A5300' }
        elseif ($it.Opcional) { $selo.Text = 'opcional' } elseif (-not $it.Expressa) { $selo.Text = 'extra' } elseif ($it.Interativo) { $selo.Text = 'pede cliques'; $selo.Foreground = Get-Cor '#8A5300' }
        [void]$linha.Children.Add($selo)
        $cb = New-Object Windows.Controls.CheckBox -Property @{ Content = $linha; Margin = (New-Margem 0 3 0 3); VerticalContentAlignment = 'Center'; HorizontalContentAlignment = 'Stretch'; IsChecked = [bool]$it.Expressa -and -not $foraPenDrive }
        if ($foraPenDrive) { $cb.IsEnabled = $false; $cb.ToolTip = 'O instalador deste programa fica só no pen drive / pasta Instaladores do Drive' }
        [void]$pilha.Children.Add($cb)
        $checks.Add(@{ It = $it; Check = $cb; Selo = $selo })
    }
    $cartao = New-Object Windows.Controls.Border -Property @{ Style = $win.FindResource('Cartao'); Width = 272; Margin = (New-Margem 0 0 12 12); Padding = (New-Margem 14 12 14 12); Child = $pilha }
    [void]$ui.Grupos.Children.Add($cartao)
}
$ui.T2Sub.Text = 'Conferindo o que já está instalado neste computador…'
function Set-Selecao($regra) { foreach ($c in $checks) { if ($c.Check.IsEnabled) { $c.Check.IsChecked = [bool](& $regra $c.It) } }; $ui.T2Aviso.Text = '' }
$ui.BtPadrao.Add_Click({ Set-Selecao { param($i) $i.Expressa } })     # padrao da empresa = expressa
$ui.BtCompleta.Add_Click({ Set-Selecao { param($i) $i.Completa } })
$ui.BtLimpar.Add_Click({ Set-Selecao { param($i) $false } })
$ui.Busca.Add_TextChanged({
    $q = $ui.Busca.Text.Trim()
    $ui.BuscaDica.Visibility = if ($q) { 'Collapsed' } else { 'Visible' }
    foreach ($c in $checks) { $c.Check.Visibility = if (-not $q -or $c.It.Nome -like "*$q*") { 'Visible' } else { 'Collapsed' } }
})
function Update-Instalados($ids) {
    $n = 0
    foreach ($c in $checks) {
        if (Test-JaInstalado $c.It $ids) {
            $n++; $c.Check.IsChecked = $false; $c.Check.IsEnabled = $false
            $c.Selo.Text = 'instalado'; $c.Selo.Foreground = Get-Cor '#1F7A33'
        }
    }
    $ui.T2Sub.Text = "Já instalados neste computador: $n. Os marcados serão instalados."
}

# ---------------- Tela 3 ----------------
function New-Linhas($fila) {
    $script:fila = $fila; $script:estados = @()
    $ui.Linhas.Children.Clear()
    foreach ($it in $fila) {
        $g = New-Object Windows.Controls.Grid -Property @{ Margin = (New-Margem 0 5 0 5) }
        $g.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition -Property @{ Width = [Windows.GridLength]::new(32) }))
        $g.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition))
        $g.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition -Property @{ Width = [Windows.GridLength]::Auto }))
        $ic = New-Icone $it 22; $ic.HorizontalAlignment = 'Left'
        $nome = New-Texto $it.Nome; [Windows.Controls.Grid]::SetColumn($nome, 1)
        $est = New-Texto 'Na fila' '#8A8F99' 12; $est.Margin = New-Margem 0 0 10 0; [Windows.Controls.Grid]::SetColumn($est, 2)
        [void]$g.Children.Add($ic); [void]$g.Children.Add($nome); [void]$g.Children.Add($est)
        [void]$ui.Linhas.Children.Add($g)
        $script:estados += $est
    }
    $ui.Barra.Maximum = $fila.Count; $ui.Barra.Value = 0
    $ui.Resumo.Visibility = 'Collapsed'
}
function Set-Estado($t, $texto, $cor) { $t.Text = $texto; $t.Foreground = Get-Cor $cor }
function Update-Progresso {
    $s = $script:sync
    for ($i = 0; $i -lt $script:fila.Count; $i++) {
        $t = $script:estados[$i]; $r = $s.Res[$i]
        if ($r) {
            switch ($r.Estado) {
                'ok'     { Set-Estado $t ([char]0x2713 + '  Instalado') '#1F7A33' }
                'tinha'  { Set-Estado $t ([char]0x2713 + '  Já tinha') '#5F6470' }
                'pulado' { Set-Estado $t 'Pulado' '#8A5300'; $t.ToolTip = $r.Detalhe }
                'falhou' { Set-Estado $t ([char]0x2715 + '  Falhou') '#96280D'; $t.ToolTip = $r.Detalhe }
            }
        } elseif ($i -eq $s.Atual -and -not $s.Fim) {
            Set-Estado $t $(if ($script:fila[$i].Interativo) { 'Siga a janela do instalador' } else { 'Instalando…' }) '#D23703'
            if ($script:visto -ne $i) { $script:visto = $i; $t.BringIntoView() }
        }
    }
    $ui.Barra.Value = $s.Res.Count
    $ui.T3Sub.Text = "$($s.Res.Count) de $($script:fila.Count)"
    if ($s.Fim) { Show-Fim }
}
function Show-Fim {
    $script:rodando = $false; $script:fim = $true
    $res = @(for ($i = 0; $i -lt $script:fila.Count; $i++) { $script:sync.Res[$i] })
    $falhas = @(for ($i = 0; $i -lt $res.Count; $i++) { if ($res[$i].Estado -eq 'falhou') { "$($script:fila[$i].Nome): $($res[$i].Detalhe)" } })
    $nOk = @($res | Where-Object { $_.Estado -eq 'ok' }).Count
    $nTinha = @($res | Where-Object { $_.Estado -eq 'tinha' }).Count
    $nPulados = @($res | Where-Object { $_.Estado -eq 'pulado' }).Count + $script:pendFora.Count
    $pend = @($res | ForEach-Object { $_.Pendente } | Where-Object { $_ }) + $script:pendFora + $PendenciasFixas
    $reiniciar = [bool]($res | Where-Object { $_.Reiniciar })
    $ui.T3Titulo.Text = if ($falhas.Count -eq 1) { 'Terminou com 1 falha' } elseif ($falhas) { "Terminou com $($falhas.Count) falhas" } else { 'Pronto' }
    $ui.T3Sub.Text = "Instalados agora: $nOk  " + [char]0x00B7 + "  Já tinha: $nTinha  " + [char]0x00B7 + "  Falharam: $($falhas.Count)" +
        $(if ($nPulados) { "  " + [char]0x00B7 + "  Não instalados: $nPulados (veja abaixo)" } else { '' })
    $ui.ResumoLinhas.Children.Clear()
    if ($falhas) {
        [void]$ui.ResumoLinhas.Children.Add((New-Texto 'Falharam (abra o instalador de novo: o que já foi instalado é pulado)' '#96280D' 13 'SemiBold'))
        foreach ($f in $falhas) { [void]$ui.ResumoLinhas.Children.Add((New-Texto ([char]0x2022 + " $f") '#96280D' 12)) }
    }
    $cab = New-Texto 'Falta fazer à mão' '#191C22' 13 'SemiBold'; if ($falhas) { $cab.Margin = New-Margem 0 8 0 0 }
    [void]$ui.ResumoLinhas.Children.Add($cab)
    foreach ($p in $pend) { [void]$ui.ResumoLinhas.Children.Add((New-Texto ([char]0x2022 + " $p") '#5F6470' 12)) }
    if ($reiniciar) {
        $t = New-Texto 'Reinicie o computador para terminar. Só depois conecte o token A3.' '#D23703' 13 'SemiBold'; $t.Margin = New-Margem 0 8 0 0
        [void]$ui.ResumoLinhas.Children.Add($t)
        $ui.BtReiniciar.Visibility = 'Visible'
    }
    $ui.Resumo.Visibility = 'Visible'
    $ui.BtProximo.Content = 'Concluir'; $ui.BtProximo.IsEnabled = $true
    if (-not $Captura) {   # resumo para a planilha "Computadores Valory", em segundo plano (o ensaio nao manda)
        $nomeModo = @{ 1 = 'Completa'; 2 = 'Expressa'; 3 = 'Personalizada' }[$script:modo]
        $script:envioPs = New-SegundoPlano { param($kit, $t, $r, $f, $p, $v) . (Join-Path $kit 'instalar.ps1') -Carregar; [void](Send-Relatorio $t $r $f $p $v) } `
            @($Kit, "Instalação $nomeModo", "$($ui.T3Titulo.Text). $($ui.T3Sub.Text)", $falhas, $pend, $VersaoKit)
        $script:envio = $script:envioPs.BeginInvoke()
    }
}
function Start-Instalacao($fila) {
    # O que nao tem como instalar por este caminho sai da fila (nao finge que vai instalar) e vai para o resumo.
    $script:pendFora = @()
    $fila = @($fila | Where-Object {
        $motivo = if ($_.Tipo -eq 'mcafee' -and $script:precisaCodigo -and -not $script:codigoMcAfee) {
            'McAfee: não instalada, faltou o código da Valory. Abra o instalador de novo e digite o código (ou use o INSTALAR MCAFEE.bat do pen drive)'
        } elseif (Test-SoPenDrive $_) { "$($_.Nome): só pelo pen drive ou pela pasta Instaladores do Drive" }
        if ($motivo) { $script:pendFora += $motivo; $false } else { $true }
    })
    if (-not $fila) {   # sobrou nada para instalar: avisa na tela em que esta
        $msg = 'Nada para instalar por aqui: ' + ($script:pendFora -join ' ')
        if ($script:tela -eq 2) { $ui.T2Aviso.Text = $msg } else { Set-Aviso $msg }
        return
    }
    New-Linhas $fila
    Show-Tela 3
    $ui.BtProximo.IsEnabled = $false
    $script:sync = [hashtable]::Synchronized(@{ Atual = 0; Fim = $false; Res = [hashtable]::Synchronized(@{}) })
    $script:job = New-SegundoPlano {
        param($kit, $fila, $sync, $codigo)
        . (Join-Path $kit 'instalar.ps1') -Carregar
        $CodigoMcAfee = $codigo   # codigo da McAfee digitado na tela (o Invoke-Item le daqui)
        [void](Initialize-Winget)
        for ($i = 0; $i -lt $fila.Count; $i++) {
            $sync.Atual = $i
            try { $r = Invoke-Item $fila[$i] } catch { $r = @{ Estado = 'falhou'; Detalhe = "$_"; Reiniciar = $false; Pendente = $null } }
            $sync.Res[$i] = $r
        }
        $sync.Fim = $true
    } @($Kit, $fila, $script:sync, $script:codigoMcAfee)
    $script:jobH = $script:job.BeginInvoke()
    $script:rodando = $true
}

# ---------------- Navegacao ----------------
function Show-Tela($n) {
    $script:tela = $n
    $ui.Tela1.Visibility = if ($n -eq 1) { 'Visible' } else { 'Collapsed' }
    $ui.Tela2.Visibility = if ($n -eq 2) { 'Visible' } else { 'Collapsed' }
    $ui.Tela3.Visibility = if ($n -eq 3) { 'Visible' } else { 'Collapsed' }
    foreach ($k in 1..3) { $ui["P$k"].Fill = Get-Cor $(if ($k -eq $n) { '#FF5921' } else { '#C9CCD3' }) }
    $ui.BtVoltar.Visibility = if ($n -eq 2) { 'Visible' } else { 'Hidden' }
    $ui.BtProximo.Visibility = if ($n -eq 1) { 'Hidden' } else { 'Visible' }   # na tela 1 o proprio cartao age
    $ui.BtProximo.Content = switch ($n) { 2 { 'Instalar' } 3 { 'Instalando…' } default { '' } }
}
$ui.BtProximo.Add_Click({
    switch ($script:tela) {
        2 {
            $marcados = @($checks | Where-Object { $_.Check.IsChecked } | ForEach-Object { $_.It })
            if (-not $marcados) { $ui.T2Aviso.Text = 'Marque pelo menos um programa.'; return }
            Start-Instalacao @($Catalogo | Where-Object { $marcados -contains $_ })   # na ordem de instalacao
        }
        3 { if ($script:fim) { $win.Close() } }
    }
})
$ui.BtVoltar.Add_Click({ if ($script:tela -eq 2) { Show-Tela 1 } })
$ui.BtReiniciar.Add_Click({ shutdown.exe /r /t 5 })
$win.Add_Closing({ param($s, $e) if ($script:rodando) { $e.Cancel = $true; $ui.T3Sub.Text = 'Aguarde terminar antes de fechar.' } })

# ---------------- Abrir ----------------
$script:rodando = $false; $script:fim = $false; $script:visto = -1; $script:pendFora = @()
Show-Tela 1
$script:wingetOk = Initialize-Winget
$script:autoLigado = [bool]$Auto -and -not $Captura   # o ensaio nunca instala de verdade (nome diferente de $Auto: PowerShell nao diferencia maiusculas)
if ($script:autoLigado) {
    $script:autoProxima = (Get-Date).AddSeconds(15)
    $ui.T1Aviso.Text = if ($script:wingetOk) { "Instalação $Auto automática: começando…" } else { 'Instalação automática: esperando o Windows deixar o winget pronto (num computador novo leva alguns minutos)…' }
} elseif (-not $script:wingetOk) {
    $ui.T1Aviso.Text = 'O winget não foi encontrado. Abra a Microsoft Store, atualize o "Instalador de Aplicativo" e abra o instalador de novo.'
}
$script:det = New-SegundoPlano { param($kit) . (Join-Path $kit 'instalar.ps1') -Carregar; Get-IdsWinget } @($Kit)
$script:detH = $script:det.BeginInvoke()
$timer = New-Object Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(400)
$timer.Add_Tick({
    if ($script:detH -and $script:detH.IsCompleted) {
        try { Update-Instalados ($script:det.EndInvoke($script:detH))[0] } catch { $ui.T2Sub.Text = 'Não consegui conferir o que já está instalado.' }
        $script:detH = $null
    }
    if ($script:rodando) { Update-Progresso }
    if ($script:invH -and $script:invH.IsCompleted) {   # resposta do "Só inventário"
        $ok = $false; try { $ok = [bool](@($script:invPs.EndInvoke($script:invH))[-1]) } catch { }
        $script:invH = $null
        if ($ok) { Set-Aviso "$([char]0x2713)  Inventário enviado: $($ui.Responsavel.Text.Trim()) já está na planilha. Pode fechar." '#1F7A33' }
        else { Set-Aviso "$([char]0x2715)  Não consegui enviar (sem internet?). Clique em Só inventário de novo." }
    }
    if ($script:autoLigado -and -not $script:autoFeito) {   # -Auto: tenta o winget a cada 15 s e comeca sozinho
        if (-not $script:wingetOk -and (Get-Date) -ge $script:autoProxima) { $script:wingetOk = Initialize-Winget; $script:autoProxima = (Get-Date).AddSeconds(15) }
        if ($script:wingetOk) { $script:autoFeito = $true; Invoke-Modo $(if ($Auto -eq 'Completa') { 1 } else { 2 }) }
    }
})
$timer.Start()

# ---------------- Captura: ensaio da janela de verdade, sem instalar nada ----------------
# Clica sozinho em Personalizada > (espera conferir o que ja tem) > Voltar, simula a instalacao,
# salva tela-1..4.png e ensaio.txt na pasta e fecha.
function Save-Tela($arquivo) {
    $ui.Raiz.UpdateLayout()
    $bmp = [Windows.Media.Imaging.RenderTargetBitmap]::new([int]$ui.Raiz.ActualWidth, [int]$ui.Raiz.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($ui.Raiz)
    $enc = [Windows.Media.Imaging.PngBitmapEncoder]::new(); $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create($arquivo); $enc.Save($fs); $fs.Close()
}
function Invoke-Clique($el) { $el.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
if ($Captura) {
    New-Item -ItemType Directory -Force $Captura | Out-Null
    $script:passo = 0; $script:log = @()
    $ensaio = New-Object Windows.Threading.DispatcherTimer
    $ensaio.Interval = [TimeSpan]::FromMilliseconds(800)
    $ensaio.Add_Tick({
        $script:passo++
        if ($script:passo -eq 1) { Save-Tela (Join-Path $Captura 'tela-1.png'); $script:log += "inicio: tela $script:tela, modo $script:modo" }
        elseif ($script:passo -eq 2) {
            $e = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, [Windows.Input.MouseButton]::Left)
            $e.RoutedEvent = [Windows.UIElement]::MouseLeftButtonUpEvent
            $ui.Responsavel.Text = ''
            $ui.Card3.RaiseEvent($e); $script:log += "sem nome: tela $script:tela (esperado 1), aviso: $($ui.T1Aviso.Text)"
            $ui.Responsavel.Text = 'Ensaio'
            $ui.Card3.RaiseEvent($e); $script:log += "com nome, clique em Personalizada: tela $script:tela (esperado 2, sem Proximo)"
        }
        elseif ($script:passo -eq 3) { }
        elseif ($script:detH -and $script:passo -lt 90) { }   # espera conferir o que ja esta instalado
        else {
            $ensaio.Stop()
            Save-Tela (Join-Path $Captura 'tela-2.png'); $script:log += "tela 2: $($ui.T2Sub.Text)"
            Invoke-Clique $ui.BtVoltar; $script:log += "clique em Voltar: tela $script:tela (esperado 1)"
            # instalacao simulada: nada e instalado de verdade
            $fila = @($Catalogo | Where-Object { $_.Expressa })
            New-Linhas $fila; Show-Tela 3
            $script:sync = @{ Atual = 4; Fim = $false; Res = @{ 0 = @{ Estado = 'ok' }; 1 = @{ Estado = 'tinha' }; 2 = @{ Estado = 'tinha' }; 3 = @{ Estado = 'ok' } } }
            Update-Progresso; Save-Tela (Join-Path $Captura 'tela-3.png')
            for ($i = 0; $i -lt $fila.Count; $i++) { $script:sync.Res[$i] = @{ Estado = $(if ($i % 3) { 'tinha' } else { 'ok' }) } }
            $script:sync.Res[6] = @{ Estado = 'falhou'; Detalhe = 'exemplo de falha (simulada)' }
            $script:sync.Res[4] = @{ Estado = 'ok'; Pendente = 'Chrome: na primeira vez que abrir uma pasta pelo dashboard, marque "Sempre permitir"'; Reiniciar = $true }
            $script:sync.Fim = $true
            Update-Progresso; Save-Tela (Join-Path $Captura 'tela-4.png'); $script:log += "fim simulado: $($ui.T3Titulo.Text) / botao: $($ui.BtProximo.Content)"
            $script:log | Set-Content (Join-Path $Captura 'ensaio.txt') -Encoding UTF8
            Invoke-Clique $ui.BtProximo   # Concluir fecha a janela
        }
    })
    $ensaio.Start()
}

[void]$win.ShowDialog()
if ($script:envio) { [void]$script:envio.AsyncWaitHandle.WaitOne(20000) }   # deixa o resumo terminar de ir para a planilha
if ($script:invH) { [void]$script:invH.AsyncWaitHandle.WaitOne(20000) }     # e o "Só inventário", se fechou antes da resposta

} catch {
    "$(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')  $_`r`n$($_.ScriptStackTrace)" | Out-File -FilePath $erroLog -Encoding UTF8
    throw
}
