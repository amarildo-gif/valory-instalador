# Tela do instalador Valory. Abre pelo INSTALAR.bat ou pelo comando da internet (os dois pedem administrador).
# A lista de programas e a instalacao de cada um ficam no instalar.ps1.
# Arquivo em UTF-8 COM BOM (tem acentos).
#
# REGRA DESTA TELA: nada demorado roda aqui dentro. Conferir o que esta instalado, ler o hardware, conferir o codigo
# da McAfee, instalar e enviar relatorio rodam em SEGUNDO PLANO (New-SegundoPlano) e o relogio da tela so recolhe o
# resultado. Antes a tela ficava parada uns 6 segundos logo depois de abrir.
#
# Ensaio sem instalar nada (abre, clica sozinha, salva tela-1..5.png e ensaio.txt na pasta, fecha):
#   powershell -STA -ExecutionPolicy Bypass -File instalador.ps1 -Captura C:\alguma\pasta
# -Auto Expressa: comeca a instalacao sozinha, sem clique (usado depois do Preparar Windows).
param([string]$Captura, [ValidateSet('Expressa', 'Completa')][string]$Auto)

$relogio = [Diagnostics.Stopwatch]::StartNew()
$erroLog = if ($Captura) { Join-Path $Captura 'erro.txt' } else { Join-Path ([Environment]::GetFolderPath('Desktop')) 'ERRO-instalador-valory.txt' }
try {
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. (Join-Path $PSScriptRoot 'instalar.ps1') -Carregar
$ehAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
Write-Registro "==== instalador aberto | versao $VersaoKit | usuario $env:USERNAME | administrador=$ehAdmin | auto=$Auto | ensaio=$([bool]$Captura)"
$marcaBase = $relogio.ElapsedMilliseconds   # marcas de tempo da abertura (vao para o registro)

$xamlTexto = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Instalador Valory" Width="1060" Height="800" MinWidth="940" MinHeight="600"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13" Foreground="#191C22" UseLayoutRounding="True">
  <Window.Resources>
    <Style x:Key="Bt" TargetType="Button">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#191C22"/>
      <Setter Property="BorderBrush" Value="#C9CCD3"/>
      <Setter Property="Padding" Value="14,7"/>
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
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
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
    <!-- botao de conjunto (Expressa / Completa / Limpar): a cor de "aceso" e posta pelo codigo -->
    <Style x:Key="Chip" TargetType="Button">
      <Setter Property="Background" Value="White"/>
      <Setter Property="Foreground" Value="#191C22"/>
      <Setter Property="BorderBrush" Value="#C9CCD3"/>
      <Setter Property="Padding" Value="14,6"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="1" CornerRadius="16" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.85"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <!-- caixa de marcar laranja -->
    <Style x:Key="Caixa" TargetType="CheckBox">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <Border x:Name="b" Width="16" Height="16" CornerRadius="4" Background="White" BorderBrush="#A5AAB4" BorderThickness="1.3">
              <TextBlock x:Name="v" Text="&#xE73E;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="10" Foreground="White"
                         HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="b" Property="Background" Value="#FF5921"/>
                <Setter TargetName="b" Property="BorderBrush" Value="#FF5921"/>
                <Setter TargetName="v" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Campo" TargetType="TextBox">
      <Setter Property="Padding" Value="9,5"/>
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#C9CCD3"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#FF5921"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Cartao" TargetType="Border">
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#E1E3E8"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="10"/>
    </Style>
  </Window.Resources>

  <Grid Name="Raiz" Background="#F1F2F5">
    <Grid.RowDefinitions><RowDefinition Height="56"/><RowDefinition/></Grid.RowDefinitions>

    <!-- topo -->
    <Border Background="#191C22" Padding="20,0">
      <Grid>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <Path Width="30" Height="26" Stretch="Uniform" Fill="#FF5921" VerticalAlignment="Center"
                Data="M903 1140 441 426 903 902 1364 426ZM903 1622 203 663 903 1324 1602 663Z"/>
          <TextBlock Text="VALORY" Foreground="White" FontSize="17" FontWeight="Bold" Margin="11,0,0,0" VerticalAlignment="Center"/>
          <TextBlock Text="Instalador" Foreground="#8A8F99" Margin="9,2,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
          <TextBlock Text="&#xE7F8;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="15" Foreground="#8A8F99" VerticalAlignment="Center"/>
          <TextBlock Name="CabPc" Foreground="#C9CCD3" FontSize="12" Margin="8,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
      </Grid>
    </Border>

    <Grid Grid.Row="1">
      <Grid.ColumnDefinitions><ColumnDefinition Width="176"/><ColumnDefinition/></Grid.ColumnDefinitions>

      <!-- lateral -->
      <Border Background="White" BorderBrush="#E1E3E8" BorderThickness="0,0,1,0">
        <DockPanel>
          <TextBlock Name="Versao" DockPanel.Dock="Bottom" Foreground="#A5AAB4" FontSize="11" Margin="18,0,8,14" TextWrapping="Wrap"/>
          <StackPanel Margin="0,14,0,0">
            <Border Name="NavProgramas" Height="42" BorderThickness="3,0,0,0" Cursor="Hand" Background="Transparent">
              <StackPanel Orientation="Horizontal" Margin="15,0,0,0" VerticalAlignment="Center">
                <TextBlock Name="NavProgramasIco" Text="&#xE71D;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="16" VerticalAlignment="Center"/>
                <TextBlock Name="NavProgramasTxt" Text="Programas" Margin="11,0,0,0" VerticalAlignment="Center"/>
              </StackPanel>
            </Border>
            <Border Name="NavUsuarios" Height="42" BorderThickness="3,0,0,0" Cursor="Hand" Background="Transparent">
              <StackPanel Orientation="Horizontal" Margin="15,0,0,0" VerticalAlignment="Center">
                <TextBlock Name="NavUsuariosIco" Text="&#xE716;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="16" VerticalAlignment="Center"/>
                <TextBlock Name="NavUsuariosTxt" Text="Usuários" Margin="11,0,0,0" VerticalAlignment="Center"/>
              </StackPanel>
            </Border>
            <Border Name="NavPc" Height="42" BorderThickness="3,0,0,0" Cursor="Hand" Background="Transparent">
              <StackPanel Orientation="Horizontal" Margin="15,0,0,0" VerticalAlignment="Center">
                <TextBlock Name="NavPcIco" Text="&#xE7F8;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="16" VerticalAlignment="Center"/>
                <TextBlock Name="NavPcTxt" Text="Este computador" Margin="11,0,0,0" VerticalAlignment="Center"/>
              </StackPanel>
            </Border>
          </StackPanel>
        </DockPanel>
      </Border>

      <Grid Grid.Column="1">
        <!-- ===== PROGRAMAS ===== -->
        <DockPanel Name="TelaProgramas" Margin="22,16,22,14">
          <Border DockPanel.Dock="Bottom" Style="{StaticResource Cartao}" Padding="18,11" Margin="0,10,0,0">
            <DockPanel>
              <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
                <StackPanel Name="LinhaCodigo" Orientation="Horizontal" Visibility="Collapsed">
                  <TextBlock Text="Código da Valory" Foreground="#5F6470" VerticalAlignment="Center" Margin="0,0,8,0"/>
                  <TextBox Name="CodigoMcAfee" Style="{StaticResource Campo}" Width="112" CharacterCasing="Upper" VerticalAlignment="Center"/>
                </StackPanel>
                <Button Name="BtInstalar" Style="{StaticResource BtPri}" Margin="16,0,0,0" Padding="20,10" FontSize="14" Content="Instalar"/>
              </StackPanel>
              <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                <TextBlock Name="RodTitulo" FontWeight="SemiBold" FontSize="14"/>
                <TextBlock Name="RodSub" Foreground="#5F6470" FontSize="12" Margin="0,2,0,0" TextWrapping="Wrap"/>
              </StackPanel>
            </DockPanel>
          </Border>
          <StackPanel DockPanel.Dock="Top">
            <Grid>
              <StackPanel>
                <TextBlock Text="Programas" FontSize="21" FontWeight="SemiBold"/>
                <TextBlock Text="O que está marcado será instalado. Escolha um conjunto pronto ou marque à mão." Foreground="#5F6470" Margin="0,2,0,0"/>
              </StackPanel>
              <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                <TextBlock Text="Quem usa este computador?" Foreground="#5F6470" VerticalAlignment="Center" Margin="0,0,8,0"/>
                <TextBox Name="Responsavel" Style="{StaticResource Campo}" Width="160"/>
              </StackPanel>
            </Grid>
            <Grid Margin="0,13,0,12">
              <StackPanel Orientation="Horizontal">
                <Button Name="ChipExpressa" Style="{StaticResource Chip}">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="&#xE945;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="13" VerticalAlignment="Center"/>
                    <TextBlock Name="ChipExpressaTxt" Margin="7,0,0,0"/>
                  </StackPanel>
                </Button>
                <Button Name="ChipCompleta" Style="{StaticResource Chip}">
                  <StackPanel Orientation="Horizontal">
                    <TextBlock Text="&#xE7B8;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="13" VerticalAlignment="Center"/>
                    <TextBlock Name="ChipCompletaTxt" Margin="7,0,0,0"/>
                  </StackPanel>
                </Button>
                <Button Name="ChipLimpar" Style="{StaticResource Chip}" Content="Limpar tudo"/>
              </StackPanel>
              <Grid HorizontalAlignment="Right" Width="170">
                <TextBox Name="Busca" Style="{StaticResource Campo}" Padding="30,5,9,5"/>
                <TextBlock Text="&#xE721;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="12" Foreground="#8A8F99" Margin="11,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
                <TextBlock Name="BuscaDica" Text="Buscar" Foreground="#8A8F99" Margin="32,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
              </Grid>
            </Grid>
          </StackPanel>
          <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
            <Grid VerticalAlignment="Top">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
              <StackPanel Name="Col1" Margin="0,0,5,0"/>
              <StackPanel Name="Col2" Grid.Column="1" Margin="5,0,5,0"/>
              <StackPanel Name="Col3" Grid.Column="2" Margin="5,0,0,0"/>
            </Grid>
          </ScrollViewer>
        </DockPanel>

        <!-- ===== INSTALANDO ===== -->
        <DockPanel Name="TelaInstalando" Margin="22,16,22,14" Visibility="Collapsed">
          <StackPanel DockPanel.Dock="Top">
            <Grid>
              <StackPanel Margin="0,0,150,0">
                <TextBlock Name="InstTitulo" FontSize="21" FontWeight="SemiBold"/>
                <TextBlock Name="InstSub" Foreground="#5F6470" Margin="0,2,0,0" TextWrapping="Wrap"/>
              </StackPanel>
              <StackPanel HorizontalAlignment="Right" VerticalAlignment="Center">
                <TextBlock Name="InstTempo" FontSize="20" FontWeight="SemiBold" HorizontalAlignment="Right"/>
                <TextBlock Text="tempo desta instalação" Foreground="#8A8F99" FontSize="11.5" HorizontalAlignment="Right"/>
              </StackPanel>
            </Grid>
            <ProgressBar Name="Barra" Height="7" Foreground="#FF5921" Background="#E1E3E8" BorderThickness="0" Margin="0,14,0,14"/>
          </StackPanel>
          <Border DockPanel.Dock="Bottom" Style="{StaticResource Cartao}" Padding="18,11" Margin="0,12,0,0">
            <DockPanel>
              <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,8,0,0">
                <Button Name="BtRegistro" Style="{StaticResource Bt}" Content="Ver registro" Padding="12,6"/>
                <Button Name="BtReiniciar" Style="{StaticResource Bt}" Content="Reiniciar agora" Margin="8,0,0,0" Visibility="Collapsed"/>
                <Button Name="BtConcluir" Style="{StaticResource BtPri}" Content="Concluir" Margin="8,0,0,0" Visibility="Collapsed"/>
              </StackPanel>
              <ScrollViewer MaxHeight="170" VerticalScrollBarVisibility="Auto"><StackPanel Name="ResumoLinhas" Margin="0,0,14,0"/></ScrollViewer>
            </DockPanel>
          </Border>
          <Border Style="{StaticResource Cartao}" Padding="18,8,8,8" VerticalAlignment="Top">
            <ScrollViewer VerticalScrollBarVisibility="Auto"><StackPanel Name="Linhas" Margin="0,0,14,0"/></ScrollViewer>
          </Border>
        </DockPanel>

        <!-- ===== ESTE COMPUTADOR ===== -->
        <StackPanel Name="TelaPc" Margin="22,16,22,14" Visibility="Collapsed">
          <TextBlock Text="Este computador" FontSize="21" FontWeight="SemiBold"/>
          <TextBlock Text="Os dados que vão para o inventário da Valory (planilha Computadores Valory, aba Inventário)." Foreground="#5F6470" Margin="0,2,0,14" TextWrapping="Wrap"/>
          <Border Style="{StaticResource Cartao}" Padding="18,10" Margin="0,0,0,12"><StackPanel Name="PcLinhas"/></Border>
          <Border Style="{StaticResource Cartao}" Padding="18,11">
            <DockPanel>
              <Button Name="BtInventario" DockPanel.Dock="Right" Style="{StaticResource BtPri}" Content="Enviar inventário agora" VerticalAlignment="Center" Margin="12,0,0,0"/>
              <StackPanel VerticalAlignment="Center">
                <TextBlock Text="Inventário" FontWeight="SemiBold" FontSize="14"/>
                <TextBlock Name="PcAviso" Foreground="#5F6470" FontSize="12" Margin="0,2,0,0" TextWrapping="Wrap"/>
              </StackPanel>
            </DockPanel>
          </Border>
        </StackPanel>

        <!-- ===== USUARIOS ===== -->
        <StackPanel Name="TelaTrava" Margin="22,16,22,14" Visibility="Collapsed">
          <TextBlock Text="Usuários" FontSize="21" FontWeight="SemiBold"/>
          <TextBlock Text="Área do administrador: contas, senha do suporte e nome do computador." Foreground="#5F6470" Margin="0,2,0,14" TextWrapping="Wrap"/>
          <Border Style="{StaticResource Cartao}" Padding="18,14" HorizontalAlignment="Left">
            <StackPanel>
              <TextBlock Text="Digite o código da Valory para abrir" Foreground="#B83A0E" FontWeight="SemiBold" FontSize="14"/>
              <StackPanel Orientation="Horizontal" Margin="0,10,0,0">
                <PasswordBox Name="TravaCodigo" Width="230" Padding="8,5" VerticalContentAlignment="Center"/>
                <Button Name="BtTrava" Style="{StaticResource BtPri}" Content="Abrir" Margin="12,0,0,0"/>
              </StackPanel>
              <TextBlock Text="É o mesmo código usado para instalar a McAfee. Vale até fechar o instalador." Foreground="#5F6470" FontSize="12" Margin="0,10,0,0" TextWrapping="Wrap"/>
              <TextBlock Name="TravaAviso" FontSize="12.5" Margin="0,6,0,0" TextWrapping="Wrap" Foreground="#96280D"/>
            </StackPanel>
          </Border>
        </StackPanel>
        <ScrollViewer Name="TelaUsuarios" Visibility="Collapsed" VerticalScrollBarVisibility="Auto">
        <StackPanel Margin="22,16,22,14">
          <TextBlock Text="Usuários" FontSize="21" FontWeight="SemiBold"/>
          <TextBlock Text="Quem entra neste computador. O administrador da Valory redefine senhas e libera instalações." Foreground="#5F6470" Margin="0,2,0,14" TextWrapping="Wrap"/>
          <Border Style="{StaticResource Cartao}" Padding="18,12" Margin="0,0,0,12">
            <StackPanel>
              <TextBlock Text="Administrador da Valory" Foreground="#B83A0E" FontWeight="SemiBold" FontSize="14"/>
              <DockPanel Margin="0,10,0,0">
                <Button Name="BtAdminValory" DockPanel.Dock="Right" Style="{StaticResource BtPri}" Content="Incluir como administrador" VerticalAlignment="Center" Margin="12,0,0,0"/>
                <Border Width="38" Height="38" CornerRadius="19" Background="#FFEEE8" VerticalAlignment="Center">
                  <TextBlock Text="&#xEA18;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="17" Foreground="#D23703" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                </Border>
                <StackPanel Margin="12,0,0,0" VerticalAlignment="Center">
                  <TextBlock Name="AdmConta" FontWeight="SemiBold" FontSize="14"/>
                  <TextBlock Name="AdmSituacao" FontSize="12" Margin="0,2,0,0" TextWrapping="Wrap"/>
                </StackPanel>
              </DockPanel>
              <Border Background="#F4F5F7" CornerRadius="6" Padding="12,8" Margin="0,10,0,0">
                <TextBlock Name="AdmDica" Foreground="#5F6470" FontSize="12" TextWrapping="Wrap"/>
              </Border>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Cartao}" Padding="18,12" Margin="0,0,0,12">
            <StackPanel>
              <TextBlock Text="Suporte sem ninguém no computador (RustDesk)" Foreground="#B83A0E" FontWeight="SemiBold" FontSize="14"/>
              <TextBlock Name="SupSituacao" FontSize="12.5" Margin="0,6,0,0" TextWrapping="Wrap"/>
              <DockPanel Margin="0,10,0,0">
                <Button Name="BtSuporte" DockPanel.Dock="Right" Style="{StaticResource BtPri}" Content="Gravar senha fixa" VerticalAlignment="Center" Margin="12,0,0,0"/>
                <StackPanel Orientation="Horizontal">
                  <TextBlock Text="Senha fixa" Foreground="#5F6470" VerticalAlignment="Center" Margin="0,0,8,0"/>
                  <PasswordBox Name="SupSenha" Width="150" Padding="8,5" VerticalContentAlignment="Center"/>
                  <TextBlock Text="Repita" Foreground="#5F6470" VerticalAlignment="Center" Margin="16,0,8,0"/>
                  <PasswordBox Name="SupRepete" Width="150" Padding="8,5" VerticalContentAlignment="Center"/>
                </StackPanel>
              </DockPanel>
              <TextBlock Text="A mesma senha em todos os PCs da Valory: só você sabe. Ela vai direto para o RustDesk (que guarda cifrada); não fica em arquivo nem na planilha. Na tomada o PC deixa de dormir." Foreground="#5F6470" FontSize="12" Margin="0,8,0,0" TextWrapping="Wrap"/>
              <TextBlock Name="SupAviso" FontSize="12.5" Margin="0,6,0,0" TextWrapping="Wrap"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Cartao}" Padding="18,12" Margin="0,0,0,12">
            <StackPanel>
              <TextBlock Text="Contas deste computador" Foreground="#B83A0E" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,6"/>
              <StackPanel Name="ContasLinhas"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Cartao}" Padding="18,12" Margin="0,0,0,12">
            <StackPanel>
              <TextBlock Text="Novo colaborador" Foreground="#B83A0E" FontWeight="SemiBold" FontSize="14"/>
              <DockPanel Margin="0,10,0,0">
                <Button Name="BtCriarUsuario" DockPanel.Dock="Right" Style="{StaticResource BtPri}" Content="Criar usuário" VerticalAlignment="Center" Margin="12,0,0,0"/>
                <StackPanel Orientation="Horizontal">
                  <TextBlock Text="Nome" Foreground="#5F6470" VerticalAlignment="Center" Margin="0,0,8,0"/>
                  <TextBox Name="NovoNome" Style="{StaticResource Campo}" Width="190"/>
                  <TextBlock Text="Usuário" Foreground="#5F6470" VerticalAlignment="Center" Margin="16,0,8,0"/>
                  <TextBox Name="NovoUsuario" Style="{StaticResource Campo}" Width="150" CharacterCasing="Lower"/>
                </StackPanel>
              </DockPanel>
              <TextBlock Text="Ele cria a própria senha no primeiro acesso (o Windows pede a senha atual: deixar em branco)  ·  entra como usuário padrão: usa tudo, mas instalar programa pede o administrador" Foreground="#5F6470" FontSize="12" Margin="0,10,0,0" TextWrapping="Wrap"/>
              <TextBlock Name="UsuAviso" FontSize="12.5" Margin="0,8,0,0" TextWrapping="Wrap"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Cartao}" Padding="18,12">
            <StackPanel>
              <TextBlock Text="Nome deste computador" Foreground="#B83A0E" FontWeight="SemiBold" FontSize="14"/>
              <TextBlock Name="PcNomeAtual" FontSize="12.5" Margin="0,6,0,0" TextWrapping="Wrap"/>
              <DockPanel Margin="0,10,0,0">
                <Button Name="BtRenomear" DockPanel.Dock="Right" Style="{StaticResource BtPri}" Content="Renomear" VerticalAlignment="Center" Margin="12,0,0,0"/>
                <StackPanel Orientation="Horizontal">
                  <TextBlock Text="Nome novo" Foreground="#5F6470" VerticalAlignment="Center" Margin="0,0,8,0"/>
                  <TextBox Name="NovoPcNome" Style="{StaticResource Campo}" Width="190" CharacterCasing="Upper" MaxLength="15"/>
                </StackPanel>
              </DockPanel>
              <TextBlock Text="Até 15 caracteres: letras sem acento, números e hífen  ·  passa a valer depois de reiniciar o computador" Foreground="#5F6470" FontSize="12" Margin="0,10,0,0" TextWrapping="Wrap"/>
              <TextBlock Name="PcNomeAviso" FontSize="12.5" Margin="0,8,0,0" TextWrapping="Wrap"/>
            </StackPanel>
          </Border>
        </StackPanel>
        </ScrollViewer>
      </Grid>
    </Grid>

    <!-- escolha do plano de fundo (abre ao clicar em "imagem 1 · trocar") -->
    <Popup Name="PopFundo" StaysOpen="False" Placement="Mouse" AllowsTransparency="True">
      <Border Style="{StaticResource Cartao}" Padding="12" Margin="6">
        <StackPanel>
          <TextBlock Text="Qual imagem fica de plano de fundo?" FontWeight="SemiBold" Margin="2,0,0,8"/>
          <StackPanel Name="PopFundoLista" Orientation="Horizontal"/>
        </StackPanel>
      </Border>
    </Popup>
  </Grid>
</Window>
'@

$win = [Windows.Markup.XamlReader]::Parse($xamlTexto)
$ui = @{}
foreach ($m in [regex]::Matches($xamlTexto, ' Name="(\w+)"')) { $ui[$m.Groups[1].Value] = $win.FindName($m.Groups[1].Value) }
$marcaDesenho = $relogio.ElapsedMilliseconds
# cabe em tela pequena (notebook 1366x768)
$area = [Windows.SystemParameters]::WorkArea
$win.Width = [Math]::Max(940, [Math]::Min(1060, $area.Width - 20)); $win.Height = [Math]::Max(600, [Math]::Min(800, $area.Height - 20))

# Aqui os objetos da tela sao criados com ::new() e nao com New-Object: montar a lista caiu de 0,6 s para bem menos.
$conv = [Windows.Media.BrushConverter]::new()
$cores = @{}
function Get-Cor($hex) {   # cada cor e criada uma vez so e reaproveitada
    if (-not $cores.ContainsKey($hex)) { $pincel = $conv.ConvertFromString($hex); $pincel.Freeze(); $cores[$hex] = $pincel }
    $cores[$hex]
}
function New-Margem($e, $c, $d, $b) { [Windows.Thickness]::new($e, $c, $d, $b) }
function New-Texto($texto, $cor = '#191C22', $tam = 13, $peso = 'Normal') {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = $texto; $t.Foreground = Get-Cor $cor; $t.FontSize = $tam; $t.FontWeight = $peso; $t.TextWrapping = 'Wrap'; $t.VerticalAlignment = 'Center'
    $t
}
function New-Coluna($largura) {   # numero = largura fixa; 'Auto'; $null = o que sobrar
    $col = [Windows.Controls.ColumnDefinition]::new()
    if ($largura -eq 'Auto') { $col.Width = [Windows.GridLength]::Auto } elseif ($largura) { $col.Width = [Windows.GridLength]::new($largura) }
    $col
}
$FonteIcones = [Windows.Media.FontFamily]::new('Segoe Fluent Icons, Segoe MDL2 Assets')
function New-Glifo($hex, $tam, $cor) {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = [string][char][Convert]::ToInt32($hex, 16); $t.FontFamily = $FonteIcones; $t.FontSize = $tam; $t.Foreground = Get-Cor $cor; $t.HorizontalAlignment = 'Left'; $t.VerticalAlignment = 'Center'
    $t
}

$ico = Join-Path $Kit 'icones\valory.ico'
if (Test-Path -LiteralPath $ico) { $win.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri]$ico) }

# Icone do item: desenho da fonte do Windows (Glifo), o V da Valory, PNG da pasta icones, ou as iniciais
$GeoV = [Windows.Media.Geometry]::Parse('M903 1140 441 426 903 902 1364 426ZM903 1622 203 663 903 1324 1602 663Z')
function New-Icone($it, [double]$tam = 18) {
    if ($it.Glifo) { return (New-Glifo $it.Glifo ($tam - 3) '#5F6470') }
    if ($it.Icone -eq 'valory') {
        $v = [Windows.Shapes.Path]::new()
        $v.Data = $GeoV; $v.Fill = Get-Cor '#FF5921'; $v.Stretch = 'Uniform'; $v.Width = $tam - 2; $v.Height = $tam - 4; $v.HorizontalAlignment = 'Left'; $v.VerticalAlignment = 'Center'
        return $v
    }
    if ($it.Icone) {
        if (-not $imagens.ContainsKey($it.Icone)) {   # cada PNG e lido uma vez (o V e o Driver Booster aparecem em mais de uma linha)
            $png = Join-Path $Kit "icones\$($it.Icone).png"
            $imagens[$it.Icone] = if (Test-Path -LiteralPath $png) {
                $bmp = [Windows.Media.Imaging.BitmapImage]::new()
                $bmp.BeginInit(); $bmp.UriSource = [Uri]$png; $bmp.CacheOption = 'OnLoad'; $bmp.EndInit(); $bmp.Freeze(); $bmp
            }
        }
        if ($imagens[$it.Icone]) {
            $img = [Windows.Controls.Image]::new()
            $img.Source = $imagens[$it.Icone]; $img.Width = $tam; $img.Height = $tam; $img.HorizontalAlignment = 'Left'; $img.VerticalAlignment = 'Center'
            [Windows.Media.RenderOptions]::SetBitmapScalingMode($img, 'HighQuality')
            return $img
        }
    }
    $ini = (($it.Nome -replace '[^\p{L}\p{N} ]', '').Split(' ', [StringSplitOptions]::RemoveEmptyEntries) | Select-Object -First 2 | ForEach-Object { $_[0] }) -join ''
    $t = New-Texto $ini.ToUpper() '#B5350A' 8.5 'SemiBold'; $t.HorizontalAlignment = 'Center'
    $caixinha = [Windows.Controls.Border]::new()
    $caixinha.Width = $tam; $caixinha.Height = $tam; $caixinha.CornerRadius = [Windows.CornerRadius]::new(4); $caixinha.Background = Get-Cor '#FFEEE8'; $caixinha.Child = $t
    $caixinha.HorizontalAlignment = 'Left'; $caixinha.VerticalAlignment = 'Center'
    $caixinha
}
$imagens = @{}

# Roda um bloco em segundo plano (a tela nao trava). Devolve o objeto; chame .BeginInvoke() e recolha no relogio.
function New-SegundoPlano($bloco, $argumentos) {
    $iss = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $iss.ExecutionPolicy = 'Bypass'
    $p = [powershell]::Create($iss)
    [void]$p.AddScript($bloco)
    foreach ($a in $argumentos) { [void]$p.AddArgument($a) }
    $p
}

# ---------------- estado ----------------
$script:autoLigado = [bool]$Auto -and -not $Captura   # o ensaio nunca instala de verdade
$script:situacao = $null        # resultado da conferencia (o que esta instalado etc.)
$script:hardware = $null
$script:precisaCodigo = $false  # McAfee pela internet: so vem com o codigo da Valory
$script:codigoMcAfee = ''
$script:fundo = 1               # imagem do plano de fundo escolhida (1 a 4)
$script:tela = 'programas'
$script:rodando = $false; $script:fim = $false; $script:visto = -1; $script:pendFora = @(); $script:emLote = $false
$script:maiorTravada = 0; $script:ultimoPulso = $null

$ui.CabPc.Text = $env:COMPUTERNAME
$ui.Versao.Text = if ($VersaoKit -eq 'pen drive') { 'versão do pen drive' } else { "versão de $VersaoKit" }
$fResp = Join-Path $env:ProgramData 'Valory\responsavel.txt'
if (Test-Path -LiteralPath $fResp) { $ui.Responsavel.Text = "$(Get-Content -LiteralPath $fResp -TotalCount 1)".Trim() }

# ---------------- lista de programas ----------------
function Set-AvisoRodape($texto, $cor = '#96280D') { $ui.RodSub.Foreground = Get-Cor $cor; $ui.RodSub.Text = $texto }

# Uma linha da lista: caixa | icone | nome | selo. Clicar em qualquer ponto da linha marca/desmarca.
function New-LinhaItem($it) {
    $grade = [Windows.Controls.Grid]::new()
    $grade.Margin = New-Margem 0 2.5 0 2.5; $grade.Background = [Windows.Media.Brushes]::Transparent; $grade.Cursor = [Windows.Input.Cursors]::Hand
    foreach ($larg in 24, 26, $null, 'Auto') { $grade.ColumnDefinitions.Add((New-Coluna $larg)) }
    $caixa = [Windows.Controls.CheckBox]::new()
    $caixa.Style = $estiloCaixa; $caixa.IsChecked = [bool]$it.Expressa; $caixa.HorizontalAlignment = 'Left'; $caixa.VerticalAlignment = 'Center'
    $feito = New-Glifo 'E73E' 13 '#1F7A33'; $feito.Margin = New-Margem 1 0 0 0; $feito.Visibility = 'Collapsed'
    $icone = New-Icone $it 18; [Windows.Controls.Grid]::SetColumn($icone, 1)
    $nome = New-Texto $it.Nome; [Windows.Controls.Grid]::SetColumn($nome, 2)
    $selo = New-Texto '' '#8A8F99' 11; $selo.Margin = New-Margem 6 0 0 0; $selo.TextWrapping = 'NoWrap'; [Windows.Controls.Grid]::SetColumn($selo, 3)
    foreach ($el in $caixa, $feito, $icone, $nome, $selo) { [void]$grade.Children.Add($el) }
    # Estado: livre (da para marcar) | instalado | fora (so pelo pen drive). Padrao/PadraoCompleta = o que cada conjunto marca.
    $linha = @{ It = $it; Grade = $grade; Caixa = $caixa; Feito = $feito; Nome = $nome; Selo = $selo; Estado = 'livre'; Padrao = [bool]$it.Expressa; PadraoCompleta = [bool]$it.Completa }
    if ($it.Opcional) { $selo.Text = 'opcional' } elseif (-not $it.Expressa) { $selo.Text = 'extra' } elseif ($it.Interativo) { $selo.Text = 'pede cliques'; $selo.Foreground = Get-Cor '#8A5300' }
    $grade.Tag = $linha
    $grade.add_MouseLeftButtonUp($aoClicarLinha); $caixa.add_Checked($aoMarcar); $caixa.add_Unchecked($aoMarcar)
    $linha
}
# os mesmos dois "ouvintes" servem para todas as linhas (criar um por linha custava tempo na abertura)
$aoClicarLinha = [Windows.Input.MouseButtonEventHandler] { param($s, $e) $l = $s.Tag; if ($l.Estado -eq 'livre') { $l.Caixa.IsChecked = -not $l.Caixa.IsChecked } }
$aoMarcar = [Windows.RoutedEventHandler] { Update-Rodape }

$estiloCaixa = $win.FindResource('Caixa'); $estiloCartao = $win.FindResource('Cartao')
# Tres colunas, como na imagem aprovada. Grupo novo que nao estiver aqui vai para a terceira.
$colunasGrupos = @(@('Navegadores', 'Google', 'Escritório e comunicação'), @('Trabalho', 'Ajustes do Windows'), @('Utilitários', 'Valory', 'Componentes técnicos'))
$colunasGrupos[2] += @($Grupos | Where-Object { $nomeGrupo = $_; -not ($colunasGrupos | ForEach-Object { $_ } | Where-Object { $_ -eq $nomeGrupo }) })
$paineis = $ui.Col1, $ui.Col2, $ui.Col3
$linhas = New-Object System.Collections.Generic.List[object]
$linhaFundo = $null; $linhaMcAfee = $null; $script:listaPronta = $false
# A lista (meio segundo para montar) e montada DEPOIS de a janela aparecer: a janela abre mais cedo e a lista entra em seguida.
# Uma coluna por vez, para a tela continuar respondendo entre uma e outra.
function Build-Coluna($n) {
    foreach ($grupo in $colunasGrupos[$n]) {
        $itens = @($Catalogo | Where-Object { $_.Grupo -eq $grupo }); if (-not $itens) { continue }
        $pilha = [Windows.Controls.StackPanel]::new()
        $cab = New-Texto $grupo '#B5350A' 13 'SemiBold'; $cab.Margin = New-Margem 0 0 0 5
        [void]$pilha.Children.Add($cab)
        foreach ($it in $itens) { $l = New-LinhaItem $it; $linhas.Add($l); [void]$pilha.Children.Add($l.Grade) }
        $cartao = [Windows.Controls.Border]::new()
        $cartao.Style = $estiloCartao; $cartao.Padding = New-Margem 14 10 14 9; $cartao.Margin = New-Margem 0 0 0 10; $cartao.Child = $pilha
        [void]$paineis[$n].Children.Add($cartao)
    }
}
function Complete-Lista {
    $script:linhaFundo = $linhas | Where-Object { $_.It.Tipo -eq 'fundo' } | Select-Object -First 1
    $script:linhaMcAfee = $linhas | Where-Object { $_.It.Tipo -eq 'mcafee' } | Select-Object -First 1
    $script:linhaVpn = $linhas | Where-Object { $_.It.Tipo -eq 'vpn' } | Select-Object -First 1
    $script:vpnExiste = [bool](Get-Service 'WireGuardTunnel$Valory' -ErrorAction SilentlyContinue) -or (Test-Path -LiteralPath (Join-Path $env:ProgramFiles 'WireGuard\Data\Configurations\Valory.conf.dpapi'))   # ja tem o tunel: so permissao e atalhos, sem codigo
    if ($linhaFundo) {   # "imagem 1 · trocar": clique abre as 4 miniaturas
        $linhaFundo.Selo.Foreground = Get-Cor '#B5350A'; $linhaFundo.Selo.Cursor = [Windows.Input.Cursors]::Hand
        $linhaFundo.Selo.ToolTip = 'Clique para escolher entre as 4 imagens'
        $linhaFundo.Selo.Add_MouseLeftButtonUp({ param($s, $e) if ($linhaFundo.Estado -eq 'livre') { Show-Fundos; $e.Handled = $true } })
        Update-Fundos
    }
    $script:listaPronta = $true
    Update-Rodape
}

function Set-Chip($botao, $aceso) {
    $botao.Background = Get-Cor $(if ($aceso) { '#FF5921' } else { '#FFFFFF' })
    $botao.BorderBrush = Get-Cor $(if ($aceso) { '#FF5921' } else { '#C9CCD3' })
    $botao.Foreground = Get-Cor $(if ($aceso) { '#FFFFFF' } else { '#191C22' })
    $botao.FontWeight = if ($aceso) { 'SemiBold' } else { 'Normal' }
}
# Rodape da lista: quantos marcados, botao Instalar, qual conjunto esta aceso, campo do codigo da McAfee.
function Update-Rodape {
    if ($script:emLote) { return }
    $livres = @($linhas | Where-Object { $_.Estado -eq 'livre' })
    $n = @($livres | Where-Object { $_.Caixa.IsChecked }).Count
    $nInst = @($linhas | Where-Object { $_.Estado -eq 'instalado' }).Count
    $ui.RodSub.Foreground = Get-Cor '#5F6470'
    if (-not $script:situacao) {
        $ui.RodTitulo.Text = 'Conferindo o que já está neste computador…'
        $ui.RodSub.Text = 'Leva poucos segundos. Você já pode digitar o nome e escolher os programas.'
    } else {
        $ui.RodTitulo.Text = if ($n -eq 1) { '1 item marcado para instalar' } else { "$n itens marcados para instalar" }
        $ui.RodSub.Text = if (-not $script:situacao.Winget) { 'O winget não foi encontrado: abra a Microsoft Store, atualize o "Instalador de Aplicativo" e abra o instalador de novo.' }
                          elseif ($nInst -eq 1) { '1 já está neste computador e fica como está.' } elseif ($nInst) { "$nInst já estão neste computador e ficam como estão." } else { '' }
        if (-not $script:situacao.Winget) { $ui.RodSub.Foreground = Get-Cor '#96280D' }
    }
    $ui.BtInstalar.Content = if ($n -eq 1) { 'Instalar 1 item' } else { "Instalar $n itens" }
    $ui.BtInstalar.IsEnabled = [bool]$script:situacao -and [bool]$script:situacao.Winget -and $n -gt 0 -and -not $script:codH
    $igualExpressa = $n -gt 0 -and -not ($livres | Where-Object { [bool]$_.Caixa.IsChecked -ne $_.Padrao })
    $igualCompleta = $n -gt 0 -and -not $igualExpressa -and -not ($livres | Where-Object { [bool]$_.Caixa.IsChecked -ne $_.PadraoCompleta })
    Set-Chip $ui.ChipExpressa $igualExpressa; Set-Chip $ui.ChipCompleta $igualCompleta
    $pedeVpn = $linhaVpn -and -not $script:vpnExiste -and $linhaVpn.Estado -eq 'livre' -and $linhaVpn.Caixa.IsChecked   # VPN nova: o numero vem da planilha, com o codigo
    $ui.LinhaCodigo.Visibility = if ($pedeVpn -or ($script:precisaCodigo -and $linhaMcAfee -and $linhaMcAfee.Estado -eq 'livre' -and $linhaMcAfee.Caixa.IsChecked)) { 'Visible' } else { 'Collapsed' }
}
function Set-Selecao($qual) {   # 'expressa' | 'completa' | 'nada'
    $script:emLote = $true
    foreach ($l in $linhas) {
        if ($l.Estado -ne 'livre') { continue }
        $l.Caixa.IsChecked = if ($qual -eq 'expressa') { $l.Padrao } elseif ($qual -eq 'completa') { $l.PadraoCompleta } else { $false }
    }
    $script:emLote = $false
    Update-Rodape
}
$ui.ChipExpressaTxt.Text = "Expressa · padrão da empresa ($(@($Catalogo | Where-Object { $_.Expressa }).Count))"
$ui.ChipCompletaTxt.Text = "Completa ($(@($Catalogo | Where-Object { $_.Completa }).Count))"
$ui.ChipExpressa.Add_Click({ Set-Selecao 'expressa' })
$ui.ChipCompleta.Add_Click({ Set-Selecao 'completa' })
$ui.ChipLimpar.Add_Click({ Set-Selecao 'nada' })
$ui.Busca.Add_TextChanged({
    $q = $ui.Busca.Text.Trim()
    $ui.BuscaDica.Visibility = if ($q) { 'Collapsed' } else { 'Visible' }
    foreach ($l in $linhas) { $l.Grade.Visibility = if (-not $q -or $l.It.Nome -like "*$q*") { 'Visible' } else { 'Collapsed' } }
})

# Plano de fundo: "imagem N · trocar" abre as 4 miniaturas
function Update-Fundos {
    foreach ($b in $ui.PopFundoLista.Children) { $b.BorderBrush = Get-Cor $(if ($b.Tag -eq $script:fundo) { '#FF5921' } else { '#E1E3E8' }) }
    if ($linhaFundo -and $linhaFundo.Estado -eq 'livre') { $linhaFundo.Selo.Text = "imagem $script:fundo · trocar" }
}
function Show-Fundos {
    if ($ui.PopFundoLista.Children.Count -eq 0) {
        foreach ($num in 1..4) {
            $arq = Join-Path $Kit "fundos\valory-$num.jpg"; if (-not (Test-Path -LiteralPath $arq)) { continue }
            $bmp = New-Object Windows.Media.Imaging.BitmapImage
            $bmp.BeginInit(); $bmp.UriSource = [Uri]$arq; $bmp.DecodePixelWidth = 340; $bmp.CacheOption = 'OnLoad'; $bmp.EndInit()
            $img = New-Object Windows.Controls.Image -Property @{ Source = $bmp; Width = 170; Height = 106; Stretch = 'UniformToFill' }
            $b = New-Object Windows.Controls.Border -Property @{ Child = $img; BorderThickness = [Windows.Thickness]::new(3); Margin = (New-Margem 2 0 2 0); Cursor = [Windows.Input.Cursors]::Hand; Tag = $num }
            $b.Add_MouseLeftButtonUp({ param($s, $e) $script:fundo = [int]$s.Tag; Update-Fundos; $ui.PopFundo.IsOpen = $false; $e.Handled = $true })
            [void]$ui.PopFundoLista.Children.Add($b)
        }
    }
    Update-Fundos
    $ui.PopFundo.IsOpen = $true
}

# Aplica na lista o resultado da conferencia (ela rodou em segundo plano; aqui e so pintar)
function Set-Situacao($s) {
    $script:situacao = $s
    $script:precisaCodigo = [bool]$s.PrecisaCodigo
    $script:emLote = $true
    foreach ($l in $linhas) {
        $x = $s.Itens[$l.It.Nome]
        if ($x.Instalado) {
            $l.Estado = 'instalado'; $l.Caixa.IsChecked = $false; $l.Caixa.Visibility = 'Collapsed'; $l.Feito.Visibility = 'Visible'
            $l.Nome.Foreground = Get-Cor '#8A8F99'; $l.Selo.Text = 'instalado'; $l.Selo.Foreground = Get-Cor '#1F7A33'
            $l.Selo.Cursor = $null; $l.Selo.ToolTip = $null; $l.Grade.Cursor = $null
        } elseif ($x.SoPenDrive) {
            $l.Estado = 'fora'; $l.Caixa.IsChecked = $false; $l.Caixa.IsEnabled = $false; $l.Grade.Cursor = $null
            $l.Nome.Foreground = Get-Cor '#8A8F99'; $l.Selo.Text = 'só pen drive'; $l.Selo.Foreground = Get-Cor '#8A5300'
            $l.Grade.ToolTip = 'O instalador deste programa fica só no pen drive / pasta Instaladores do Drive'
        } elseif ($l.It.Tipo -eq 'mcafee') {
            if ($s.McAfeeAntiga) {
                # Ja ha uma McAfee que nao foi posta por este instalador (de fabrica ou de outra conta). So troca se a pessoa marcar.
                $l.Selo.Text = 'troca a antiga'; $l.Selo.Foreground = Get-Cor '#8A5300'
                $l.Grade.ToolTip = 'Este computador já tem uma McAfee que não é a da assinatura (de fábrica ou de outra conta). Marque para tirar a antiga e pôr a da assinatura: pede reinício no meio.'
                $l.Padrao = $script:autoLigado; $l.PadraoCompleta = $script:autoLigado; $l.Caixa.IsChecked = $script:autoLigado
            } elseif ($s.PrecisaCodigo) { $l.Selo.Text = 'pede o código'; $l.Selo.Foreground = Get-Cor '#8A5300' }
        }
    }
    $script:emLote = $false
    Update-Rodape
}

# ---------------- instalando ----------------
function New-Linhas {
    $script:linhasInst = @()
    $ui.Linhas.Children.Clear()
    foreach ($it in $script:fila) {
        $grade = New-Object Windows.Controls.Grid -Property @{ Margin = (New-Margem 0 5 0 5) }
        foreach ($larg in 32, $null, 'Auto', 86) { $grade.ColumnDefinitions.Add((New-Coluna $larg)) }
        $icone = New-Icone $it 20
        $nome = New-Texto $it.Nome; [Windows.Controls.Grid]::SetColumn($nome, 1)
        $est = New-Texto $(if ($it.Interativo) { 'Na fila · vai pedir cliques' } else { 'Na fila' }) '#8A8F99' 12.5; $est.TextWrapping = 'NoWrap'; [Windows.Controls.Grid]::SetColumn($est, 2)
        $tempo = New-Texto '' '#8A8F99' 12; $tempo.HorizontalAlignment = 'Right'; [Windows.Controls.Grid]::SetColumn($tempo, 3)
        foreach ($el in $icone, $nome, $est, $tempo) { [void]$grade.Children.Add($el) }
        [void]$ui.Linhas.Children.Add($grade)
        $script:linhasInst += @{ Estado = $est; Tempo = $tempo; Fechada = $false }
    }
    $ui.Barra.Maximum = [Math]::Max(1, $script:fila.Count); $ui.Barra.Value = 0
    $ui.InstTitulo.Text = if ($script:fila.Count -eq 1) { 'Instalando 1 item' } else { "Instalando $($script:fila.Count) itens" }
    $ui.ResumoLinhas.Children.Clear()
    [void]$ui.ResumoLinhas.Children.Add((New-Texto 'No fim: resumo com o tempo de cada programa' '#191C22' 13 'SemiBold'))
    [void]$ui.ResumoLinhas.Children.Add((New-Texto 'Os tempos também vão para a planilha, para comparar os computadores.' '#5F6470' 12))
    $ui.BtConcluir.Visibility = 'Collapsed'; $ui.BtReiniciar.Visibility = 'Collapsed'
}
function Set-Estado($t, $texto, $cor) { $t.Text = $texto; $t.Foreground = Get-Cor $cor }
function Update-Progresso {
    $s = $script:sync; $total = $script:fila.Count
    for ($i = 0; $i -lt $total; $i++) {
        $l = $script:linhasInst[$i]; $r = $s.Res[$i]
        if ($r) {
            if ($l.Fechada) { continue }
            $l.Fechada = $true
            switch ($r.Estado) {
                'ok'     { Set-Estado $l.Estado ([char]0x2713 + '  Instalado') '#1F7A33' }
                'tinha'  { Set-Estado $l.Estado ([char]0x2713 + '  Já tinha') '#5F6470' }
                'pulado' { $d = "$($r.Detalhe)"; if ($d.Length -gt 58) { $d = $d.Substring(0, 57) + '…' }; Set-Estado $l.Estado $(if ($d) { "Não instalado · $d" } else { 'Não instalado' }) '#8A5300'; $l.Estado.ToolTip = $r.Detalhe }
                'falhou' { Set-Estado $l.Estado ([char]0x2715 + '  Falhou') '#96280D'; $l.Estado.ToolTip = $r.Detalhe }
            }
            $l.Tempo.Text = if ($r.Estado -in 'ok', 'falhou' -or $r.Segundos -ge 5) { Format-Tempo $r.Segundos } else { '' }
        } elseif ($i -eq $s.Atual -and -not $s.Fim) {
            Set-Estado $l.Estado $(if ($script:fila[$i].Interativo) { 'Siga a janela do instalador' } else { 'Instalando…' }) '#D23703'
            $l.Tempo.Text = Format-Tempo ((Get-Date) - $s.Inicio).TotalSeconds
            if ($script:visto -ne $i) { $script:visto = $i; $l.Estado.BringIntoView() }
        }
    }
    $feitos = $s.Res.Count
    $ui.Barra.Value = $feitos
    $ui.InstTempo.Text = Format-Tempo ((Get-Date) - $script:inicioInst).TotalSeconds
    $ui.InstSub.Text = "Item $([Math]::Min($feitos + 1, $total)) de $total  ·  pode continuar usando o computador"
    if ($s.Fim) { Show-Fim }
}
function Show-Fim {
    $script:rodando = $false; $script:fim = $true
    $segTotal = ((Get-Date) - $script:inicioInst).TotalSeconds
    $res = @(for ($i = 0; $i -lt $script:fila.Count; $i++) { $script:sync.Res[$i] })
    $falhas = @(); $pulados = @(); $tempos = @()
    for ($i = 0; $i -lt $res.Count; $i++) {
        $nomeItem = $script:fila[$i].Nome
        if ($res[$i].Estado -eq 'falhou') { $falhas += "${nomeItem}: $($res[$i].Detalhe)" }
        if ($res[$i].Estado -eq 'pulado' -and -not $res[$i].Pendente) { $pulados += "${nomeItem}: $($res[$i].Detalhe)" }
        if ($res[$i].Estado -eq 'ok') { $tempos += @{ Nome = $nomeItem; Seg = [int]$res[$i].Segundos } }
    }
    $nOk = @($res | Where-Object { $_.Estado -eq 'ok' }).Count
    $nTinha = @($res | Where-Object { $_.Estado -eq 'tinha' }).Count
    $nPulados = @($res | Where-Object { $_.Estado -eq 'pulado' }).Count + $script:pendFora.Count
    # as pendencias gerais (CertiPlugin, logins) so aparecem numa instalacao grande, nao ao instalar 1 ou 2 itens
    $pend = @(@($res | ForEach-Object { $_.Pendente }) + $script:pendFora + $(if ($script:fila.Count -ge 8) { $PendenciasFixas }) | Where-Object { $_ })
    $pedeReinicio = [bool]($res | Where-Object { $_.Reiniciar })
    $ponto = '  ' + [char]0x00B7 + '  '
    $ui.InstTitulo.Text = if ($falhas.Count -eq 1) { 'Terminou com 1 falha' } elseif ($falhas) { "Terminou com $($falhas.Count) falhas" } else { 'Pronto' }
    $ui.InstSub.Text = "Instalados agora: $nOk${ponto}Já tinha: $nTinha${ponto}Falharam: $($falhas.Count)" + $(if ($nPulados) { "${ponto}Não instalados: $nPulados (veja abaixo)" } else { '' })
    $ui.InstTempo.Text = Format-Tempo $segTotal
    $ui.Barra.Value = $ui.Barra.Maximum
    $ui.ResumoLinhas.Children.Clear()
    function Add-Bloco($titulo, $itens, $cor, $corTitulo) {
        if (-not $itens) { return }
        $cab = New-Texto $titulo $corTitulo 13 'SemiBold'; if ($ui.ResumoLinhas.Children.Count) { $cab.Margin = New-Margem 0 8 0 0 }
        [void]$ui.ResumoLinhas.Children.Add($cab)
        foreach ($x in $itens) { [void]$ui.ResumoLinhas.Children.Add((New-Texto ([char]0x2022 + " $x") $cor 12)) }
    }
    Add-Bloco 'Falharam (abra o instalador de novo: o que já foi instalado é pulado)' $falhas '#96280D' '#96280D'
    Add-Bloco 'Não instalados' $pulados '#8A5300' '#8A5300'
    Add-Bloco 'Falta fazer à mão' $pend '#5F6470' '#191C22'
    $lentos = @($tempos | Sort-Object { $_.Seg } -Descending | Select-Object -First 3 | ForEach-Object { "$($_.Nome) $(Format-Tempo $_.Seg)" })
    Add-Bloco "Tempo total: $(Format-Tempo $segTotal)" $(if ($lentos) { , ("Mais demorados: " + ($lentos -join ', ')) }) '#5F6470' '#191C22'
    if ($pedeReinicio) {
        $t = New-Texto 'Reinicie o computador para terminar. Só depois conecte o token A3.' '#D23703' 13 'SemiBold'; $t.Margin = New-Margem 0 8 0 0
        [void]$ui.ResumoLinhas.Children.Add($t)
        $ui.BtReiniciar.Visibility = 'Visible'
    }
    $ui.BtConcluir.Visibility = 'Visible'
    Write-Registro "fim da instalacao: $nOk instalados, $nTinha ja tinha, $($falhas.Count) falharam, $nPulados nao instalados, em $(Format-Tempo $segTotal)"
    if (-not $Captura) {   # resumo para a planilha "Computadores Valory", em segundo plano (o ensaio nao manda)
        $extra = @{ tempoTotalMin = [math]::Round($segTotal / 60, 1); maisDemorados = ($lentos -join ' | ') }
        $script:envioPs = New-SegundoPlano { param($kit, $t, $r, $f, $p, $v, $x) . (Join-Path $kit 'instalar.ps1') -Carregar; [void](Send-Relatorio $t $r $f $p $v $x) } `
            @($Kit, "Instalação $script:nomeModo", "$($ui.InstTitulo.Text). $($ui.InstSub.Text)", ($falhas + $pulados), $pend, $VersaoKit, $extra)
        $script:envio = $script:envioPs.BeginInvoke()
    }
}
# Instala o que esta em $script:fila, em segundo plano. A tela acompanha pelo $script:sync.
function Start-Instalacao {
    if (-not $script:fila -or $Captura) { return }
    $trocarMcAfee = [bool]($script:fila | Where-Object { $_.Tipo -eq 'mcafee' }) -and [bool]$script:situacao.McAfeeAntiga
    New-Linhas
    Show-Tela 'instalando'
    $script:inicioInst = Get-Date; $script:visto = -1
    $script:sync = [hashtable]::Synchronized(@{ Atual = 0; Inicio = (Get-Date); Fim = $false; Res = [hashtable]::Synchronized(@{}) })
    Write-Registro "instalacao ($script:nomeModo): $($script:fila.Count) itens: $(($script:fila | ForEach-Object { $_.Nome }) -join ', ')"
    $script:job = New-SegundoPlano {
        param($kit, $fila, $sync, $codigo, $fundo, $trocar)
        . (Join-Path $kit 'instalar.ps1') -Carregar
        $CodigoMcAfee = $codigo     # codigo da McAfee digitado na tela (o Invoke-Item le daqui)
        $FundoEscolhido = $fundo    # imagem do plano de fundo escolhida na tela
        if ($trocar) { $env:VALORY_TROCAR_MCAFEE = '1' }   # a pessoa marcou "troca a antiga"
        [void](Initialize-Winget)
        for ($i = 0; $i -lt $fila.Count; $i++) {
            $sync.Atual = $i; $sync.Inicio = Get-Date
            $cron = [Diagnostics.Stopwatch]::StartNew()
            try { $r = Invoke-Item $fila[$i] } catch { $r = @{ Estado = 'falhou'; Detalhe = "$_"; Reiniciar = $false; Pendente = $null } }
            $r.Segundos = [int]$cron.Elapsed.TotalSeconds
            Write-Registro "item: $($fila[$i].Nome) -> $($r.Estado) em $($r.Segundos) s $($r.Detalhe)"
            $sync.Res[$i] = $r
        }
        $env:VALORY_TROCAR_MCAFEE = ''
        $sync.Fim = $true
    } @($Kit, $script:fila, $script:sync, $script:codigoMcAfee, $script:fundo, $trocarMcAfee)
    $script:jobH = $script:job.BeginInvoke()
    $script:rodando = $true
}
# Clique em "Instalar": confere o nome, monta a fila na ordem de instalacao e, se precisar, confere o codigo da McAfee
function Start-Fluxo {
    if ($script:rodando -or $script:fim -or $script:codH) { return }
    $marcados = @($linhas | Where-Object { $_.Estado -eq 'livre' -and $_.Caixa.IsChecked } | ForEach-Object { $_.It })
    if (-not $marcados) { return }
    if (-not $script:autoLigado) {   # na instalacao automatica (Preparar Windows) o nome ja veio de la
        $quem = $ui.Responsavel.Text.Trim()
        if (-not $quem) { Set-AvisoRodape 'Digite quem usa este computador (ex.: Claudio), lá em cima, antes de instalar.'; [void]$ui.Responsavel.Focus(); return }
        if (-not $Captura) { try { New-Item -ItemType Directory -Force (Split-Path $fResp) | Out-Null; Set-Content -LiteralPath $fResp -Value $quem } catch { } }
    }
    $script:fila = @($Catalogo | Where-Object { $marcados -contains $_ })   # na ordem de instalacao
    $script:pendFora = @(); $script:codigoMcAfee = ''
    $igualPadrao = -not ($linhas | Where-Object { $_.Estado -eq 'livre' -and [bool]$_.Caixa.IsChecked -ne $_.Padrao })
    $script:nomeModo = if ($igualPadrao) { 'Expressa' } elseif (-not ($linhas | Where-Object { $_.Estado -eq 'livre' -and [bool]$_.Caixa.IsChecked -ne $_.PadraoCompleta })) { 'Completa' } else { 'Personalizada' }
    # McAfee pela internet e VPN nova pedem o codigo da Valory (o mesmo campo)
    $pedem = @($script:fila | Where-Object { ($_.Tipo -eq 'mcafee' -and $script:precisaCodigo) -or ($_.Tipo -eq 'vpn' -and -not $script:vpnExiste) })
    if ($pedem) {
        $cod = $ui.CodigoMcAfee.Text.Trim()
        $nomes = ($pedem | ForEach-Object { if ($_.Tipo -eq 'vpn') { 'a VPN' } else { 'a McAfee' } }) -join ' e '
        if ($script:autoLigado) {   # sem ninguem para digitar: instala o resto e avisa no resumo
            $script:fila = @($script:fila | Where-Object { $pedem -notcontains $_ })
            $script:pendFora += "Não instalei $nomes, faltou o código da Valory. Abra o instalador de novo, marque e digite o código"
        } elseif (-not $cod) {
            Set-AvisoRodape "Digite o código da Valory (peça ao Amarildo) ou desmarque $nomes."; [void]$ui.CodigoMcAfee.Focus(); return
        } elseif (-not $Captura) {   # confere em segundo plano; o relogio continua daqui
            Set-AvisoRodape 'Conferindo o código da Valory…' '#5F6470'
            $script:codTexto = $cod
            $script:codPs = New-SegundoPlano { param($kit, $c) . (Join-Path $kit 'instalar.ps1') -Carregar; Test-CodigoMcAfee $c } @($Kit, $cod)
            $script:codH = $script:codPs.BeginInvoke()
            $ui.BtInstalar.IsEnabled = $false
            return
        }
    }
    Start-Instalacao
}
$ui.BtInstalar.Add_Click({ Start-Fluxo })
$ui.BtConcluir.Add_Click({ $win.Close() })
$ui.BtReiniciar.Add_Click({ shutdown.exe /r /t 5 })
$ui.BtRegistro.Add_Click({ $arq = Get-ArquivoRegistro; if ($arq) { Start-Process notepad.exe -ArgumentList "`"$arq`"" } })

# ---------------- este computador ----------------
function Update-TelaPc {
    $ui.PcLinhas.Children.Clear()
    $h = $script:hardware
    if (-not $h) { [void]$ui.PcLinhas.Children.Add((New-Texto 'Lendo os dados deste computador…' '#5F6470')); return }
    $quem = $ui.Responsavel.Text.Trim()
    $dados = [ordered]@{
        'Quem usa' = $(if ($quem) { $quem } else { '(digite na tela Programas)' }); 'Nome do computador' = $env:COMPUTERNAME; 'Marca e modelo' = $h.modelo
        'Número de série' = $h.numeroSerie; 'Processador' = $h.processador; 'Memória' = "$($h.memoriaGB) GB"; 'Armazenamento' = $h.armazenamento
        'Espaço livre (C:)' = "$($h.discoLivreGB) GB"; 'Windows' = $h.windows; 'Usuário do Windows' = $env:USERNAME
        'ID do suporte (RustDesk)' = $(if ($h.suporteId) { $h.suporteId } else { '(RustDesk não instalado)' })
    }
    foreach ($chave in $dados.Keys) {
        $grade = New-Object Windows.Controls.Grid -Property @{ Margin = (New-Margem 0 5 0 5) }
        foreach ($larg in 170, $null) { $grade.ColumnDefinitions.Add((New-Coluna $larg)) }
        $valor = New-Texto "$($dados[$chave])"; [Windows.Controls.Grid]::SetColumn($valor, 1)
        [void]$grade.Children.Add((New-Texto $chave '#5F6470')); [void]$grade.Children.Add($valor)
        [void]$ui.PcLinhas.Children.Add($grade)
    }
}
function Set-AvisoPc($texto, $cor = '#5F6470') { $ui.PcAviso.Foreground = Get-Cor $cor; $ui.PcAviso.Text = $texto }
Set-AvisoPc 'Manda os dados acima para a planilha, sem instalar nada. Também vai sozinho em toda instalação e toda segunda-feira.'
$ui.BtInventario.Add_Click({
    if ($script:invH) { return }
    $quem = $ui.Responsavel.Text.Trim()
    if (-not $quem) { Set-AvisoPc 'Digite quem usa este computador na tela Programas (lá em cima) antes de enviar.' '#96280D'; return }
    if ($Captura) { Set-AvisoPc '(ensaio: nada enviado)'; return }
    try { New-Item -ItemType Directory -Force (Split-Path $fResp) | Out-Null; Set-Content -LiteralPath $fResp -Value $quem } catch { }
    Set-AvisoPc 'Enviando os dados deste computador para a planilha…'
    $ui.BtInventario.IsEnabled = $false
    $script:invPs = New-SegundoPlano { param($kit, $v) . (Join-Path $kit 'instalar.ps1') -Carregar; Send-Relatorio 'Inventário' 'Só inventário (nada instalado)' $null $null $v } @($Kit, $VersaoKit)
    $script:invH = $script:invPs.BeginInvoke()
})

# ---------------- usuarios (so a mao: nenhuma instalacao mexe em contas) ----------------
function Set-AvisoUsu($texto, $cor = '#5F6470') { $ui.UsuAviso.Foreground = Get-Cor $cor; $ui.UsuAviso.Text = $texto }
function Invoke-Acao($acao, $usuario, $nome) {
    if ($Captura) {   # ensaio: confere o nome de verdade, mas nao muda conta nenhuma
        $motivo = if ($acao -eq 'criar') { $m = Test-NomeUsuario $usuario @(Get-ContasLocais); if (-not $m -and -not "$nome".Trim()) { 'Digite o nome da pessoa.' } else { $m } }
        $r = if ($motivo) { @{ Ok = $false; Msg = $motivo } } else { @{ Ok = $true; Msg = "(ensaio: nada feito) $acao $usuario" } }
    } else { $r = Invoke-AcaoUsuario $acao $usuario $nome }
    Write-Registro "usuarios: $acao $usuario -> $(if ($r.Ok) { 'ok' } else { 'recusado' }): $($r.Msg)"
    Update-TelaUsuarios
    Set-AvisoUsu "$(if ($r.Ok) { [char]0x2713 } else { [char]0x2715 })  $($r.Msg)" $(if ($r.Ok) { '#1F7A33' } else { '#96280D' })
    $r
}
# botao que pede um segundo clique para confirmar (nada de janelinha de confirmacao)
function New-BtConfirma($texto, $acao, $usuario) {
    $b = [Windows.Controls.Button]::new(); $b.Content = $texto; $b.Style = $win.FindResource('Bt'); $b.Margin = New-Margem 8 0 0 0; $b.Padding = New-Margem 12 6 12 6
    $b.Tag = @{ Texto = $texto; Acao = $acao; Usuario = $usuario; Armado = $false }
    $b.Add_Click({
        param($s)
        if (-not $s.Tag.Armado) { $s.Tag.Armado = $true; $s.Content = "Confirmar: $($s.Tag.Texto.ToLower())?"; return }
        [void](Invoke-Acao $s.Tag.Acao $s.Tag.Usuario $null)
    })
    $b.Add_MouseLeave({ param($s) if ($s.Tag.Armado) { $s.Tag.Armado = $false; $s.Content = $s.Tag.Texto } })
    $b
}
function New-Selo($texto, $fundo, $cor) {
    $bd = [Windows.Controls.Border]::new(); $bd.Background = Get-Cor $fundo; $bd.CornerRadius = [Windows.CornerRadius]::new(10); $bd.Padding = New-Margem 9 2 9 2
    $bd.HorizontalAlignment = 'Left'; $bd.VerticalAlignment = 'Center'; $bd.Child = New-Texto $texto $cor 12; $bd
}
function Update-TelaUsuarios {
    $ui.AdmConta.Text = $ContaAdminValory
    $ui.ContasLinhas.Children.Clear()
    try { $contas = @(Get-ContasLocais); $admOk = Test-AdminValory $contas }
    catch { [void]$ui.ContasLinhas.Children.Add((New-Texto "Não consegui ler as contas: $($_.Exception.Message)" '#96280D')); return }
    $ui.AdmSituacao.Text = "Conta Microsoft  $([char]0x00B7)  " + $(switch -Wildcard ($admOk) {
        'email'  { 'incluído como administrador; ainda falta entrar uma vez com ele neste computador' }
        'conta:*' { "já é administrador (é a conta ""$($admOk.Substring(6))"" da lista abaixo)" }
        default  { 'ainda não é administrador neste computador' } })
    $ui.AdmSituacao.Foreground = Get-Cor $(if ($admOk -like 'conta:*') { '#1F7A33' } else { '#A15C00' })
    $ui.BtAdminValory.Visibility = if ($admOk) { 'Collapsed' } else { 'Visible' }
    $ui.AdmDica.Text = "Depois de incluir, entre uma vez neste computador com a senha do $($ContaAdminValory.Split('@')[0])@. Só então o colaborador passa a usuário padrão. Computador de sócio: deixe como está, sem o $($ContaAdminValory.Split('@')[0])@."
    $cab = [Windows.Controls.Grid]::new()
    foreach ($larg in 230, 110, 130, 120, $null) { $cab.ColumnDefinitions.Add((New-Coluna $larg)) }
    $i = 0; foreach ($t in 'Usuário', 'Tipo de conta', 'Permissão', 'Último acesso') { $x = New-Texto $t '#8A8F99' 12; [Windows.Controls.Grid]::SetColumn($x, $i++); [void]$cab.Children.Add($x) }
    [void]$ui.ContasLinhas.Children.Add($cab)
    foreach ($c in $contas) {
        $g = [Windows.Controls.Grid]::new(); $g.Margin = New-Margem 0 8 0 8
        foreach ($larg in 230, 110, 130, 120, $null) { $g.ColumnDefinitions.Add((New-Coluna $larg)) }
        $quem = [Windows.Controls.StackPanel]::new()
        [void]$quem.Children.Add((New-Texto "$($c.Usuario)$(if ($c.Atual) { '  (em uso agora)' })" '#191C22' 13.5 'SemiBold'))
        if ($c.Nome) { [void]$quem.Children.Add((New-Texto $c.Nome '#5F6470' 12)) }
        $tipo = New-Texto $(if ($c.Microsoft) { 'Microsoft' } else { 'Local' }); [Windows.Controls.Grid]::SetColumn($tipo, 1)
        $selo = if (-not $c.Ativa) { New-Selo 'Desativada' '#ECEDF0' '#8A8F99' } elseif ($c.Admin) { New-Selo 'Administrador' '#FFF1D6' '#A15C00' } else { New-Selo 'Padrão' '#ECEDF0' '#3A3F4A' }
        [Windows.Controls.Grid]::SetColumn($selo, 2)
        $quando = if ($c.Atual) { 'agora' } elseif (-not $c.UltimoAcesso) { '—' } elseif ($c.UltimoAcesso.Date -eq (Get-Date).Date) { "hoje, $($c.UltimoAcesso.ToString('HH:mm'))" } else { $c.UltimoAcesso.ToString('dd/MM/yyyy') }
        $ult = New-Texto $quando; [Windows.Controls.Grid]::SetColumn($ult, 3)
        $bts = [Windows.Controls.StackPanel]::new(); $bts.Orientation = 'Horizontal'; $bts.HorizontalAlignment = 'Right'; [Windows.Controls.Grid]::SetColumn($bts, 4)
        if (-not $c.Ativa) { [void]$bts.Children.Add((New-BtConfirma 'Reativar' 'reativar' $c.Usuario)) }
        else {
            if (-not $c.Microsoft) { [void]$bts.Children.Add((New-BtConfirma 'Redefinir senha' 'senha' $c.Usuario)) }
            if ($c.Admin) { [void]$bts.Children.Add((New-BtConfirma 'Tornar padrão' 'padrao' $c.Usuario)) }
            elseif (-not $c.Atual) { [void]$bts.Children.Add((New-BtConfirma 'Desativar' 'desativar' $c.Usuario)) }
        }
        foreach ($el in $quem, $tipo, $selo, $ult, $bts) { [void]$g.Children.Add($el) }
        $linha = [Windows.Controls.Border]::new(); $linha.BorderBrush = Get-Cor '#ECEDF0'; $linha.BorderThickness = New-Margem 0 1 0 0; $linha.Child = $g
        [void]$ui.ContasLinhas.Children.Add($linha)
    }
}
$ui.BtAdminValory.Add_Click({ [void](Invoke-Acao 'admin-valory' $null $null) })
function Update-Suporte {
    $id = Get-SuporteId; $fixa = Test-SenhaFixaSuporte
    $ui.SupSituacao.Text = if (-not $id) { 'RustDesk não instalado: instale o "Suporte remoto (RustDesk)" na tela Programas.' }
        elseif ($fixa) { "ID deste computador: $id  $([char]0x00B7)  senha fixa JÁ gravada (dá para conectar sem ninguém aqui). Gravar de novo troca a senha." }
        elseif ($null -eq $fixa) { "ID deste computador: $id  $([char]0x00B7)  não consegui ver se já tem senha fixa (abra o app como administrador)." }
        else { "ID deste computador: $id  $([char]0x00B7)  ainda SEM senha fixa: hoje só conecta com alguém aqui passando a senha da hora." }
    $ui.SupSituacao.Foreground = Get-Cor $(if ($fixa) { '#1F7A33' } else { '#A15C00' })
}
$ui.BtSuporte.Add_Click({
    if ($Captura) { $m = Test-SenhaSuporte $ui.SupSenha.Password $ui.SupRepete.Password; $r = if ($m) { @{ Ok = $false; Msg = $m } } else { @{ Ok = $true; Msg = '(ensaio: nada gravado) senha aceita' } } }
    else { $r = Set-SuporteSemNinguem $ui.SupSenha.Password $ui.SupRepete.Password }
    Write-Registro "suporte: senha fixa -> $(if ($r.Ok) { 'gravada' } else { 'recusada' }): $($r.Msg)"   # a senha nunca vai para o registro
    if ($r.Ok) { $ui.SupSenha.Clear(); $ui.SupRepete.Clear(); Update-Suporte }
    $ui.SupAviso.Foreground = Get-Cor $(if ($r.Ok) { '#1F7A33' } else { '#96280D' })
    $ui.SupAviso.Text = "$(if ($r.Ok) { [char]0x2713 } else { [char]0x2715 })  $($r.Msg)"
})
$ui.BtCriarUsuario.Add_Click({
    $r = Invoke-Acao 'criar' $ui.NovoUsuario.Text.Trim() $ui.NovoNome.Text
    if ($r.Ok) { $ui.NovoUsuario.Text = ''; $ui.NovoNome.Text = '' }
})
# sugere o usuario a partir do nome (Claudio Souza -> claudio.souza), sem acento
$ui.NovoNome.Add_TextChanged({
    $sem = $ui.NovoNome.Text.Trim().ToLower().Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', ''
    $p = @($sem -split '\s+' | Where-Object { $_ } | ForEach-Object { $_ -replace '[^a-z0-9]', '' } | Where-Object { $_ })
    $sug = if ($p.Count -ge 2) { "$($p[0]).$($p[-1])" } elseif ($p.Count) { $p[0] } else { '' }
    $ui.NovoUsuario.Text = if ($sug.Length -gt 20) { $sug.Substring(0, 20) } else { $sug }
})

# ---- nome do computador ----
function Update-NomePc {
    $p = Get-NomePcPendente
    $ui.PcNomeAtual.Text = if ($p) { "Nome atual: $env:COMPUTERNAME  $([char]0x00B7)  depois de reiniciar: $p" } else { "Nome atual: $env:COMPUTERNAME" }
    $ui.PcNomeAtual.Foreground = Get-Cor $(if ($p) { '#A15C00' } else { '#191C22' })
}
function Set-AvisoNomePc($ok, $msg) {
    $ui.PcNomeAviso.Foreground = Get-Cor $(if ($ok) { '#1F7A33' } else { '#96280D' })
    $ui.PcNomeAviso.Text = "$(if ($ok) { [char]0x2713 } else { [char]0x2715 })  $msg"
}
$script:renArmado = $false
$ui.BtRenomear.Add_Click({
    $m = Test-NomePc $ui.NovoPcNome.Text
    if ($m) { $script:renArmado = $false; $ui.BtRenomear.Content = 'Renomear'; Set-AvisoNomePc $false $m; return }
    if (-not $script:renArmado) { $script:renArmado = $true; $ui.BtRenomear.Content = 'Confirmar: renomear?'; return }   # segundo clique confirma
    $script:renArmado = $false; $ui.BtRenomear.Content = 'Renomear'
    $novo = $ui.NovoPcNome.Text.Trim().ToUpper()
    $r = if ($Captura) { @{ Ok = $true; Msg = "(ensaio: nada feito) nome $novo aceito" } } else { Set-NomePc $novo }
    Write-Registro "computador: renomear $env:COMPUTERNAME -> $novo : $(if ($r.Ok) { 'ok' } else { 'recusado' }): $($r.Msg)"
    if ($r.Ok) { $ui.NovoPcNome.Text = '' }
    Update-NomePc; Set-AvisoNomePc $r.Ok $r.Msg
})
$ui.BtRenomear.Add_MouseLeave({ if ($script:renArmado) { $script:renArmado = $false; $ui.BtRenomear.Content = 'Renomear' } })

# ---- trava da tela Usuarios: so abre com o codigo da Valory (o mesmo da McAfee, conferido pela internet) ----
# O codigo nao fica no computador nem no GitHub. Vale ate fechar o instalador.
$script:usuLiberado = $false
function Open-Usuarios {
    $c = $ui.TravaCodigo.Password
    if (-not "$c".Trim()) { $ui.TravaAviso.Text = 'Digite o código da Valory.'; return }
    $r = if ($Captura) { 'ok' } else { Test-CodigoMcAfee $c }
    Write-Registro "usuarios: trava -> $(if ($r -eq 'ok') { 'aberta' } else { "recusada ($r)" })"   # o codigo nunca vai para o registro
    $ui.TravaCodigo.Clear()
    if ($r -eq 'ok') { $script:usuLiberado = $true; Show-Tela 'usuarios'; return }
    $ui.TravaAviso.Text = switch ($r) {
        'codigo'  { 'Código errado.' }
        'aguarde' { 'Muitas tentativas erradas: espere 10 minutos e tente de novo.' }
        default   { 'Sem internet: não consegui conferir o código. Confira a conexão e tente de novo.' }
    }
}
$ui.BtTrava.Add_Click({ Open-Usuarios })
$ui.TravaCodigo.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Open-Usuarios } })

# ---------------- navegacao ----------------
function Show-Tela($qual) {   # 'programas' | 'instalando' | 'pc' | 'usuarios'
    $script:tela = $qual
    $ui.TelaProgramas.Visibility = if ($qual -eq 'programas') { 'Visible' } else { 'Collapsed' }
    $ui.TelaInstalando.Visibility = if ($qual -eq 'instalando') { 'Visible' } else { 'Collapsed' }
    $ui.TelaPc.Visibility = if ($qual -eq 'pc') { 'Visible' } else { 'Collapsed' }
    $travado = $qual -eq 'usuarios' -and -not $script:usuLiberado
    $ui.TelaTrava.Visibility = if ($travado) { 'Visible' } else { 'Collapsed' }
    $ui.TelaUsuarios.Visibility = if ($qual -eq 'usuarios' -and -not $travado) { 'Visible' } else { 'Collapsed' }
    if ($travado) { $ui.TravaAviso.Text = ''; $ui.TravaCodigo.Clear(); [void]$ui.TravaCodigo.Focus() }
    elseif ($qual -eq 'usuarios') { Update-TelaUsuarios; Update-Suporte; Update-NomePc }
    foreach ($par in @(@('NavProgramas', ($qual -in 'programas', 'instalando')), @('NavUsuarios', ($qual -eq 'usuarios')), @('NavPc', ($qual -eq 'pc')))) {
        $aceso = $par[1]
        $ui[$par[0]].Background = Get-Cor $(if ($aceso) { '#FFEEE8' } else { '#00FFFFFF' })
        $ui[$par[0]].BorderBrush = Get-Cor $(if ($aceso) { '#FF5921' } else { '#00FFFFFF' })
        $ui["$($par[0])Ico"].Foreground = Get-Cor $(if ($aceso) { '#D23703' } else { '#5F6470' })
        $ui["$($par[0])Txt"].Foreground = Get-Cor $(if ($aceso) { '#191C22' } else { '#3A3F4A' })
        $ui["$($par[0])Txt"].FontWeight = if ($aceso) { 'SemiBold' } else { 'Normal' }
    }
    if ($qual -eq 'pc') { Update-TelaPc }
}
$ui.NavProgramas.Add_MouseLeftButtonUp({ Show-Tela $(if ($script:rodando -or $script:fim) { 'instalando' } else { 'programas' }) })
$ui.NavPc.Add_MouseLeftButtonUp({ Show-Tela 'pc' })
$ui.NavUsuarios.Add_MouseLeftButtonUp({ Show-Tela 'usuarios' })
$win.Add_Closing({ param($s, $e) if ($script:rodando) { $e.Cancel = $true; Show-Tela 'instalando'; $ui.InstSub.Text = 'Aguarde terminar antes de fechar.' } })
# erro inesperado na tela: vai para o registro e a janela continua aberta (antes ela sumia sem aviso)
$win.Dispatcher.add_UnhandledException({ param($s, $e) Write-Registro "ERRO na tela: $($e.Exception.Message) | $($e.Exception.InnerException.Message)"; $e.Handled = $true })

# ---------------- abrir ----------------
Show-Tela 'programas'
Update-Rodape
function Start-Conferencia {
    $script:det = New-SegundoPlano { param($kit) . (Join-Path $kit 'instalar.ps1') -Carregar; $cron = [Diagnostics.Stopwatch]::StartNew(); $s = Get-SituacaoItens; $s.Ms = $cron.ElapsedMilliseconds; $s } @($Kit)
    $script:detH = $script:det.BeginInvoke()
}
Start-Conferencia
$script:hwPs = New-SegundoPlano { param($kit) . (Join-Path $kit 'instalar.ps1') -Carregar; Get-Hardware } @($Kit)
$script:hwH = $script:hwPs.BeginInvoke()

# A janela aparece primeiro; so depois a lista e montada, uma coluna por vez. Cada coluna so e pedida quando a
# anterior terminou: entre uma e outra a tela desenha e responde.
$depois = [Windows.Threading.DispatcherPriority]::Background
$aoColuna3 = [Action] {
    Build-Coluna 2
    Complete-Lista
    $script:msLista = $relogio.ElapsedMilliseconds
    Write-Registro "janela na tela em $script:msJanela ms (carregar $marcaBase, desenho $($marcaDesenho - $marcaBase), mostrar $($script:msJanela - $marcaDesenho)); lista na tela em $script:msLista ms"
}
$aoColuna2 = [Action] { Build-Coluna 1; [void]$win.Dispatcher.BeginInvoke($depois, $aoColuna3) }
$aoColuna1 = [Action] { Build-Coluna 0; [void]$win.Dispatcher.BeginInvoke($depois, $aoColuna2) }
$win.Add_ContentRendered({
    $script:msJanela = $relogio.ElapsedMilliseconds
    $script:ultimoPulso = $relogio.ElapsedMilliseconds
    [void]$win.Dispatcher.BeginInvoke($depois, $aoColuna1)
})
# mede a maior "travada" da tela (intervalo entre dois pulsos que deviam vir a cada 50 ms)
$pulso = New-Object Windows.Threading.DispatcherTimer
$pulso.Interval = [TimeSpan]::FromMilliseconds(50)
$pulso.Add_Tick({
    $agora = $relogio.ElapsedMilliseconds
    if ($null -ne $script:ultimoPulso) { $folga = $agora - $script:ultimoPulso - 50; if ($folga -gt $script:maiorTravada) { $script:maiorTravada = $folga } }
    $script:ultimoPulso = $agora
})
$pulso.Start()

# O relogio da tela: so recolhe o que o segundo plano terminou
$timer = New-Object Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(250)
$timer.Add_Tick({
    if ($script:detH -and $script:detH.IsCompleted -and $script:listaPronta) {   # conferencia do que ja esta instalado
        $res = $null
        try { $res = @($script:det.EndInvoke($script:detH))[-1] } catch { Write-Registro "ERRO na conferencia: $_" }
        $script:detH = $null
        if (-not $res) { $res = @{ Itens = @{}; Winget = $true; Falhou = $true } }
        Set-Situacao $res
        if ($res.Falhou) { Set-AvisoRodape 'Não consegui conferir o que já está instalado. Dá para instalar mesmo assim: o que já existe é pulado.' }
        $script:msConferencia = $relogio.ElapsedMilliseconds
        Write-Registro "conferencia pronta em $script:msConferencia ms (o trabalho levou $($res.Ms) ms em segundo plano); maior travada da tela ate aqui: $script:maiorTravada ms"
        if ($script:autoLigado -and -not $res.Winget) {   # computador novo: o winget demora a ficar pronto; confere de novo em 15 s
            Set-AvisoRodape 'Instalação automática: esperando o Windows deixar o winget pronto (num computador novo leva alguns minutos)…' '#5F6470'
            $script:autoProxima = (Get-Date).AddSeconds(15)
        } elseif ($script:autoLigado -and -not $script:autoFeito) {
            $script:autoFeito = $true
            Set-Selecao $(if ($Auto -eq 'Completa') { 'completa' } else { 'expressa' })
            Start-Fluxo
        }
    }
    if ($script:autoProxima -and -not $script:detH -and (Get-Date) -ge $script:autoProxima) { $script:autoProxima = $null; Start-Conferencia }
    if ($script:hwH -and $script:hwH.IsCompleted) {   # dados do computador (cabecalho e tela "Este computador")
        try { $script:hardware = @($script:hwPs.EndInvoke($script:hwH))[-1] } catch { }
        $script:hwH = $null
        if ($script:hardware) {
            $partes = @($env:COMPUTERNAME, $script:hardware.modelo) + $(if ($script:hardware.numeroSerie) { "série $($script:hardware.numeroSerie)" })
            $ui.CabPc.Text = ($partes | Where-Object { $_ }) -join "  $([char]0x00B7)  "
        }
        if ($script:tela -eq 'pc') { Update-TelaPc }
    }
    if ($script:codH -and $script:codH.IsCompleted) {   # resposta da conferencia do codigo da McAfee
        $v = 'rede'; try { $v = "$(@($script:codPs.EndInvoke($script:codH))[-1])" } catch { }
        $script:codH = $null
        if ($v -eq 'ok') { $script:codigoMcAfee = $script:codTexto; Start-Instalacao }
        else {
            Update-Rodape
            Set-AvisoRodape $(switch ($v) {
                'codigo'  { 'Código da Valory errado. Confira com o Amarildo, ou desmarque a McAfee/VPN.' }
                'aguarde' { 'Muitas tentativas erradas do código da Valory: espere 10 minutos.' }
                default   { 'Sem internet para conferir o código da Valory. Conecte e clique em Instalar de novo.' }
            })
        }
    }
    if ($script:rodando) { Update-Progresso }
    if ($script:invH -and $script:invH.IsCompleted) {   # resposta do "Enviar inventário agora"
        $ok = $false; try { $ok = [bool](@($script:invPs.EndInvoke($script:invH))[-1]) } catch { }
        $script:invH = $null; $ui.BtInventario.IsEnabled = $true
        if ($ok) { Set-AvisoPc "$([char]0x2713)  Inventário enviado: $($ui.Responsavel.Text.Trim()) já está na planilha." '#1F7A33' }
        else { Set-AvisoPc "$([char]0x2715)  Não consegui enviar (sem internet?). Clique de novo." '#96280D' }
    }
})
$timer.Start()

# ---------------- ensaio: a janela de verdade, sem instalar nada ----------------
function Save-Tela($arquivo) {
    $ui.Raiz.UpdateLayout()
    $bmp = [Windows.Media.Imaging.RenderTargetBitmap]::new([int]$ui.Raiz.ActualWidth, [int]$ui.Raiz.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($ui.Raiz)
    $enc = [Windows.Media.Imaging.PngBitmapEncoder]::new(); $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create($arquivo); $enc.Save($fs); $fs.Close()
}
function Invoke-Clique($el) { $el.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
function Get-Marcados { @($linhas | Where-Object { $_.Estado -eq 'livre' -and $_.Caixa.IsChecked }).Count }
if ($Captura) {
    New-Item -ItemType Directory -Force $Captura | Out-Null
    $script:passo = 0; $script:esperou = 0; $script:log = @()
    $ensaio = New-Object Windows.Threading.DispatcherTimer
    $ensaio.Interval = [TimeSpan]::FromMilliseconds(500)
    $ensaio.Add_Tick({
        if ($script:passo -eq 0) {   # espera a conferencia e os dados do computador (ate 90 s)
            $script:esperou++
            if ((-not $script:situacao -or -not $script:hardware) -and $script:esperou -lt 180) { return }
            $script:log += "janela na tela em $script:msJanela ms; lista na tela em $script:msLista ms; conferencia pronta em $script:msConferencia ms; maior travada da tela: $script:maiorTravada ms"
            $script:log += "expressa (padrao ao abrir): $(Get-Marcados) marcados; instalados: $(@($linhas | Where-Object { $_.Estado -eq 'instalado' }).Count); botao: $($ui.BtInstalar.Content)"
            Save-Tela (Join-Path $Captura 'tela-1-programas.png')
        }
        elseif ($script:passo -eq 1) {
            Invoke-Clique $ui.ChipCompleta; $script:log += "clique em Completa: $(Get-Marcados) marcados"
            Save-Tela (Join-Path $Captura 'tela-2-completa.png')
        }
        elseif ($script:passo -eq 2) {
            Invoke-Clique $ui.ChipLimpar; $script:log += "clique em Limpar tudo: $(Get-Marcados) marcados; Instalar habilitado: $($ui.BtInstalar.IsEnabled)"
            Invoke-Clique $ui.ChipExpressa; $script:log += "clique em Expressa: $(Get-Marcados) marcados"
            $ui.Responsavel.Text = ''
            Invoke-Clique $ui.BtInstalar; $script:log += "Instalar sem nome: tela $script:tela (esperado programas), aviso: $($ui.RodSub.Text)"
            $ui.Responsavel.Text = 'Ensaio'
        }
        elseif ($script:passo -eq 3) {   # instalacao simulada: nada e instalado de verdade
            $script:fila = @($Catalogo | Where-Object { $_.Expressa } | Select-Object -Last 12)
            $script:nomeModo = 'Expressa'
            New-Linhas; Show-Tela 'instalando'
            $script:inicioInst = (Get-Date).AddSeconds(-188)
            $script:sync = @{ Atual = 4; Inicio = (Get-Date).AddSeconds(-18); Fim = $false; Res = @{
                0 = @{ Estado = 'ok'; Segundos = 41 }; 1 = @{ Estado = 'tinha'; Segundos = 0 }; 2 = @{ Estado = 'ok'; Segundos = 72 }; 3 = @{ Estado = 'ok'; Segundos = 22 } } }
            $script:rodando = $true; Update-Progresso
            Save-Tela (Join-Path $Captura 'tela-3-instalando.png')
        }
        elseif ($script:passo -eq 4) {
            for ($i = 4; $i -lt $script:fila.Count; $i++) { $script:sync.Res[$i] = @{ Estado = $(if ($i % 3) { 'ok' } else { 'tinha' }); Segundos = (7 * $i) } }
            $script:sync.Res[6] = @{ Estado = 'falhou'; Detalhe = 'exemplo de falha (simulada)'; Segundos = 12 }
            $script:sync.Res[7] = @{ Estado = 'pulado'; Detalhe = 'exemplo de item não instalado (simulado)'; Segundos = 1 }
            $script:sync.Res[5] = @{ Estado = 'ok'; Segundos = 95; Pendente = 'Chrome: na primeira vez que abrir uma pasta pelo dashboard, marque "Sempre permitir"'; Reiniciar = $true }
            $script:sync.Fim = $true
            Update-Progresso
            Save-Tela (Join-Path $Captura 'tela-4-fim.png'); $script:log += "fim simulado: $($ui.InstTitulo.Text) | $($ui.InstSub.Text) | Concluir visivel: $($ui.BtConcluir.Visibility)"
        }
        elseif ($script:passo -eq 5) {
            $script:fim = $false; Show-Tela 'pc'
            Save-Tela (Join-Path $Captura 'tela-5-computador.png'); $script:log += "este computador: $($ui.CabPc.Text)"
        }
        elseif ($script:passo -eq 6) {   # usuarios: entradas erradas de proposito, depois a certa
            Show-Tela 'usuarios'; $script:log += "trava: tela de usuarios fechada = $($ui.TelaUsuarios.Visibility -ne 'Visible'); trava visivel = $($ui.TelaTrava.Visibility -eq 'Visible')"
            Invoke-Clique $ui.BtTrava; $script:log += "trava sem codigo: $($ui.TravaAviso.Text) | continua fechada = $(-not $script:usuLiberado)"
            Save-Tela (Join-Path $Captura 'tela-6-trava.png')
            $ui.TravaCodigo.Password = 'ensaio'; Invoke-Clique $ui.BtTrava; $script:log += "trava com codigo (simulado no ensaio): aberta = $script:usuLiberado"
            $t0 = $relogio.ElapsedMilliseconds; Show-Tela 'usuarios'; $script:log += "usuarios: tela montada em $($relogio.ElapsedMilliseconds - $t0) ms; contas: $($ui.ContasLinhas.Children.Count - 1); so@: $($ui.AdmSituacao.Text)"
            foreach ($u in 'claudio souza', 'administrador', $env:USERNAME, '') { $ui.NovoNome.Text = 'Teste'; $ui.NovoUsuario.Text = $u; Invoke-Clique $ui.BtCriarUsuario; $script:log += "criar ""$u"": $($ui.UsuAviso.Text)" }
            $ui.NovoNome.Text = ''; $ui.NovoUsuario.Text = 'ok'; Invoke-Clique $ui.BtCriarUsuario; $script:log += "criar sem nome: $($ui.UsuAviso.Text)"
            $ui.NovoNome.Text = 'Cláudio de Souza'; $script:log += "sugestao para 'Cláudio de Souza': $($ui.NovoUsuario.Text)"
            Invoke-Clique $ui.BtCriarUsuario; $script:log += "criar certo: $($ui.UsuAviso.Text)"
            $bt = $ui.ContasLinhas.Children[1].Child.Children[4].Children[0]
            Invoke-Clique $bt; $script:log += "1o clique em '$($bt.Tag.Texto)': botao virou '$($bt.Content)'"
            $script:log += "suporte: $($ui.SupSituacao.Text)"
            foreach ($par in @(@('', ''), @('curta1', 'curta1'), @('semnumeroaqui', 'semnumeroaqui'), @('tem espaco 123', 'tem espaco 123'), @('Valory2026xy', 'Valory2026xY'), @('Valory2026xy', 'Valory2026xy'))) {
                $ui.SupSenha.Password = $par[0]; $ui.SupRepete.Password = $par[1]; Invoke-Clique $ui.BtSuporte
                $script:log += "senha fixa ""$($par[0])"" / ""$($par[1])"": $($ui.SupAviso.Text)"
            }
            $ui.NovoNome.Text = 'Cláudio Souza'
            Save-Tela (Join-Path $Captura 'tela-7-usuarios.png')
            $script:log += "nome do computador: $($ui.PcNomeAtual.Text)"
            foreach ($nomePc in '', 'NOME COM ESPACO', 'AÇÃO-01', '-VALORY', '12345', $env:COMPUTERNAME) {
                $ui.NovoPcNome.Text = $nomePc; Invoke-Clique $ui.BtRenomear; $script:log += "renomear ""$nomePc"": $($ui.PcNomeAviso.Text) | botao: $($ui.BtRenomear.Content)"
            }
            $ui.NovoPcNome.Text = 'valory-sp-01'; Invoke-Clique $ui.BtRenomear; $script:log += "renomear certo, 1o clique: botao virou '$($ui.BtRenomear.Content)'"
            Invoke-Clique $ui.BtRenomear; $script:log += "renomear certo, 2o clique: $($ui.PcNomeAviso.Text)"
            $ui.NovoPcNome.Text = 'VALORY-SP-01'; $ui.TelaUsuarios.ScrollToEnd()
            Save-Tela (Join-Path $Captura 'tela-8-usuarios-fim.png')
        }
        else {
            $ensaio.Stop()
            $script:log += "maior travada da tela no ensaio inteiro: $script:maiorTravada ms"
            $script:log | Set-Content (Join-Path $Captura 'ensaio.txt') -Encoding UTF8
            $script:rodando = $false
            $win.Close()
        }
        $script:passo++
    })
    $ensaio.Start()
}

[void]$win.ShowDialog()
if ($script:envio) { [void]$script:envio.AsyncWaitHandle.WaitOne(25000) }   # deixa o resumo terminar de ir para a planilha
if ($script:invH) { [void]$script:invH.AsyncWaitHandle.WaitOne(25000) }     # e o inventario, se fechou antes da resposta
Write-Registro 'instalador fechado'

} catch {
    try { Write-Registro "ERRO que fechou o instalador: $_ | $($_.ScriptStackTrace)" } catch { }
    "$(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')  $_`r`n$($_.ScriptStackTrace)" | Out-File -FilePath $erroLog -Encoding UTF8
    throw
}
