<#
  Instalador de Eficiencia (ventana WPF). Lo abre instalar.cmd. Copia adaptada del de la Bitácora Upgrade.

  Todo Windows lo puede correr: PowerShell 5.1 + WPF (.NET Framework 4), sin instalar nada antes.
  Misma familia visual que la app (app.css): navy #06263A, oro #B4A169, fondo #F3F5F7, tarjetas blancas.

  Pasos: 1) Python y Git (si faltan, winget por usuario, sin administrador)  2) llaves y credencial de Google
  (de la carpeta del instalador o de Descargas; se MUEVEN a .ssh / credenciales)  3) bajar la app + Downloader con
  sus llaves de solo lectura  4) dependencias (versiones del uv.lock)  5) config.local.toml, .env y python_base.txt
  6) acceso directo en el Escritorio.  Se puede volver a correr: repara/actualiza sin pisar nada.

    instalar.cmd                           instalación normal (%LOCALAPPDATA%\Programs\Eficiencia)
    instalar.cmd -Raiz D:\EficienciaPrueba ensayo en otra carpeta
    instalar.cmd -Auto                     sin clics (para pruebas automatizadas); devuelve código de salida
    instalar.cmd -Captura <carpeta>        dibuja cada pantalla a PNG y sale (para revisar el diseño)
    instalar.cmd -Python <python.exe>      usa ese Python (3.12+) en vez de buscarlo

  Junto a este archivo va paquete.json (lo arma empaquetar.py) con {"sheet_id": "...", "nombre_sheet": "..."}:
  el Google Sheet donde esta PC publica. El usuario y la contraseña del CRM se escriben en la app.
#>
param([string]$Raiz = "", [switch]$Auto, [string]$Captura = "", [string]$Python = "")

$ErrorActionPreference = 'Continue'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml

# ════════════════════════════════════ datos fijos ════════════════════════════════════
$REPO_MOTOR = 'git@github.com:AyrtonSch/eficiencia-ventas.git'
$REPO_DL = 'git@github.com:AyrtonSch/downloader.git'
$LLAVE_MOTOR = 'eficiencia_motor'
$LLAVE_DL = 'eficiencia_downloader'
$AQUI = $PSScriptRoot
if (-not $Raiz) { $Raiz = Join-Path $env:LOCALAPPDATA 'Programs\Eficiencia' }
$MOTOR = Join-Path $Raiz 'motor'
$DL = Join-Path $Raiz 'Downloader'
$CRED = Join-Path $Raiz 'credenciales'
$LLAVES = Join-Path $env:USERPROFILE '.ssh'
$UTF8 = New-Object System.Text.UTF8Encoding($false)

# Paquete (lo arma empaquetar.py): el Google Sheet donde publica esta PC.
$PAQ = $null
$paqJson = Join-Path $AQUI 'paquete.json'
if (Test-Path -LiteralPath $paqJson) { try { $PAQ = Get-Content -LiteralPath $paqJson -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $PAQ = $null } }
$SHEET_ID = ''; $NOMBRE_SHEET = ''
if ($PAQ -ne $null) { $SHEET_ID = [string]$PAQ.sheet_id; $NOMBRE_SHEET = [string]$PAQ.nombre_sheet }
$PRUEBA = $false

$PASOS = @(
  @{ t = 'Revisar tu computadora'; d = 'Reviso Python y Git. Si faltan, los instalo por ti, sin pedir permisos de administrador.'; e = 'No pude dejar listos Python o Git.' },
  @{ t = 'Llaves y credenciales'; d = 'Pongo en su lugar las llaves de solo lectura y la credencial de Google que te pasó Ayrton.'; e = 'Faltan las llaves o la credencial de Google: descarga la carpeta que te compartió Ayrton y vuelve a intentar.' },
  @{ t = 'Bajar el programa'; d = 'Descargo Eficiencia y el Downloader desde su repositorio privado.'; e = 'No pude bajar el programa: revisa tu internet y que las llaves sean las que te pasó Ayrton.' },
  @{ t = 'Instalar componentes'; d = 'Instalo las librerías que usan Eficiencia y el Downloader. Es lo más tardado: unos minutos.'; e = 'No pude instalar los componentes: revisa tu internet y vuelve a intentar. Si Eficiencia está abierta, ciérrala.' },
  @{ t = 'Configurar'; d = 'Dejo lista la configuración de esta computadora.'; e = 'No pude escribir la configuración.' },
  @{ t = 'Acceso directo'; d = 'Creo el ícono «Eficiencia» en tu Escritorio.'; e = 'No pude crear el acceso directo.' }
)
$PESO = @(10, 5, 20, 50, 10, 5)      # cuánto avanza la barra cada paso (suma 100)

# ════════════════════════════════════ utilidades (lógica) ════════════════════════════════════
function Escribir-Texto([string]$ruta, [string]$texto) { [System.IO.File]::WriteAllText($ruta, $texto, $UTF8) }
function Q([string]$s) { '"' + ($s -replace '"', '\"') + '"' }
function Toml([string]$s) { '"' + (($s -replace '\\', '\\') -replace '"', '\"') + '"' }

function Carpeta-Descargas {
  try { $p = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path; if ($p) { return $p } } catch { }
  return (Join-Path $env:USERPROFILE 'Downloads')
}

function Probar-Python([string]$exe) {
  if (-not $exe -or -not (Test-Path -LiteralPath $exe)) { return $false }
  $r = & $exe -c "import sys; print(int(sys.version_info >= (3, 12)))" 2>$null
  return ($LASTEXITCODE -eq 0 -and "$r".Trim() -eq '1')
}
function Buscar-Python {
  if ($Python -and (Probar-Python $Python)) { return $Python }
  $lanzadores = @()
  $c = Get-Command py.exe -ErrorAction SilentlyContinue
  if ($c) { $lanzadores += $c.Source }
  $lanzadores += (Join-Path $env:LOCALAPPDATA 'Programs\Python\Launcher\py.exe'), (Join-Path $env:WINDIR 'py.exe')
  foreach ($l in $lanzadores) {
    if (Test-Path -LiteralPath $l) {
      $exe = & $l -3 -c "import sys; print(sys.executable)" 2>$null
      if ($LASTEXITCODE -eq 0 -and (Probar-Python "$exe".Trim())) { return "$exe".Trim() }
    }
  }
  $directos = @(Get-ChildItem -Path (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python3*\python.exe') -ErrorAction SilentlyContinue |
                Sort-Object FullName -Descending | ForEach-Object FullName)
  foreach ($d in $directos) { if (Probar-Python $d) { return $d } }
  return $null
}
function Buscar-Git {
  $c = Get-Command git.exe -ErrorAction SilentlyContinue
  if ($c) { return $c.Source }
  foreach ($p in @((Join-Path $env:LOCALAPPDATA 'Programs\Git\cmd\git.exe'), (Join-Path $env:ProgramFiles 'Git\cmd\git.exe'))) {
    if (Test-Path -LiteralPath $p) { return $p }
  }
  return $null
}
function Hay-Winget { return [bool](Get-Command winget.exe -ErrorAction SilentlyContinue) }

# Archivo del paquete: ¿dónde está? (ya instalado / junto al instalador / en Descargas). Acepta «nombre (1)».
function Ubicar([string]$nombre, [string]$destino) {
  if (Test-Path -LiteralPath $destino) { return @{ donde = 'instalada'; ruta = $destino } }
  $base = [System.IO.Path]::GetFileNameWithoutExtension($nombre); $ext = [System.IO.Path]::GetExtension($nombre)
  $patron = '^' + [regex]::Escape($base) + '( \(\d+\))?' + [regex]::Escape($ext) + '$'
  foreach ($par in @(@('paquete', $AQUI), @('Descargas', (Carpeta-Descargas)))) {
    if (-not $par[1] -or -not (Test-Path -LiteralPath $par[1])) { continue }
    $f = Get-ChildItem -LiteralPath $par[1] -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $patron } |
         Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($f) { return @{ donde = $par[0]; ruta = $f.FullName; patron = $patron; carpeta = $par[1] } }
  }
  return @{ donde = 'falta' }
}
function Traer([string]$nombre, [string]$destino) {
  $u = Ubicar $nombre $destino
  if ($u.donde -eq 'instalada') { Log "  $nombre ya estaba en su lugar"; return $true }
  if ($u.donde -eq 'falta') { Log "  [X] No encuentro $nombre (ni junto al instalador ni en Descargas)"; return $false }
  $dir = Split-Path -Parent $destino
  if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
  Move-Item -LiteralPath $u.ruta -Destination $destino -Force
  # que no queden copias repetidas («(1)», «(2)») donde estaba
  Get-ChildItem -LiteralPath $u.carpeta -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $u.patron } | Remove-Item -Force -ErrorAction SilentlyContinue
  Log "  ${nombre}: movida desde $($u.donde) a $dir"
  return $true
}

function Poner-Env([string]$archivo, [string]$variable, [string]$valor) {
  $lineas = New-Object System.Collections.Generic.List[string]
  if (Test-Path -LiteralPath $archivo) { foreach ($l in [System.IO.File]::ReadAllLines($archivo, $UTF8)) { $lineas.Add($l) } }
  if ($valor -notmatch '^[A-Za-z0-9_.@+\-]+$') { $valor = '"' + (($valor -replace '\\', '\\') -replace '"', '\"') + '"' }
  $nueva = "$variable=$valor"; $hecho = $false
  for ($i = 0; $i -lt $lineas.Count; $i++) {
    if ($lineas[$i].Split('=')[0].Trim() -eq $variable) { $lineas[$i] = $nueva; $hecho = $true; break }
  }
  if (-not $hecho) { $lineas.Add($nueva) }
  Escribir-Texto $archivo (($lineas -join "`r`n") + "`r`n")
}
function Leer-Env([string]$archivo, [string]$variable) {
  if (-not (Test-Path -LiteralPath $archivo)) { return '' }
  foreach ($l in [System.IO.File]::ReadAllLines($archivo, $UTF8)) {
    $p = $l.Split('=', 2)
    if ($p.Count -eq 2 -and $p[0].Trim() -eq $variable) { return $p[1].Trim().Trim('"') }
  }
  return ''
}

# ════════════════════════════════════ ventana (XAML) ════════════════════════════════════
$xPasos = ''
for ($i = 0; $i -lt 6; $i++) {
  $xPasos += @"
<Grid Height="44" Margin="12,0,12,0">
  <Border x:Name="PasoFondo$i" CornerRadius="9" Background="#29B4A169" Margin="0,2" Visibility="Hidden"/>
  <Border x:Name="PasoBarra$i" Width="3" HorizontalAlignment="Left" Margin="-12,10,0,10" CornerRadius="0,3,3,0" Background="#B4A169" Visibility="Hidden"/>
  <Grid Width="20" Height="20" HorizontalAlignment="Left" Margin="12,0,0,0">
    <Ellipse x:Name="PasoCirculo$i" StrokeThickness="1.5" Stroke="#6F8C9E"/>
    <TextBlock x:Name="PasoNum$i" Text="$($i + 1)" FontSize="10.5" FontWeight="SemiBold" Foreground="#6F8C9E" HorizontalAlignment="Center" VerticalAlignment="Center"/>
    <Path x:Name="PasoArco$i" Data="M 10,1 A 9,9 0 0 1 19,10" Stroke="#B4A169" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Visibility="Collapsed">
      <Path.RenderTransform><RotateTransform x:Name="PasoGiro$i" CenterX="10" CenterY="10"/></Path.RenderTransform>
    </Path>
    <Path x:Name="PasoOk$i" Data="M 6,10.4 L 8.8,13.2 L 14.2,7.2" Stroke="White" StrokeThickness="1.8" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" Visibility="Collapsed"/>
    <Path x:Name="PasoX$i" Data="M 7,7 L 13,13 M 13,7 L 7,13" Stroke="White" StrokeThickness="1.8" StrokeStartLineCap="Round" StrokeEndLineCap="Round" Visibility="Collapsed"/>
  </Grid>
  <TextBlock x:Name="PasoTexto$i" Text="$($PASOS[$i].t)" Margin="46,0,0,0" VerticalAlignment="Center" FontSize="13.5" Foreground="#A9BCC8"/>
</Grid>
"@
}

$XAML = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Instalar Eficiencia" Width="1000" Height="660" ResizeMode="CanMinimize" WindowStartupLocation="CenterScreen"
        Background="#F3F5F7" FontFamily="Poppins, Segoe UI Variable Text, Segoe UI" FontSize="14" Foreground="#13232F"
        TextOptions.TextFormattingMode="Display" UseLayoutRounding="True" SnapsToDevicePixels="True">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="40" GlassFrameThickness="0,0,0,1" ResizeBorderThickness="0" UseAeroCaptionButtons="False" CornerRadius="0"/>
  </WindowChrome.WindowChrome>
  <Window.Resources>
    <SolidColorBrush x:Key="Navy" Color="#06263A"/>
    <SolidColorBrush x:Key="Gold" Color="#B4A169"/>
    <SolidColorBrush x:Key="GoldD" Color="#998459"/>
    <SolidColorBrush x:Key="GoldDD" Color="#6E5E3A"/>
    <SolidColorBrush x:Key="GoldLL" Color="#F6F2E6"/>
    <SolidColorBrush x:Key="Surface2" Color="#F7F8FA"/>
    <SolidColorBrush x:Key="Line" Color="#E2E6E9"/>
    <SolidColorBrush x:Key="Line2" Color="#CBD2D7"/>
    <SolidColorBrush x:Key="Text" Color="#13232F"/>
    <SolidColorBrush x:Key="Muted" Color="#5C6B74"/>
    <SolidColorBrush x:Key="Ok" Color="#2E7D4F"/>
    <SolidColorBrush x:Key="Bad" Color="#A62B37"/>
    <SolidColorBrush x:Key="Warn" Color="#8A7438"/>
    <FontFamily x:Key="Mono">Cascadia Mono, Consolas</FontFamily>

    <!-- .eyebrow / h1 / p / h3 -->
    <Style x:Key="Eyebrow" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11.5"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{StaticResource Gold}"/><Setter Property="Margin" Value="0,0,0,6"/>
    </Style>
    <Style x:Key="H1" TargetType="TextBlock">
      <Setter Property="FontSize" Value="26"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{StaticResource Navy}"/><Setter Property="Margin" Value="0,0,0,8"/>
    </Style>
    <Style x:Key="Lead" TargetType="TextBlock">
      <Setter Property="FontSize" Value="14.5"/><Setter Property="Foreground" Value="{StaticResource Muted}"/>
      <Setter Property="TextWrapping" Value="Wrap"/><Setter Property="LineHeight" Value="22"/>
    </Style>
    <Style x:Key="H3" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{StaticResource Navy}"/>
    </Style>

    <!-- .card: la sombra va en una capa aparte para que el texto no pierda nitidez -->
    <Style x:Key="Card" TargetType="ContentControl">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContentControl">
        <Grid>
          <Border CornerRadius="14" Background="White" Margin="1">
            <Border.Effect><DropShadowEffect Color="#06263A" BlurRadius="30" ShadowDepth="8" Direction="270" Opacity="0.10"/></Border.Effect>
          </Border>
          <Border CornerRadius="14" Background="White" BorderBrush="{StaticResource Line}" BorderThickness="1" Padding="22,18">
            <ContentPresenter/>
          </Border>
        </Grid>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <!-- .btn y .btn.gold -->
    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Foreground" Value="{StaticResource Text}"/><Setter Property="FontSize" Value="14.5"/>
      <Setter Property="Height" Value="44"/><Setter Property="Padding" Value="22,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="anillo" CornerRadius="14" BorderThickness="3" BorderBrush="Transparent" Margin="-3">
          <Border x:Name="b" CornerRadius="11" Background="White" BorderBrush="{StaticResource Line2}" BorderThickness="1">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
          </Border>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="b" Property="Background" Value="{StaticResource GoldLL}"/>
            <Setter TargetName="b" Property="BorderBrush" Value="{StaticResource Gold}"/>
          </Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="b" Property="RenderTransform"><Setter.Value><TranslateTransform Y="1"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="anillo" Property="BorderBrush" Value="#8CB4A169"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="BtnGold" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Foreground" Value="{StaticResource Navy}"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FontSize" Value="15"/><Setter Property="Height" Value="48"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="anillo" CornerRadius="15" BorderThickness="3" BorderBrush="Transparent" Margin="-3">
          <Grid>
            <Border x:Name="sombra" CornerRadius="12" Background="#B4A169" Margin="6,4,6,0">
              <Border.Effect><DropShadowEffect Color="#B4A169" BlurRadius="18" ShadowDepth="6" Direction="270" Opacity="0.5"/></Border.Effect>
            </Border>
            <Border x:Name="b" CornerRadius="12" BorderBrush="{StaticResource GoldD}" BorderThickness="1">
              <Border.Background>
                <LinearGradientBrush StartPoint="0,0" EndPoint="0,1"><GradientStop Color="#C2AF79" Offset="0"/><GradientStop Color="#B4A169" Offset="1"/></LinearGradientBrush>
              </Border.Background>
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
            </Border>
          </Grid>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="b" Property="Background"><Setter.Value>
              <LinearGradientBrush StartPoint="0,0" EndPoint="0,1"><GradientStop Color="#CDBB86" Offset="0"/><GradientStop Color="#BCA971" Offset="1"/></LinearGradientBrush>
            </Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="b" Property="RenderTransform"><Setter.Value><TranslateTransform Y="1"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="anillo" Property="BorderBrush" Value="#8CB4A169"/></Trigger>
          <Trigger Property="IsEnabled" Value="False">
            <Setter TargetName="b" Property="Opacity" Value="0.45"/><Setter TargetName="sombra" Property="Visibility" Value="Collapsed"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <!-- .link -->
    <Style x:Key="Link" TargetType="Button">
      <Setter Property="Foreground" Value="{StaticResource GoldDD}"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FontSize" Value="13.5"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <TextBlock x:Name="t" Text="{TemplateBinding Content}" Background="Transparent"/>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="t" Property="TextDecorations" Value="Underline"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <!-- botones de la ventana (minimizar / cerrar) -->
    <Style x:Key="Cap" TargetType="Button">
      <Setter Property="Width" Value="46"/><Setter Property="Height" Value="34"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="WindowChrome.IsHitTestVisibleInChrome" Value="True"/><Setter Property="Foreground" Value="{StaticResource Muted}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="b" Background="Transparent"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#E2E6E9"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="CapCerrar" TargetType="Button" BasedOn="{StaticResource Cap}">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="b" Background="Transparent"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="b" Property="Background" Value="#C42B1C"/><Setter Property="Foreground" Value="White"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <!-- .input (TextBox / PasswordBox): anillo dorado con foco -->
    <Style x:Key="Input" TargetType="Control">
      <Setter Property="FontSize" Value="14.5"/><Setter Property="Foreground" Value="{StaticResource Text}"/>
      <Setter Property="Padding" Value="12,0"/><Setter Property="Height" Value="44"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    </Style>
    <Style TargetType="TextBox" BasedOn="{StaticResource Input}">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="anillo" CornerRadius="12" BorderThickness="3" BorderBrush="Transparent" Margin="-3">
          <Border x:Name="b" CornerRadius="9" Background="White" BorderBrush="{StaticResource Line2}" BorderThickness="1">
            <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center"/>
          </Border>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsKeyboardFocused" Value="True">
            <Setter TargetName="b" Property="BorderBrush" Value="{StaticResource Gold}"/>
            <Setter TargetName="anillo" Property="BorderBrush" Value="#59B4A169"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="PasswordBox" BasedOn="{StaticResource Input}">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="PasswordBox">
        <Border x:Name="anillo" CornerRadius="12" BorderThickness="3" BorderBrush="Transparent" Margin="-3">
          <Border x:Name="b" CornerRadius="9" Background="White" BorderBrush="{StaticResource Line2}" BorderThickness="1">
            <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center"/>
          </Border>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsKeyboardFocused" Value="True">
            <Setter TargetName="b" Property="BorderBrush" Value="{StaticResource Gold}"/>
            <Setter TargetName="anillo" Property="BorderBrush" Value="#59B4A169"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <!-- .log -->
    <Style x:Key="Log" TargetType="TextBox">
      <Setter Property="IsReadOnly" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="VerticalScrollBarVisibility" Value="Auto"/><Setter Property="FontFamily" Value="{StaticResource Mono}"/>
      <Setter Property="FontSize" Value="12"/><Setter Property="Foreground" Value="{StaticResource Muted}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border CornerRadius="10" Background="{StaticResource Surface2}" BorderBrush="{StaticResource Line}" BorderThickness="1" Padding="12,10">
          <ScrollViewer x:Name="PART_ContentHost"/>
        </Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
  </Window.Resources>

  <Grid x:Name="Raiz" Background="#F3F5F7">
    <Grid.ColumnDefinitions><ColumnDefinition Width="264"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>

    <!-- ═════════ barra lateral (.sidebar) ═════════ -->
    <Grid Grid.Column="0">
      <Grid.Background>
        <LinearGradientBrush StartPoint="0,0" EndPoint="0,1"><GradientStop Color="#06263A" Offset="0"/><GradientStop Color="#052033" Offset="1"/></LinearGradientBrush>
      </Grid.Background>
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <Rectangle Grid.Row="0" Height="3" VerticalAlignment="Top">
        <Rectangle.Fill>
          <LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#B4A169" Offset="0"/><GradientStop Color="#00B4A169" Offset="0.85"/></LinearGradientBrush>
        </Rectangle.Fill>
      </Rectangle>
      <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="20,26,16,14">
        <Border Width="40" Height="40" CornerRadius="11">
          <Border.Background>
            <LinearGradientBrush StartPoint="0,0" EndPoint="1,1"><GradientStop Color="#CDBB86" Offset="0"/><GradientStop Color="#B4A169" Offset="0.55"/><GradientStop Color="#998459" Offset="1"/></LinearGradientBrush>
          </Border.Background>
          <Border.Effect><DropShadowEffect Color="#B4A169" BlurRadius="18" ShadowDepth="6" Direction="270" Opacity="0.55"/></Border.Effect>
          <Viewbox Width="25" Height="25" HorizontalAlignment="Center" VerticalAlignment="Center"><Canvas Width="24" Height="24"><Path Data="M6,12 L10,12 M10,12 L17,6 M10,12 L17,12 M10,12 L17,18" Stroke="#06263A" StrokeThickness="2.2" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/><Path Fill="#06263A"><Path.Data><GeometryGroup><EllipseGeometry Center="5,12" RadiusX="2.2" RadiusY="2.2"/><EllipseGeometry Center="18.2,5.4" RadiusX="1.9" RadiusY="1.9"/><EllipseGeometry Center="18.6,12" RadiusX="1.9" RadiusY="1.9"/><EllipseGeometry Center="18.2,18.6" RadiusX="1.9" RadiusY="1.9"/></GeometryGroup></Path.Data></Path></Canvas></Viewbox>
        </Border>
        <StackPanel Margin="12,0,0,0" VerticalAlignment="Center">
          <TextBlock Text="Eficiencia de ventas" Foreground="White" FontWeight="SemiBold" FontSize="14.5"/>
          <TextBlock Text="Instalación · Contraloría" Foreground="#8FA8B8" FontSize="11"/>
        </StackPanel>
      </StackPanel>
      <TextBlock Grid.Row="1" Text="PASOS" Margin="32,14,0,8" FontSize="10" FontWeight="SemiBold" Foreground="#6F8C9E"/>
      <StackPanel Grid.Row="2">{{PASOS}}</StackPanel>
      <Border Grid.Row="3" BorderBrush="#12FFFFFF" BorderThickness="0,1,0,0" Padding="20,14,20,18">
        <StackPanel>
          <TextBlock Text="Se instala en" FontSize="11" Foreground="#6F8C9E"/>
          <TextBlock x:Name="PieRuta" FontSize="11" Foreground="#8FA8B8" TextWrapping="Wrap" Margin="0,2,0,0"/>
        </StackPanel>
      </Border>
    </Grid>

    <!-- ═════════ contenido ═════════ -->
    <Grid Grid.Column="1">
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Top" Panel.ZIndex="5">
        <Button x:Name="BtnMin" Style="{StaticResource Cap}" ToolTip="Minimizar">
          <Path Data="M 0,0.5 L 10,0.5" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1"/>
        </Button>
        <Button x:Name="BtnX" Style="{StaticResource CapCerrar}" ToolTip="Cerrar">
          <Path Data="M 0,0 L 10,10 M 10,0 L 0,10" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}" StrokeThickness="1"/>
        </Button>
      </StackPanel>

      <Grid Margin="40,34,40,30">
        <!-- ── 1. antes de empezar ── -->
        <DockPanel x:Name="PagInicio">
          <DockPanel.RenderTransform><TranslateTransform/></DockPanel.RenderTransform>
          <StackPanel DockPanel.Dock="Top">
            <TextBlock x:Name="Eyebrow1" Style="{StaticResource Eyebrow}" Text="INSTALACIÓN"/>
            <TextBlock Style="{StaticResource H1}" Text="Instalar Eficiencia"/>
            <TextBlock Style="{StaticResource Lead}" Text="Se instala en tu carpeta de programas, sin pedir permisos de administrador. Tarda unos 10 minutos y puedes seguir trabajando."/>
            <Border x:Name="NotaPrueba" Visibility="Collapsed" Margin="0,16,0,0" CornerRadius="10" Background="#F6F1E2" BorderBrush="#408A7438" BorderThickness="1" Padding="16,11">
              <StackPanel>
                <TextBlock Text="Modo prueba" FontWeight="SemiBold" Foreground="{StaticResource Warn}"/>
                <TextBlock x:Name="NotaPruebaTexto" Foreground="{StaticResource Warn}" TextWrapping="Wrap" FontSize="13.5"/>
              </StackPanel>
            </Border>
          </StackPanel>
          <Grid DockPanel.Dock="Bottom" Margin="0,18,0,0">
            <Button x:Name="BtnDescarga" Style="{StaticResource Btn}" Content="Abrir página de descarga" HorizontalAlignment="Left" Visibility="Collapsed"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
              <Button x:Name="BtnCancelar" Style="{StaticResource Btn}" Content="Cancelar" Margin="0,0,12,0" MinWidth="120"/>
              <Button x:Name="BtnInstalar" Style="{StaticResource BtnGold}" Content="Instalar" MinWidth="200" IsDefault="True"/>
            </StackPanel>
          </Grid>
          <StackPanel Margin="0,20,0,0">
            <ContentControl Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource H3}" Text="Lo que encontré en tu computadora" Margin="0,0,0,10"/>
                <Grid>
                  <Grid.ColumnDefinitions><ColumnDefinition Width="28"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                  <Grid.RowDefinitions><RowDefinition Height="32"/><RowDefinition Height="32"/><RowDefinition Height="32"/><RowDefinition Height="32"/></Grid.RowDefinitions>
                  <TextBlock x:Name="GlifoPython" Grid.Row="0" FontFamily="Segoe UI Symbol" FontSize="15" VerticalAlignment="Center" Text="•" Foreground="{StaticResource Muted}"/>
                  <TextBlock Grid.Row="0" Grid.Column="1" Text="Python 3.12 o más nuevo" VerticalAlignment="Center"/>
                  <TextBlock x:Name="EstadoPython" Grid.Row="0" Grid.Column="2" FontSize="13" VerticalAlignment="Center"/>
                  <TextBlock x:Name="GlifoGit" Grid.Row="1" FontFamily="Segoe UI Symbol" FontSize="15" VerticalAlignment="Center" Text="•" Foreground="{StaticResource Muted}"/>
                  <TextBlock Grid.Row="1" Grid.Column="1" Text="Git" VerticalAlignment="Center"/>
                  <TextBlock x:Name="EstadoGit" Grid.Row="1" Grid.Column="2" FontSize="13" VerticalAlignment="Center"/>
                  <TextBlock x:Name="GlifoLlaves" Grid.Row="2" FontFamily="Segoe UI Symbol" FontSize="15" VerticalAlignment="Center" Text="•" Foreground="{StaticResource Muted}"/>
                  <TextBlock Grid.Row="2" Grid.Column="1" Text="Llaves de solo lectura (2)" VerticalAlignment="Center"/>
                  <TextBlock x:Name="EstadoLlaves" Grid.Row="2" Grid.Column="2" FontSize="13" VerticalAlignment="Center"/>
                  <TextBlock x:Name="GlifoOauth" Grid.Row="3" FontFamily="Segoe UI Symbol" FontSize="15" VerticalAlignment="Center" Text="•" Foreground="{StaticResource Muted}"/>
                  <TextBlock Grid.Row="3" Grid.Column="1" Text="Credencial de Google (cliente_oauth.json)" VerticalAlignment="Center"/>
                  <TextBlock x:Name="EstadoOauth" Grid.Row="3" Grid.Column="2" FontSize="13" VerticalAlignment="Center"/>
                </Grid>
              </StackPanel>
            </ContentControl>
          </StackPanel>
        </DockPanel>

        <!-- ── 2. instalando ── -->
        <DockPanel x:Name="PagInstalando" Visibility="Collapsed">
          <DockPanel.RenderTransform><TranslateTransform/></DockPanel.RenderTransform>
          <StackPanel DockPanel.Dock="Top">
            <TextBlock x:Name="Eyebrow2" Style="{StaticResource Eyebrow}" Text="INSTALACIÓN"/>
            <TextBlock Style="{StaticResource H1}" Text="Instalando Eficiencia"/>
            <TextBlock x:Name="PasoDescripcion" Style="{StaticResource Lead}"/>
            <ContentControl Style="{StaticResource Card}" Margin="0,22,0,0">
              <StackPanel>
                <Grid>
                  <TextBlock x:Name="PasoTitulo" Style="{StaticResource H3}"/>
                  <TextBlock x:Name="Porcentaje" HorizontalAlignment="Right" FontSize="15" FontWeight="SemiBold" Foreground="{StaticResource GoldDD}" Text="0 %"/>
                </Grid>
                <Border x:Name="BarraPista" Height="10" CornerRadius="5" Background="{StaticResource Line}" Margin="0,16,0,0">
                  <Border x:Name="BarraRelleno" HorizontalAlignment="Left" Width="0" CornerRadius="5">
                    <Border.Background>
                      <LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#CDBB86" Offset="0"/><GradientStop Color="#998459" Offset="1"/></LinearGradientBrush>
                    </Border.Background>
                  </Border>
                </Border>
                <TextBlock x:Name="LineaEstado" Margin="0,14,0,0" FontFamily="{StaticResource Mono}" FontSize="12.5" Foreground="{StaticResource Muted}" TextTrimming="CharacterEllipsis"/>
                <TextBlock Margin="0,6,0,0" FontSize="12.5" Foreground="{StaticResource Muted}" Text="Puedes seguir trabajando mientras tanto."/>
              </StackPanel>
            </ContentControl>
            <Button x:Name="BtnDetalles" Style="{StaticResource Link}" Content="Ver detalles" HorizontalAlignment="Left" Margin="2,18,0,10"/>
          </StackPanel>
          <TextBox x:Name="Bitacora" Style="{StaticResource Log}" Visibility="Collapsed"/>
        </DockPanel>

        <!-- ── 3. listo ── -->
        <DockPanel x:Name="PagListo" Visibility="Collapsed">
          <DockPanel.RenderTransform><TranslateTransform/></DockPanel.RenderTransform>
          <StackPanel DockPanel.Dock="Top">
            <Grid Width="64" Height="64" HorizontalAlignment="Left" Margin="0,0,0,18">
              <Ellipse Fill="#EAF3EC"/>
              <Path Data="M 20,33 L 28.5,41.5 L 45,24" Stroke="{StaticResource Ok}" StrokeThickness="5" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round"/>
            </Grid>
            <TextBlock Style="{StaticResource Eyebrow}" Text="LISTO"/>
            <TextBlock Style="{StaticResource H1}" Text="Eficiencia quedó instalada"/>
            <TextBlock Style="{StaticResource Lead}" Text="Ábrela y sigue los pasos que te muestra: conectar Google y tu usuario del CRM. Solo se hace la primera vez."/>
          </StackPanel>
          <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="BtnCerrar3" Style="{StaticResource Btn}" Content="Cerrar" Margin="0,0,12,0" MinWidth="120"/>
            <Button x:Name="BtnAbrir" Style="{StaticResource BtnGold}" Content="Abrir Eficiencia" MinWidth="220" IsDefault="True"/>
          </StackPanel>
          <StackPanel Margin="0,22,0,0">
            <ContentControl Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Style="{StaticResource H3}" Text="Qué quedó listo" Margin="0,0,0,12"/>
                <StackPanel Orientation="Horizontal" Margin="0,0,0,8">
                  <Path Data="M 1,6 L 5,10 L 13,2" Stroke="{StaticResource Ok}" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" VerticalAlignment="Center" Margin="0,0,12,0"/>
                  <TextBlock x:Name="ListoAcceso"/>
                </StackPanel>
                <StackPanel Orientation="Horizontal" Margin="0,0,0,10">
                  <Path Data="M 1,6 L 5,10 L 13,2" Stroke="{StaticResource Ok}" StrokeThickness="2" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round" VerticalAlignment="Center" Margin="0,0,12,0"/>
                  <TextBlock Text="Eficiencia y Downloader instalados y al día"/>
                </StackPanel>
                <TextBlock x:Name="ListoCarpeta" FontSize="12.5" Foreground="{StaticResource Muted}" TextTrimming="CharacterEllipsis"/>
              </StackPanel>
            </ContentControl>
          </StackPanel>
        </DockPanel>

        <!-- ── 4. error ── -->
        <DockPanel x:Name="PagError" Visibility="Collapsed">
          <DockPanel.RenderTransform><TranslateTransform/></DockPanel.RenderTransform>
          <StackPanel DockPanel.Dock="Top">
            <Grid Width="64" Height="64" HorizontalAlignment="Left" Margin="0,0,0,18">
              <Ellipse Fill="#F8E9EA"/>
              <Path Data="M 23,23 L 41,41 M 41,23 L 23,41" Stroke="{StaticResource Bad}" StrokeThickness="5" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
            </Grid>
            <TextBlock Style="{StaticResource Eyebrow}" Text="NO SE TERMINÓ" Foreground="{StaticResource Bad}"/>
            <TextBlock Style="{StaticResource H1}" Text="Algo salió mal"/>
            <Border CornerRadius="10" Background="#F8E9EA" BorderBrush="#40A62B37" BorderThickness="1" Padding="16,12" Margin="0,4,0,0">
              <StackPanel>
                <TextBlock x:Name="ErrorTitulo" FontWeight="SemiBold" Foreground="{StaticResource Bad}"/>
                <TextBlock x:Name="ErrorTexto" Foreground="{StaticResource Bad}" TextWrapping="Wrap" Margin="0,2,0,0"/>
              </StackPanel>
            </Border>
            <TextBlock Margin="0,14,0,10" FontSize="13" Foreground="{StaticResource Muted}" Text="Si vuelve a fallar, copia los detalles y mándaselos a Ayrton. No llevan contraseñas."/>
          </StackPanel>
          <Grid DockPanel.Dock="Bottom" Margin="0,18,0,0">
            <Button x:Name="BtnCerrar4" Style="{StaticResource Btn}" Content="Cerrar" HorizontalAlignment="Left" MinWidth="120"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
              <Button x:Name="BtnCopiar" Style="{StaticResource Btn}" Content="Copiar detalles para Ayrton" Margin="0,0,12,0"/>
              <Button x:Name="BtnReintentar" Style="{StaticResource BtnGold}" Content="Reintentar" MinWidth="170"/>
            </StackPanel>
          </Grid>
          <TextBox x:Name="BitacoraError" Style="{StaticResource Log}"/>
        </DockPanel>
      </Grid>
    </Grid>
  </Grid>
</Window>
'@

$XAML = $XAML.Replace('{{PASOS}}', $xPasos)
try { $win = [Windows.Markup.XamlReader]::Parse($XAML) }
catch {
  [System.Windows.MessageBox]::Show("No se pudo abrir la ventana del instalador:`n$($_.Exception.Message)", 'Instalar Eficiencia') | Out-Null
  exit 3
}
function N([string]$nombre) { $win.FindName($nombre) }
$pagInicio = N 'PagInicio'; $pagInstalando = N 'PagInstalando'; $pagListo = N 'PagListo'; $pagError = N 'PagError'
$btnInstalar = N 'BtnInstalar'; $btnCancelar = N 'BtnCancelar'; $btnDescarga = N 'BtnDescarga'
$btnDetalles = N 'BtnDetalles'; $btnAbrir = N 'BtnAbrir'; $btnCerrar3 = N 'BtnCerrar3'
$btnCerrar4 = N 'BtnCerrar4'; $btnCopiar = N 'BtnCopiar'; $btnReintentar = N 'BtnReintentar'
$pasoDescripcion = N 'PasoDescripcion'; $pasoTitulo = N 'PasoTitulo'; $porcentaje = N 'Porcentaje'
$barraPista = N 'BarraPista'; $barraRelleno = N 'BarraRelleno'; $lineaEstado = N 'LineaEstado'
$cajaLog = N 'Bitacora'; $cajaError = N 'BitacoraError'
$errorTitulo = N 'ErrorTitulo'; $errorTexto = N 'ErrorTexto'; $listoAcceso = N 'ListoAcceso'; $listoCarpeta = N 'ListoCarpeta'

(N 'PieRuta').Text = $Raiz
if ($PRUEBA) {
  (N 'Eyebrow1').Text = 'INSTALACIÓN · MODO PRUEBA'; (N 'Eyebrow2').Text = 'INSTALACIÓN · MODO PRUEBA'
  (N 'NotaPrueba').Visibility = 'Visible'
  (N 'NotaPruebaTexto').Text = '' 
}

# ─────────── pinceles y animaciones ───────────
function Pincel([string]$hex) {
  $b = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex))
  $b.Freeze(); return $b
}
$P_OK = Pincel '#2E7D4F'; $P_WARN = Pincel '#8A7438'; $P_BAD = Pincel '#A62B37'; $P_GOLD = Pincel '#B4A169'
$P_SB_MUTED = Pincel '#6F8C9E'; $P_SB_DIM = Pincel '#A9BCC8'; $P_SB_TEXT = Pincel '#C3D1DA'; $P_BLANCO = Pincel '#FFFFFF'
$P_SB_OK = Pincel '#5BB383'; $P_SB_BAD = Pincel '#E07A84'; $P_ARO = Pincel '#46B4A169'; $P_NADA = Pincel '#00000000'

function Animar($objeto, $propiedad, [double]$desde, [double]$hasta, [double]$segundos, [switch]$Siempre, [switch]$Suave) {
  $a = New-Object System.Windows.Media.Animation.DoubleAnimation
  if (-not [double]::IsNaN($desde)) { $a.From = $desde }
  $a.To = $hasta; $a.Duration = New-Object System.Windows.Duration ([TimeSpan]::FromSeconds($segundos))
  if ($Siempre) { $a.RepeatBehavior = [System.Windows.Media.Animation.RepeatBehavior]::Forever }
  if ($Suave) { $curva = New-Object System.Windows.Media.Animation.CubicEase; $curva.EasingMode = 'EaseOut'; $a.EasingFunction = $curva }
  $objeto.BeginAnimation($propiedad, $a)
}

# ─────────── capa entre la lógica y la ventana ───────────
$script:estados = [int[]]@(0, 0, 0, 0, 0, 0)
function Poner-Paso([int]$i, [int]$estado) {
  $script:estados[$i] = $estado
  $fondo = N "PasoFondo$i"; $barra = N "PasoBarra$i"; $circ = N "PasoCirculo$i"; $num = N "PasoNum$i"
  $arco = N "PasoArco$i"; $giro = N "PasoGiro$i"; $marcaOk = N "PasoOk$i"; $marcaX = N "PasoX$i"; $txt = N "PasoTexto$i"
  if ($estado -eq 1) { $fondo.Visibility = 'Visible'; $barra.Visibility = 'Visible' } else { $fondo.Visibility = 'Hidden'; $barra.Visibility = 'Hidden' }
  $num.Visibility = 'Collapsed'; $arco.Visibility = 'Collapsed'; $marcaOk.Visibility = 'Collapsed'; $marcaX.Visibility = 'Collapsed'
  $circ.Fill = $P_NADA; $circ.Stroke = $P_SB_MUTED; $circ.StrokeThickness = 1.5
  $giro.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $null)
  switch ($estado) {
    0 { $num.Visibility = 'Visible'; $txt.Foreground = $P_SB_DIM; $txt.FontWeight = 'Normal' }
    1 { $circ.Stroke = $P_ARO; $circ.StrokeThickness = 2; $arco.Visibility = 'Visible'; $txt.Foreground = $P_BLANCO; $txt.FontWeight = 'SemiBold'
        Animar $giro ([System.Windows.Media.RotateTransform]::AngleProperty) 0 360 0.9 -Siempre }
    2 { $circ.Fill = $P_SB_OK; $circ.Stroke = $P_NADA; $marcaOk.Visibility = 'Visible'; $txt.Foreground = $P_SB_TEXT; $txt.FontWeight = 'Normal' }
    3 { $circ.Fill = $P_SB_BAD; $circ.Stroke = $P_NADA; $marcaX.Visibility = 'Visible'; $txt.Foreground = $P_BLANCO; $txt.FontWeight = 'SemiBold' }
  }
}
function Mostrar([string]$cual) {
  $pags = @{ inicio = $pagInicio; instalando = $pagInstalando; listo = $pagListo; error = $pagError }
  foreach ($k in $pags.Keys) { if ($k -ne $cual) { $pags[$k].Visibility = 'Collapsed' } }
  $pag = $pags[$cual]; $pag.Visibility = 'Visible'
  if ($Captura) { return }
  Animar $pag ([System.Windows.UIElement]::OpacityProperty) 0 1 0.25 -Suave
  Animar $pag.RenderTransform ([System.Windows.Media.TranslateTransform]::YProperty) 8 0 0.25 -Suave
}
function Poner-Barra([int]$valor) {
  $porcentaje.Text = "$valor %"
  $ancho = [math]::Max(0, $barraPista.ActualWidth * $valor / 100.0)
  if ($Captura) { $barraRelleno.Width = $ancho; return }
  Animar $barraRelleno ([System.Windows.FrameworkElement]::WidthProperty) ([double]::NaN) $ancho 0.4 -Suave
}
function Estado-Linea([string]$t) { $lineaEstado.Text = $t }
function Marcar([string]$clave, [int]$nivel, [string]$texto) {
  # nivel: 2 ok, 1 se hará solo, 3 falta
  $glifo = N "Glifo$clave"; $est = N "Estado$clave"
  if ($nivel -eq 2) { $glifo.Text = [string][char]0x2713; $glifo.Foreground = $P_OK; $est.Foreground = $P_OK }
  elseif ($nivel -eq 1) { $glifo.Text = [string][char]0x2192; $glifo.Foreground = $P_GOLD; $est.Foreground = $P_WARN }
  else { $glifo.Text = [string][char]0x2715; $glifo.Foreground = $P_BAD; $est.Foreground = $P_BAD }
  $est.Text = $texto
}

# ════════════════════════════════════ log y procesos ════════════════════════════════════
$script:logLineas = New-Object System.Collections.Generic.List[string]
$script:logArchivo = $null
function Log([string]$s) {
  foreach ($l in ($s -split "`r?`n")) {
    if ($l -eq '') { continue }
    $script:logLineas.Add($l)
    if ($script:logArchivo) { try { [System.IO.File]::AppendAllText($script:logArchivo, $l + "`r`n", $UTF8) } catch { } }
    $cajaLog.AppendText($l + "`r`n"); $cajaLog.ScrollToEnd()
  }
}
# Deja respirar a la ventana (equivalente WPF de DoEvents): animaciones y clics siguen vivos.
function Bombear {
  $marco = New-Object System.Windows.Threading.DispatcherFrame
  $cb = [System.Windows.Threading.DispatcherOperationCallback] { param($f) $f.Continue = $false; return $null }
  $null = [System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, $cb, $marco)
  [System.Windows.Threading.Dispatcher]::PushFrame($marco)
}
function Esperar([int]$ms) {
  $fin = [DateTime]::Now.AddMilliseconds($ms)
  do { Bombear; Start-Sleep -Milliseconds 20 } while ([DateTime]::Now -lt $fin)
}

$script:proc = $null
$script:cancelado = $false
# Corre un programa sin ventana; su salida va al log en vivo y la última línea al renglón de estado.
# Las líneas de avance («64% (412/640)», «Updating files: 82%») solo actualizan el renglón: no llenan el log.
function Ejecutar([string]$exe, [string]$argumentos, [string]$cwd) {
  if (-not $cwd) { $cwd = $Raiz }
  $dir = Join-Path $Raiz 'instalacion'
  if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
  $id = [guid]::NewGuid().ToString('N').Substring(0, 8)
  $out = Join-Path $dir "p_$id.out"; $err = Join-Path $dir "p_$id.err"
  Log ("> " + [System.IO.Path]::GetFileName($exe) + " " + $argumentos)
  try {
    $p = Start-Process -FilePath $exe -ArgumentList $argumentos -WorkingDirectory $cwd -NoNewWindow -PassThru `
                       -RedirectStandardOutput $out -RedirectStandardError $err
  } catch { Log "  [X] No se pudo ejecutar: $($_.Exception.Message)"; return 9999 }
  $null = $p.Handle   # sin esto, ExitCode puede quedar vacío (Start-Process en PS 5.1)
  $script:proc = $p
  $pos = @{ $out = 0L; $err = 0L }
  $volcar = {
    foreach ($archivo in @($out, $err)) {
      try {
        $fs = New-Object System.IO.FileStream($archivo, 'Open', 'Read', 'ReadWrite')
        if ($fs.Length -gt $pos[$archivo]) {
          $fs.Seek($pos[$archivo], 'Begin') | Out-Null
          $buf = New-Object byte[] ($fs.Length - $pos[$archivo]); $n = $fs.Read($buf, 0, $buf.Length); $pos[$archivo] += $n
          $txt = $UTF8.GetString($buf, 0, $n)
          foreach ($l in ($txt -split "`r?`n|`r")) {
            $l = $l.TrimEnd()
            if (-not $l) { continue }
            Estado-Linea $l.Trim()
            if ($l -match '\d{1,3}%' -and $l -notmatch 'done|listo|complet') { continue }   # avance: solo al renglón
            Log ("  " + $l)
          }
        }
        $fs.Close()
      } catch { }
    }
  }
  while (-not $p.HasExited) { Esperar 120; & $volcar }
  $p.WaitForExit(); & $volcar
  $script:proc = $null
  Remove-Item -LiteralPath $out, $err -Force -ErrorAction SilentlyContinue
  if ($script:cancelado) { return 9998 }
  return $p.ExitCode
}

# ════════════════════════════════════ ícono (libreta con palomita, el mismo de la barra de tareas) ════════════════════════════════════
function Png-Marca([int]$n) {
  # Ícono de la ventana y del acceso directo: el mismo de la barra de tareas de la app (estatico/icono-*.png).
  $m = 0; if ($n -ge 32) { $m = [math]::Round($n * 0.04, 2) }
  $radio = [math]::Round(($n - 2 * $m) * 0.3, 2); $borde = [math]::Round(($n - 2 * $m) * 0.14, 2)
  $xm = @"
<Grid xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Width="$n" Height="$n">
  <Border Margin="$m" CornerRadius="$radio">
    <Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
      <GradientStop Color="#E3D29C" Offset="0"/><GradientStop Color="#C2AE74" Offset="0.5"/><GradientStop Color="#A38E5E" Offset="1"/>
    </LinearGradientBrush></Border.Background>
    <Viewbox Margin="$borde"><Canvas Width="24" Height="24">
      <Rectangle Canvas.Left="4.6" Canvas.Top="2.6" Width="13.4" Height="18.4" RadiusX="2.6" RadiusY="2.6" Fill="#06263A" Opacity="0.16"/>
      <Rectangle Canvas.Left="4" Canvas.Top="2" Width="13.4" Height="18.4" RadiusX="2.6" RadiusY="2.6" Fill="White"/>
      <Path Data="M7.6,7.2 L13.8,7.2 M7.6,10.6 L13.8,10.6 M7.6,14 L11,14" Stroke="#9FB1BD" StrokeThickness="1.7" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
      <Ellipse Canvas.Left="12.6" Canvas.Top="12.6" Width="9.6" Height="9.6" Fill="#06263A"/>
      <Path Data="M15,17.5 L16.7,19.1 L19.9,15.8" Stroke="#E3D29C" StrokeThickness="1.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round"/>
    </Canvas></Viewbox>
  </Border>
</Grid>
"@
  $v = [Windows.Markup.XamlReader]::Parse($xm)
  $tam = New-Object System.Windows.Size($n, $n)
  $v.Measure($tam); $v.Arrange((New-Object System.Windows.Rect($tam))); $v.UpdateLayout()
  $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($n, $n, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
  $rtb.Render($v)
  $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
  $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($rtb))
  $ms = New-Object System.IO.MemoryStream; $enc.Save($ms)
  return , $ms.ToArray()
}
# .ico con PNG adentro (16…256): el del acceso directo del Escritorio.
function Guardar-Ico([string]$ruta) {
  $tams = @(16, 24, 32, 48, 64, 256)
  $pngs = @(); foreach ($t in $tams) { $pngs += , (Png-Marca $t) }
  $fs = [System.IO.File]::Create($ruta); $bw = New-Object System.IO.BinaryWriter($fs)
  $bw.Write([int16]0); $bw.Write([int16]1); $bw.Write([int16]$tams.Count)
  $off = 6 + 16 * $tams.Count
  for ($i = 0; $i -lt $tams.Count; $i++) {
    $lado = $tams[$i]; if ($lado -ge 256) { $lado = 0 }
    $bw.Write([byte]$lado); $bw.Write([byte]$lado); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([int16]1); $bw.Write([int16]32); $bw.Write([int32]$pngs[$i].Length); $bw.Write([int32]$off)
    $off += $pngs[$i].Length
  }
  foreach ($png in $pngs) { $bw.Write([byte[]]$png) }
  $bw.Close()
}
try {
  $flujo = New-Object System.IO.MemoryStream (, (Png-Marca 64))
  $win.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create($flujo)
} catch { }

# ════════════════════════════════════ revisión previa (página 1) ════════════════════════════════════
$script:PY = $null; $script:GIT = $null
function Revisar {
  $bloquea = $false; $faltaInstalable = $false; $winget = Hay-Winget
  $script:PY = Buscar-Python
  if ($script:PY) { Marcar 'Python' 2 'Listo' }
  elseif ($winget) { Marcar 'Python' 1 'Lo instalo yo' }
  else { Marcar 'Python' 3 'Falta: instálalo'; $bloquea = $true; $faltaInstalable = $true }
  $script:GIT = Buscar-Git
  if ($script:GIT) { Marcar 'Git' 2 'Listo' }
  elseif ($winget) { Marcar 'Git' 1 'Lo instalo yo' }
  else { Marcar 'Git' 3 'Falta: instálalo'; $bloquea = $true; $faltaInstalable = $true }
  $textos = @{ instalada = 'Ya instaladas'; paquete = 'En la carpeta del instalador'; Descargas = 'En Descargas' }
  $k1 = Ubicar $LLAVE_MOTOR (Join-Path $LLAVES $LLAVE_MOTOR)
  $k2 = Ubicar $LLAVE_DL (Join-Path $LLAVES $LLAVE_DL)
  if ($k1.donde -ne 'falta' -and $k2.donde -ne 'falta') {
    $donde = @(@($k1.donde, $k2.donde) | Select-Object -Unique)   # @(): con un solo valor PS devuelve texto, no lista
    $txt = $textos[$donde[0]]; if ($donde.Count -gt 1) { $txt = 'Encontradas' }
    Marcar 'Llaves' 2 $txt
  } else {
    $faltan = @(); if ($k1.donde -eq 'falta') { $faltan += $LLAVE_MOTOR }; if ($k2.donde -eq 'falta') { $faltan += $LLAVE_DL }
    Marcar 'Llaves' 3 ('Falta ' + ($faltan -join ' y ')); $bloquea = $true
  }
  $o = Ubicar 'cliente_oauth.json' (Join-Path $CRED 'cliente_oauth.json')
  $textosO = @{ instalada = 'Ya instalada'; paquete = 'En la carpeta del instalador'; Descargas = 'En Descargas' }
  if ($o.donde -ne 'falta') { Marcar 'Oauth' 2 $textosO[$o.donde] } else { Marcar 'Oauth' 3 'Falta: pídesela a Ayrton'; $bloquea = $true }
  $btnInstalar.IsEnabled = -not $bloquea
  if ($faltaInstalable) { $btnDescarga.Visibility = 'Visible' } else { $btnDescarga.Visibility = 'Collapsed' }
}

# ════════════════════════════════════ instalación ════════════════════════════════════
$script:base = 0
function Paso([int]$i) {
  for ($k = 0; $k -lt $i; $k++) { if ($script:estados[$k] -ne 3) { Poner-Paso $k 2 } }
  Poner-Paso $i 1
  $script:base = 0; for ($k = 0; $k -lt $i; $k++) { $script:base += $PESO[$k] }
  Avance 0
  $pasoTitulo.Text = "Paso $($i + 1) de 6 · $($PASOS[$i].t)"
  $pasoDescripcion.Text = $PASOS[$i].d
  Estado-Linea ''
  Log ''; Log "== $($i + 1). $($PASOS[$i].t) =="
}
function Avance([double]$fraccion) {
  $i = [Array]::IndexOf($script:estados, 1)
  if ($i -lt 0) { return }
  Poner-Barra ([int]($script:base + $PESO[$i] * $fraccion))
}
$script:fallo = $null
function Fallar([int]$i, [string]$detalle) {
  Poner-Paso $i 3
  $script:fallo = @{ paso = $i; detalle = $detalle }
  throw "fallo"
}

function Repo([string]$dir, [string]$url, [string]$llave) {
  $ssh = 'ssh -i "' + ($llave -replace '\\', '/') + '" -o IdentitiesOnly=yes -o StrictHostKeyChecking=accept-new'
  $env:GIT_SSH_COMMAND = $ssh
  try {
    if (Test-Path -LiteralPath (Join-Path $dir '.git')) {
      $c = Ejecutar $script:GIT ('-C ' + (Q $dir) + ' pull --ff-only') $Raiz
    } else {
      if ((Test-Path -LiteralPath $dir) -and @(Get-ChildItem -LiteralPath $dir -Force -ErrorAction SilentlyContinue).Count -gt 0) {
        Log "  [X] $dir ya existe y no es una instalación de Eficiencia"; return 9997
      }
      $c = Ejecutar $script:GIT ('clone ' + (Q $url) + ' ' + (Q $dir)) $Raiz
      if ($c -eq 0) { $c = Ejecutar $script:GIT ('-C ' + (Q $dir) + ' config core.sshCommand ' + (Q $ssh)) $Raiz }
    }
  } finally { Remove-Item Env:\GIT_SSH_COMMAND -ErrorAction SilentlyContinue }
  return $c
}

function Instalar {
  $script:fallo = $null; $script:cancelado = $false
  for ($k = 0; $k -lt 6; $k++) { Poner-Paso $k 0 }
  $cajaLog.Clear(); $script:logLineas.Clear()
  Mostrar 'instalando'
  Esperar 60
  Poner-Barra 0
  if (-not (Test-Path -LiteralPath $Raiz)) { New-Item -ItemType Directory -Path $Raiz -Force | Out-Null }
  $dirLog = Join-Path $Raiz 'instalacion'
  if (-not (Test-Path -LiteralPath $dirLog)) { New-Item -ItemType Directory -Path $dirLog -Force | Out-Null }
  $script:logArchivo = Join-Path $dirLog ("instalar_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))
  Log "Eficiencia · instalación $(Get-Date -Format 'yyyy-MM-dd HH:mm') · $env:COMPUTERNAME · carpeta $Raiz"
  if ($SHEET_ID) { Log "Sheet: $SHEET_ID ($NOMBRE_SHEET)" }
  $env:PYTHONUTF8 = '1'; $env:PYTHONIOENCODING = 'utf-8'
  # Si Eficiencia sigue abierta (aunque se haya cerrado la ventana, el programa puede seguir por detrás), se le pide
  # que se cierre: si no, seguiría usando el código viejo que tiene en memoria y bloquearía las librerías.
  try {
    $null = Invoke-WebRequest -Uri 'http://127.0.0.1:8766/api/apagar' -Method Post -Body '{}' -ContentType 'application/json' -UseBasicParsing -TimeoutSec 3
    Log '  Eficiencia estaba abierta: se le pidió cerrarse'; Esperar 2000
  } catch { }
  $ok = $false
  try {
    # 1. Python y Git
    Paso 0
    if (-not $script:PY) {
      if (-not (Hay-Winget)) { Fallar 0 'No hay Python 3.12+ y esta computadora no tiene winget para instalarlo solo.' }
      $null = Ejecutar 'winget.exe' 'install -e --id Python.Python.3.13 --scope user --silent --accept-package-agreements --accept-source-agreements --disable-interactivity'
      $script:PY = Buscar-Python
      if (-not $script:PY) { Fallar 0 'No se pudo instalar Python. Instálalo desde python.org (marca «Install for me only» y «py launcher») y presiona Reintentar.' }
    }
    Log "  Python: $($script:PY)"; Avance 0.5
    if (-not $script:GIT) {
      if (-not (Hay-Winget)) { Fallar 0 'No hay Git y esta computadora no tiene winget para instalarlo solo.' }
      $null = Ejecutar 'winget.exe' 'install -e --id Git.Git --scope user --silent --accept-package-agreements --accept-source-agreements --disable-interactivity'
      $script:GIT = Buscar-Git
      if (-not $script:GIT) { Fallar 0 'No se pudo instalar Git. Instálalo desde git-scm.com (opción «solo para mí») y presiona Reintentar.' }
    }
    Log "  Git: $($script:GIT)"; Avance 1

    # 2. Llaves y credencial de Google
    Paso 1
    Get-ChildItem -LiteralPath $AQUI -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
    $a = Traer $LLAVE_MOTOR (Join-Path $LLAVES $LLAVE_MOTOR)
    $b = Traer $LLAVE_DL (Join-Path $LLAVES $LLAVE_DL)
    $c = Traer 'cliente_oauth.json' (Join-Path $CRED 'cliente_oauth.json')
    if (-not ($a -and $b -and $c)) { Fallar 1 $PASOS[1].e }
    Avance 1

    # 3. Bajar el programa
    Paso 2
    if ((Repo $MOTOR $REPO_MOTOR (Join-Path $LLAVES $LLAVE_MOTOR)) -ne 0) { Fallar 2 $PASOS[2].e }
    Avance 0.5
    if ((Repo $DL $REPO_DL (Join-Path $LLAVES $LLAVE_DL)) -ne 0) { Fallar 2 $PASOS[2].e }
    Avance 1

    # 4. Componentes (versiones exactas del uv.lock de cada repo: instalar_deps.py)
    Paso 3
    $deps = Join-Path $MOTOR 'tools\instalar_deps.py'
    if ((Ejecutar $script:PY ('-X utf8 ' + (Q $deps) + ' ' + (Q $MOTOR)) $MOTOR) -ne 0) { Fallar 3 $PASOS[3].e }
    Avance 0.25
    if ((Ejecutar $script:PY ('-X utf8 ' + (Q $deps) + ' ' + (Q $DL)) $DL) -ne 0) { Fallar 3 $PASOS[3].e }
    Avance 0.6
    $arr = Join-Path $MOTOR 'tools\arranque.py'
    $c = Ejecutar $script:PY ('-X utf8 ' + (Q $arr) + ' --venv ' + (Q (Join-Path $DL '.venv')) + ' playwright install chromium') $DL
    if ($c -ne 0) { Log '  [!] No se pudo instalar el navegador del Downloader. Solo hace falta para «Entrar con Google» en el Downloader; con usuario y contraseña no se usa.' }
    Avance 1

    # 5. Configuración
    Paso 4
    if (-not (Test-Path -LiteralPath $CRED)) { New-Item -ItemType Directory -Path $CRED -Force | Out-Null }
    $desc = Join-Path $DL 'descargas'   # la app la exige desde el primer día (el Downloader la crea hasta su 1ª descarga)
    if (-not (Test-Path -LiteralPath $desc)) { New-Item -ItemType Directory -Path $desc -Force | Out-Null }
    Escribir-Texto (Join-Path $MOTOR 'tools\python_base.txt') $script:PY
    $cfg = Join-Path $MOTOR 'config.local.toml'
    if (-not (Test-Path -LiteralPath $cfg)) {
      $RAIZ_URL = $Raiz -replace '\\', '/'
      $t = New-Object System.Text.StringBuilder
      [void]$t.AppendLine('# Configuración de ESTA computadora (la creó el instalador). Lo de aquí gana sobre config.toml.')
      [void]$t.AppendLine('[pc]')
      [void]$t.AppendLine('persona = ' + (Toml $env:USERNAME))
      [void]$t.AppendLine(''); [void]$t.AppendLine('[rutas]')
      [void]$t.AppendLine('downloader = ' + (Toml "$RAIZ_URL/Downloader"))
      [void]$t.AppendLine('descargas = ' + (Toml "$RAIZ_URL/Downloader/descargas"))
      $rep = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Eficiencia - reportes'
      [void]$t.AppendLine('reportes = ' + (Toml ($rep -replace '\\', '/')))
      [void]$t.AppendLine('cliente_oauth = ' + (Toml "$RAIZ_URL/credenciales/cliente_oauth.json"))
      [void]$t.AppendLine('token = ' + (Toml "$RAIZ_URL/credenciales/token_google.json"))
      # pdftotext viene con Git para Windows (mingw64\bin). git.exe puede estar en cmd\, bin\ o mingw64\bin\.
      $gd = Split-Path $script:GIT; $pdf = ''
      foreach ($c in @((Join-Path $gd 'pdftotext.exe'), (Join-Path (Split-Path $gd) 'mingw64\bin\pdftotext.exe'),
                       (Join-Path (Split-Path (Split-Path $gd)) 'mingw64\bin\pdftotext.exe'))) {
        if (-not $pdf -and (Test-Path -LiteralPath $c)) { $pdf = $c }
      }
      if ($pdf) { [void]$t.AppendLine('pdftotext = ' + (Toml ($pdf -replace '\\', '/'))) }
      else { [void]$t.AppendLine('pdftotext = ""   # no lo encontré junto a Git') }
      [void]$t.AppendLine(''); [void]$t.AppendLine('[sheet]')
      [void]$t.AppendLine('id = ' + (Toml $SHEET_ID) + '   # ' + $NOMBRE_SHEET)
      Escribir-Texto $cfg $t.ToString()
      Log '  config.local.toml creado'
    } else { Log '  config.local.toml ya existía: no se toca' }
    Avance 0.5
    # Meses ya armados que trae el paquete: la base para no pedir otra vez todo el historial. No pisa los que ya hay.
    $mesesPaq = Join-Path $AQUI 'meses'
    if (Test-Path -LiteralPath $mesesPaq) {
      foreach ($m in Get-ChildItem -LiteralPath $mesesPaq -Directory) {
        $dest = Join-Path $MOTOR ('salida\meses\' + $m.Name)
        if (-not (Test-Path -LiteralPath (Join-Path $dest 'foto.json.gz'))) {
          New-Item -ItemType Directory -Path $dest -Force | Out-Null
          Copy-Item -LiteralPath (Join-Path $m.FullName 'foto.json.gz') -Destination $dest
          Log "  Mes de base $($m.Name) copiado"
        } else { Log "  Mes $($m.Name) ya existía: no se toca" }
      }
    }
    $envDl = Join-Path $DL '.env'
    if (-not (Test-Path -LiteralPath $envDl) -and (Test-Path -LiteralPath (Join-Path $DL '.env.example'))) {
      Copy-Item -LiteralPath (Join-Path $DL '.env.example') -Destination $envDl; Log '  .env del Downloader creado'
    }
    # el usuario y la contraseña del CRM se escriben en la app
    Avance 1

    # 6. Acceso directo
    Paso 5
    $ico = Join-Path $Raiz 'eficiencia.ico'
    Guardar-Ico $ico
    $nombre = 'Eficiencia'; if ($Raiz -ne (Join-Path $env:LOCALAPPDATA 'Programs\Eficiencia')) { $nombre = 'Eficiencia (prueba)' }
    $lnkRuta = Join-Path ([Environment]::GetFolderPath('Desktop')) "$nombre.lnk"
    $sh = New-Object -ComObject WScript.Shell
    $acceso = $sh.CreateShortcut($lnkRuta)
    # Directo a pythonw.exe (27-nov): sin ventana negra en la barra de tareas. Si no hay pythonw, Eficiencia.cmd.
    $pyw = Join-Path (Split-Path $script:PY) 'pythonw.exe'
    if (Test-Path $pyw) {
      $acceso.TargetPath = $pyw; $acceso.Arguments = "-X utf8 `"$(Join-Path $MOTOR 'tools\arranque.py')`" eficiencia app"
      $acceso.WindowStyle = 1
    } else {
      $acceso.TargetPath = Join-Path $MOTOR 'Eficiencia.cmd'; $acceso.Arguments = ''; $acceso.WindowStyle = 7
    }
    $acceso.WorkingDirectory = $MOTOR
    $acceso.IconLocation = "$ico,0"; $acceso.Description = 'Eficiencia de ventas: reporte mensual de Casas'
    $acceso.Save()
    Log "  Acceso directo: $lnkRuta"
    $script:accesoDirecto = $lnkRuta
    Poner-Paso 5 2
    Poner-Barra 100
    Log ''; Log 'Instalación terminada.'
    $ok = $true
  } catch {
    if (-not $script:fallo) {
      $i = [Array]::IndexOf($script:estados, 1); if ($i -lt 0) { $i = 0 }
      Poner-Paso $i 3
      $script:fallo = @{ paso = $i; detalle = "Error inesperado: $($_.Exception.Message)" }
    }
    Log "  [X] $($script:fallo.detalle)"
  }
  if ($ok) {
    $listoAcceso.Text = 'Acceso directo «' + [System.IO.Path]::GetFileNameWithoutExtension($script:accesoDirecto) + '» en tu Escritorio'
    $listoCarpeta.Text = "Carpeta: $Raiz"
    Mostrar 'listo'
    $script:codigo = 0
  } else {
    $i = $script:fallo.paso
    $errorTitulo.Text = "Paso $($i + 1) · $($PASOS[$i].t)"; $errorTexto.Text = $script:fallo.detalle
    $cajaError.Text = ($script:logLineas -join "`r`n"); $cajaError.ScrollToEnd()
    Mostrar 'error'
    $script:codigo = 1
  }
}

# ════════════════════════════════════ eventos ════════════════════════════════════
$script:instalando = $false
$script:codigo = 2
$correr = {
  if ($script:instalando) { return }
  $script:instalando = $true
  try { Instalar } finally { $script:instalando = $false }
  if ($Auto) { $win.Close() }
}
$btnInstalar.Add_Click($correr)
$btnReintentar.Add_Click({ Revisar; & $correr })
$btnCancelar.Add_Click({ $win.Close() })
$btnCerrar3.Add_Click({ $win.Close() })
$btnCerrar4.Add_Click({ $win.Close() })
(N 'BtnX').Add_Click({ $win.Close() })
(N 'BtnMin').Add_Click({ $win.WindowState = 'Minimized' })
$btnDescarga.Add_Click({
  if (-not $script:PY) { Start-Process 'https://www.python.org/downloads/windows/' }
  if (-not $script:GIT) { Start-Process 'https://git-scm.com/download/win' }
})
$btnDetalles.Add_Click({
  if ($cajaLog.Visibility -eq 'Visible') { $cajaLog.Visibility = 'Collapsed'; $btnDetalles.Content = 'Ver detalles' }
  else { $cajaLog.Visibility = 'Visible'; $btnDetalles.Content = 'Ocultar detalles'; $cajaLog.ScrollToEnd() }
})
$btnCopiar.Add_Click({
  [System.Windows.Clipboard]::SetText(($script:logLineas -join "`r`n"))
  $btnCopiar.Content = 'Copiado ' + [string][char]0x2713
})
$btnAbrir.Add_Click({
  Start-Process -FilePath (Join-Path $MOTOR 'Eficiencia.cmd') -WorkingDirectory $MOTOR -WindowStyle Hidden
  $win.Close()
})
$win.Add_Closing({
  param($remitente, $evento)
  if ($script:instalando -and -not $Auto) {
    $r = [System.Windows.MessageBox]::Show('La instalación sigue en curso. ¿Cancelarla?', 'Instalar Eficiencia', 'YesNo', 'Warning')
    if ($r -ne 'Yes') { $evento.Cancel = $true; return }
    $script:cancelado = $true
    if ($script:proc -and -not $script:proc.HasExited) { try { $script:proc.Kill() } catch { } }
  }
})

# ════════════════════════════════════ arranque ════════════════════════════════════
for ($k = 0; $k -lt 6; $k++) { Poner-Paso $k 0 }

if ($Captura) {
  # Dibuja cada pantalla con datos de ejemplo (sin instalar nada) para revisar el diseño.
  if (-not (Test-Path -LiteralPath $Captura)) { New-Item -ItemType Directory -Path $Captura -Force | Out-Null }
  $win.Show(); Esperar 300; Revisar
  $raizVisual = N 'Raiz'
  function Foto([string]$archivo) {
    Esperar 250; $raizVisual.UpdateLayout()
    $ancho = [int]$raizVisual.ActualWidth; $alto = [int]$raizVisual.ActualHeight
    $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap(($ancho * 2), ($alto * 2), 192, 192, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($raizVisual)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $fs = [System.IO.File]::Create((Join-Path $Captura $archivo)); $enc.Save($fs); $fs.Close()
  }
  Mostrar 'inicio'; Foto '1_inicio.png'
  Poner-Paso 0 2; Poner-Paso 1 2; Poner-Paso 2 1
  $pasoTitulo.Text = 'Paso 3 de 6 · Bajar el programa'; $pasoDescripcion.Text = $PASOS[2].d
  Mostrar 'instalando'; Esperar 200; Poner-Barra 27
  Estado-Linea 'Receiving objects:  64% (412/640), 1.21 MiB | 2.4 MiB/s'
  $cajaLog.Visibility = 'Visible'; $btnDetalles.Content = 'Ocultar detalles'
  $cajaLog.Text = "== 1. Revisar tu computadora ==`r`n  Python: C:\Users\...\Python313\python.exe`r`n  Git: C:\Users\...\Git\cmd\git.exe`r`n== 2. Llaves y credenciales ==`r`n  eficiencia_motor: movida desde Descargas a C:\Users\...\.ssh`r`n== 3. Bajar el programa ==`r`n> git.exe clone `"git@github.com:AyrtonSch/eficiencia-ventas.git`" ..."
  Foto '2_instalando.png'
  for ($k = 0; $k -lt 6; $k++) { Poner-Paso $k 2 }
  $listoAcceso.Text = 'Acceso directo «Eficiencia» en tu Escritorio'; $listoCarpeta.Text = "Carpeta: $Raiz"
  Mostrar 'listo'; Foto '3_listo.png'
  Poner-Paso 2 3; Poner-Paso 3 0; Poner-Paso 4 0; Poner-Paso 5 0
  $errorTitulo.Text = 'Paso 3 · Bajar el programa'; $errorTexto.Text = $PASOS[2].e
  $cajaError.Text = "> git.exe clone ...`r`n  git@github.com: Permission denied (publickey).`r`n  fatal: Could not read from remote repository."
  Mostrar 'error'; Foto '4_error.png'
  $win.Close()
  exit 0
}

$win.Add_ContentRendered({ Revisar; if ($Auto) { & $correr } })
Mostrar 'inicio'
[void]$win.ShowDialog()
exit $script:codigo
