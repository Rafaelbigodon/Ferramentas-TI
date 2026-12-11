# #############################################################################
# # IDEIA INFORMATICA - Inicializador das Ferramentas
# # Uso: irm <link curto> | iex
# # Baixa os arquivos do GitHub para %TEMP%\IdeiaInformatica e abre a ferramenta.
# #############################################################################

# Configuracoes
$BaseUrl = "https://raw.githubusercontent.com/Rafaelbigodon/Ferramentas-TI/main"
$TempFolder = Join-Path $env:TEMP "IdeiaInformatica"

# Windows/PowerShell antigos nao usam TLS 1.2 por padrao (o GitHub exige)
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

# A barra de progresso deixa o download do PowerShell 5.1 muito lento
$ProgressPreference = 'SilentlyContinue'

# 1. Criar pasta temporaria limpa
if (Test-Path $TempFolder) { Remove-Item $TempFolder -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -ItemType Directory -Path $TempFolder -Force | Out-Null

# 2. Lista de arquivos que a ferramenta precisa (arquivo novo tem que entrar aqui)
$Arquivos = @(
    "Ferramentas.ps1",
    "matrix.png",
    "Robo.png",
    "theme_switch_sound.wav",
    "robo_sound.wav",
    "Death_note.wav",
    "fuleiro_sound.wav",
    "death_note.png",
    "special_opening_sound.wav",
    "special_opening_image.png"
)

Write-Host ""
Write-Host "  IDEIA INFORMATICA - Ferramentas" -ForegroundColor Cyan
Write-Host "  Baixando arquivos..." -ForegroundColor Gray

# 3. Baixar tudo para a pasta temporaria
$Falhas = @()
$n = 0
foreach ($Arquivo in $Arquivos) {
    $n++
    $Destino = Join-Path $TempFolder $Arquivo
    try {
        Invoke-WebRequest -Uri "$BaseUrl/$Arquivo" -OutFile $Destino -UseBasicParsing -ErrorAction Stop
        Write-Host ("  [{0,2}/{1}] {2}" -f $n, $Arquivos.Count, $Arquivo) -ForegroundColor DarkGray
    } catch {
        $Falhas += $Arquivo
        Write-Host ("  [{0,2}/{1}] {2} - FALHOU" -f $n, $Arquivos.Count, $Arquivo) -ForegroundColor Yellow
    }
}

# Sem o script principal nao ha o que abrir
if (-not (Test-Path (Join-Path $TempFolder "Ferramentas.ps1"))) {
    Write-Host ""
    Write-Host "  Nao foi possivel baixar a ferramenta. Verifique a internet e tente de novo." -ForegroundColor Red
    return
}
if ($Falhas.Count -gt 0) {
    Write-Host "  Aviso: $($Falhas.Count) arquivo(s) de imagem/som nao baixaram; a ferramenta abre mesmo assim." -ForegroundColor Yellow
}

# 4. Ir para a pasta e executar a ferramenta
Write-Host "  Abrindo a ferramenta..." -ForegroundColor Green
Set-Location $TempFolder
powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $TempFolder "Ferramentas.ps1")
