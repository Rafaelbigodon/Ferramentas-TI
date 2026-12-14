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
    "death_note.png",
    "special_opening_sound.wav",
    "special_opening_image.png"
)

Write-Host ""
Write-Host "  IDEIA INFORMATICA - Ferramentas" -ForegroundColor Cyan

# 2b. Sempre a versao mais nova: o endereco ".../main" fica alguns minutos em cache depois de cada atualizacao.
#     Pergunta ao GitHub qual e o ultimo commit e baixa por ele (endereco fixo, sem cache velho).
#     Se a consulta falhar, usa ".../main" com um parametro novo a cada vez para furar o cache.
$Versao = ""
$Sufixo = "?t=" + [DateTime]::UtcNow.Ticks
try {
    $Sha = Invoke-RestMethod -Uri "https://api.github.com/repos/Rafaelbigodon/Ferramentas-TI/commits/main" -Headers @{ Accept = "application/vnd.github.sha" } -UserAgent "IdeiaInformatica" -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
    $Sha = "$Sha".Trim()
    if ($Sha -match '^[0-9a-f]{40}$') {
        $BaseUrl = "https://raw.githubusercontent.com/Rafaelbigodon/Ferramentas-TI/$Sha"
        $Versao = $Sha.Substring(0, 7)
        $Sufixo = ""
    }
} catch {}
if ($Versao) { Write-Host "  Versao: $Versao" -ForegroundColor DarkGray } else { Write-Host "  Versao: mais recente da main" -ForegroundColor DarkGray }
# 3. Baixar tudo para a pasta temporaria (mostra so a porcentagem, sem nomes de arquivo)
$Falhas = @()
$n = 0
foreach ($Arquivo in $Arquivos) {
    $n++
    $Destino = Join-Path $TempFolder $Arquivo
    try {
        Invoke-WebRequest -Uri "$BaseUrl/$Arquivo$Sufixo" -OutFile $Destino -UseBasicParsing -ErrorAction Stop
    } catch {
        $Falhas += $Arquivo
    }
    Write-Host ("`r  Baixando... {0,3}%" -f [int]($n * 100 / $Arquivos.Count)) -NoNewline -ForegroundColor Gray
}
Write-Host ""

# Sem o script principal nao ha o que abrir
if (-not (Test-Path (Join-Path $TempFolder "Ferramentas.ps1"))) {
    Write-Host ""
    Write-Host "  Nao foi possivel baixar a ferramenta. Verifique a internet e tente de novo." -ForegroundColor Red
    return
}
if ($Falhas.Count -gt 0) {
    Write-Host "  Aviso: alguns arquivos de imagem/som nao baixaram; a ferramenta abre mesmo assim." -ForegroundColor Yellow
    Write-Host ("  (faltaram: {0})" -f ($Falhas -join ', ')) -ForegroundColor DarkGray
}

# 4. Executar a ferramenta
# (sem entrar na pasta: uma pasta aberta no PowerShell fica travada e a limpeza ao fechar nao consegue apaga-la)
Write-Host "  Abrindo a ferramenta..." -ForegroundColor Green
powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $TempFolder "Ferramentas.ps1")
$CodigoSaida = $LASTEXITCODE

# 5. Se a ferramenta fechou antes da hora, mostrar ate onde ela chegou (para diagnostico)
$LogInicio = Join-Path $TempFolder "inicio.log"
# Ao fechar, a ferramenta apaga a propria pasta: se ela (ou o script) ja sumiu, fechou normalmente
if (-not (Test-Path (Join-Path $TempFolder "Ferramentas.ps1"))) { return }
if (Test-Path $LogInicio) {
    $Linhas = @(Get-Content $LogInicio -ErrorAction SilentlyContinue)
    $Ultima = "$($Linhas[-1])"
    if ($Ultima -match 'Elevacao recusada') {
        Write-Host "  Autorizacao negada. Rode de novo e clique em Sim." -ForegroundColor Yellow
        return
    }
    if ($Ultima -match 'Elevacao autorizada') {
        # A ferramenta reabriu como administrador (escondida): esperar ela avisar que abriu
        $Abriu = $false
        $PidFerramenta = 0
        for ($i = 0; $i -lt 60; $i++) {
            Start-Sleep -Milliseconds 500
            $Linhas = @(Get-Content $LogInicio -ErrorAction SilentlyContinue)
            $Aberta = @($Linhas -match 'Janela aberta')
            if ($Aberta.Count -gt 0) {
                if ("$($Aberta[-1])" -match 'PID (\d+)') { $PidFerramenta = [int]$Matches[1] }
                $Abriu = $true; break
            }
            if ($Linhas -match 'ERRO:') { break }
        }
        if ($Abriu) {
            # Minimiza este PowerShell enquanto a ferramenta estiver aberta e traz de volta quando ela fechar
            if ($PidFerramenta -gt 0) {
                $Console = [IntPtr]::Zero
                try {
                    if (-not ('IdeiaInicio.Console' -as [type])) {
                        Add-Type -Namespace IdeiaInicio -Name Console -MemberDefinition '[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow(); [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);' -ErrorAction Stop
                    }
                    $Console = [IdeiaInicio.Console]::GetConsoleWindow()
                } catch {}
                if ($Console -ne [IntPtr]::Zero) { [void][IdeiaInicio.Console]::ShowWindow($Console, 6) } # 6 = minimizar
                while (Get-Process -Id $PidFerramenta -ErrorAction SilentlyContinue) { Start-Sleep -Milliseconds 500 }
                if ($Console -ne [IntPtr]::Zero) { [void][IdeiaInicio.Console]::ShowWindow($Console, 9) } # 9 = restaurar
            }
            return
        }
        $Ultima = "$($Linhas[-1])"
        $CodigoSaida = "desconhecido (processo como administrador)"
    }
    if ($Ultima -notmatch 'Janela fechada') {
        Write-Host ""
        Write-Host "  A ferramenta fechou antes da hora. Tire uma foto desta tela:" -ForegroundColor Yellow
        foreach ($Linha in $Linhas) { Write-Host "    $Linha" -ForegroundColor Gray }
        Write-Host "    Codigo de saida: $CodigoSaida" -ForegroundColor Gray
    }
} else {
    Write-Host ""
    Write-Host "  A ferramenta nao chegou a iniciar (codigo $CodigoSaida)." -ForegroundColor Yellow
    Write-Host "  O Windows (Defender ou Controle Inteligente de Aplicativos) pode ter bloqueado o script." -ForegroundColor Yellow
}
