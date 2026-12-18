# #############################################################################
# # TECBOX - FERRAMENTAS DO TÉCNICO
# # Versao Grafica (PowerShell + WinForms) - V112 (submenus e ferramentas de bancada)
# #############################################################################

# --- V112: Registro das etapas da abertura (só metadados) ---
# Se a ferramenta fechar sozinha, o iniciar.ps1 mostra este registro na tela.
$script:logInicio = Join-Path $env:TEMP 'IdeiaInformatica\inicio.log'
function Write-Etapa([string]$Texto) {
    try {
        $pasta = Split-Path $script:logInicio
        if (-not (Test-Path $pasta)) { New-Item -ItemType Directory -Path $pasta -Force | Out-Null }
        ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $Texto) | Out-File -FilePath $script:logInicio -Append -Encoding utf8
    } catch {}
}
trap { Write-Etapa ("ERRO: {0} (linha {1})" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber); break }
Write-Etapa ("Inicio | Windows {0} | PowerShell {1} | Modo {2}" -f [Environment]::OSVersion.Version, $PSVersionTable.PSVersion, $ExecutionContext.SessionState.LanguageMode)

# --- 1. Verificacao de Administrador ---
if (-NOT ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Etapa "Sem administrador: pedindo elevacao"
    $arguments = "-NoProfile -ExecutionPolicy Bypass -File `"{0}`"" -f $MyInvocation.MyCommand.Path
    try {
        Start-Process powershell -ArgumentList $arguments -Verb RunAs -WindowStyle Hidden -ErrorAction Stop # V111: abre sem a janela preta
        Write-Etapa "Elevacao autorizada"
    } catch { Write-Etapa "Elevacao recusada" }
    exit
}

# --- V111: Controle da janela do console (a ferramenta já tem log próprio) ---
try {
    Add-Type -Namespace IdeiaInfo -Name JanelaConsole -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
'@ -ErrorAction Stop
    $script:consoleHwnd = [IdeiaInfo.JanelaConsole]::GetConsoleWindow()
} catch { $script:consoleHwnd = [IntPtr]::Zero }
$script:consoleEscondido = $false
function Hide-ConsoleWindow {
    if ($script:consoleHwnd -ne [IntPtr]::Zero -and [IdeiaInfo.JanelaConsole]::IsWindowVisible($script:consoleHwnd)) {
        [void][IdeiaInfo.JanelaConsole]::ShowWindow($script:consoleHwnd, 0) # 0 = esconder
        $script:consoleEscondido = $true
    }
}
function Restore-ConsoleWindow {
    # Só mostra de volta se fomos nós que escondemos (ex.: técnico rodou num PowerShell já como admin)
    if ($script:consoleEscondido) { [void][IdeiaInfo.JanelaConsole]::ShowWindow($script:consoleHwnd, 5) } # 5 = mostrar
}

# --- V113: Limpeza ao fechar (apaga a pasta temporária e tira o comando do histórico) ---
# Roda só na instância que mostrou a janela (a elevada), chamada no fim do script.
# Dispara um processo separado e escondido que espera ESTA ferramenta fechar e, só então,
# apaga %TEMP%\IdeiaInformatica e remove do histórico do PowerShell o comando de abertura.
# (Não dá para a própria ferramenta apagar a pasta de onde está rodando: os arquivos ficam travados.)
function Start-LimpezaFinal {
    try {
        $corpo = @'
try { Wait-Process -Id $pidAlvo -Timeout 30 -ErrorAction SilentlyContinue } catch {}
Start-Sleep -Milliseconds 400
# 1) Tirar o comando de abertura do historico do PowerShell (ConsoleHost_history.txt)
try {
    $h = Join-Path $env:APPDATA 'Microsoft\Windows\PowerShell\PSReadLine\ConsoleHost_history.txt'
    if (Test-Path $h) {
        $linhas = @(Get-Content -LiteralPath $h -Encoding UTF8 -ErrorAction Stop)
        $limpas = @($linhas | Where-Object { $_ -notmatch 'ideiati' -and $_ -notmatch 'bit\.ly/rafaelbigodon' })
        $enc = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllLines($h, $limpas, $enc)
    }
} catch {}
# 2) Apagar a pasta temporaria da ferramenta
try {
    $pasta = Join-Path $env:TEMP 'IdeiaInformatica'
    for ($i = 0; $i -lt 12; $i++) {
        if (-not (Test-Path $pasta)) { break }
        Remove-Item -LiteralPath $pasta -Recurse -Force -ErrorAction SilentlyContinue
        Start-Sleep -Milliseconds 300
    }
} catch {}
'@
        $completo = "`$pidAlvo = $PID`r`n" + $corpo
        $codificado = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($completo))
        Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -WorkingDirectory $env:SystemRoot -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $codificado
    } catch {}
}

# --- 2. Carregar as bibliotecas graficas (WinForms) ---
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
Import-Module BitsTransfer -ErrorAction SilentlyContinue
Write-Etapa ("Bibliotecas carregadas | console: {0}" -f $(if ($script:consoleHwnd -ne [IntPtr]::Zero) { 'ok' } else { 'sem controle' }))

# --- V109: Variável Global para o LogBox ---
$script:logBox = $null

# --- ### V109: FUNÇÃO DE LOG CENTRALIZADA ### ---
# Esta função substitui todos os Write-Host e Write-Warning
function Add-Log {
    param (
        [string]$Message,
        [string]$Type = "Info" # Opções: Info, Success, Warning, Error
    )

    $timestamp = (Get-Date -Format "HH:mm:ss")
    $logEntry = "[$timestamp] $Message"

    # 1. Escrever no console (para debug)
    switch ($Type) {
        "Success" { Write-Host $logEntry -ForegroundColor Green }
        "Warning" { Write-Host $logEntry -ForegroundColor Yellow }
        "Error"   { Write-Host $logEntry -ForegroundColor Red }
        default   { Write-Host $logEntry }
    }

    # 2. Adicionar à GUI (RichTextBox)
    if ($script:logBox -ne $null) {
        # Definir cor
        $color = $script:logBox.ForeColor # Cor padrão (depende do tema)
        switch ($Type) {
            "Success" { $color = $(if ('IdeiaInfo.Neon.Paleta' -as [type]) { [IdeiaInfo.Neon.Paleta]::Verde } else { [System.Drawing.Color]::LawnGreen }) }
            "Warning" { $color = $(if ('IdeiaInfo.Neon.Paleta' -as [type]) { [IdeiaInfo.Neon.Paleta]::Ambar } else { [System.Drawing.Color]::Yellow }) }
            "Error"   { $color = $(if ('IdeiaInfo.Neon.Paleta' -as [type]) { [IdeiaInfo.Neon.Paleta]::Vermelho } else { [System.Drawing.Color]::Red }) }
        }

        # Usar Invoke para segurança de thread
        try {
            $script:logBox.Invoke([Action]{
                $script:logBox.SelectionStart = $script:logBox.TextLength
                $script:logBox.SelectionLength = 0
                $script:logBox.SelectionColor = $color
                $script:logBox.AppendText("$logEntry`n") # Adiciona nova linha
                $script:logBox.ScrollToCaret()
            })
        } catch {
            Write-Warning "Falha ao invocar atualização do LogBox: $($_.Exception.Message)"
        }
    }
}


# --- ### Funcoes para Sons dos Botoes (V105: Alterado) ### ---
function Play-HoverSound {
}
function Play-ClickSound {
}

# --- ### V105: Funcao para Reiniciar a Musica de Fundo ### ---
function Resume-BackgroundMusic {
    # Esta função reinicia o loop da música se ela não estiver mutada.
    # Usada após um som (ex: troca de tema) interromper o loop.
    if ($backgroundMusicPlayer -ne $null -and $script:isMuted -eq $false) {
        try {
            $backgroundMusicPlayer.PlayLooping()
        } catch {
            Add-Log "Erro ao reiniciar a música de fundo." -Type "Warning"
        }
    }
}

# --- ### Pre-carregar Sons e Imagens ### ---
$PSScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition

# ### V103: Musica de Fundo (Loop) ###
# !!! IMPORTANTE: System.Media.SoundPlayer NÃO tem controle de volume! !!!
# Para ajustar o volume da música de fundo, você deve editar o arquivo
# 'background_music.wav' em um editor de áudio (ex: Audacity) e salvá-lo
# com um volume mais baixo ANTES de executar este script.
$backgroundMusicPath = "$PSScriptRoot\background_music.wav" # <-- FORNECER .WAV (Com volume ajustado)
$backgroundMusicPlayer = $null
#if (Test-Path $backgroundMusicPath) {
#   try {
#        $backgroundMusicPlayer = New-Object System.Media.SoundPlayer $backgroundMusicPath
#        $backgroundMusicPlayer.Load()
#    } catch {
#        Add-Log "ERRO ao carregar 'background_music.wav': $($_.Exception.Message)" -Type "Error"
#       $backgroundMusicPlayer = $null
#    }
# } else {
#   Add-Log "AVISO: 'background_music.wav' nao encontrado." -Type "Warning"
# }
# ### FIM V103 ###

# V97: Som de Troca de Tema (Unificado)
$themeSwitchSoundPath = "$PSScriptRoot\theme_switch_sound.wav" # <-- FORNECER .WAV
$themeSwitchSoundPlayer = $null
if (Test-Path $themeSwitchSoundPath) {
    try {
        $themeSwitchSoundPlayer = New-Object System.Media.SoundPlayer $themeSwitchSoundPath
        $themeSwitchSoundPlayer.Load()
    } catch {
        Add-Log "ERRO ao carregar 'theme_switch_sound.wav': $($_.Exception.Message)" -Type "Error"
        $themeSwitchSoundPlayer = $null
    }
} else {
    Add-Log "AVISO: 'theme_switch_sound.wav' nao encontrado." -Type "Warning"
}

# Som do Robo
$robotSoundPath = "$PSScriptRoot\robo_sound.wav" # <-- FORNECER .WAV
$robotSoundPlayer = $null
if (Test-Path $robotSoundPath) {
    try {
        $robotSoundPlayer = New-Object System.Media.SoundPlayer $robotSoundPath
        $robotSoundPlayer.Load()
    } catch {
        Add-Log "ERRO ao carregar 'robo_sound.wav': $($_.Exception.Message)" -Type "Error"
        $robotSoundPlayer = $null
    }
} else {
    Add-Log "AVISO: 'robo_sound.wav' nao encontrado." -Type "Warning"
}

# Som Death Note (Easter Egg)
$deathNoteSoundPath = "$PSScriptRoot\Death_note.wav" # <-- FORNECER .WAV
$deathNoteSoundPlayer = $null
if (Test-Path $deathNoteSoundPath) {
    try {
        $deathNoteSoundPlayer = New-Object System.Media.SoundPlayer $deathNoteSoundPath
        $deathNoteSoundPlayer.Load()
    } catch {
        Add-Log "ERRO ao carregar 'Death_note.wav': $($_.Exception.Message)" -Type "Error"
        $deathNoteSoundPlayer = $null
    }
} else {
    Add-Log "AVISO: 'Death_note.wav' nao encontrado para Easter Egg." -Type "Warning"
}


# Imagem Death Note (Easter Egg)
$deathNoteImagePath = "$PSScriptRoot\death_note.png" # <-- FORNECER .PNG
$deathNoteBGImage = $null
if (Test-Path $deathNoteImagePath) {
    try {
        $deathNoteBGImage = [System.Drawing.Image]::FromFile($deathNoteImagePath)
    } catch {
        Add-Log "ERRO ao carregar 'death_note.png': $($_.Exception.Message)" -Type "Error"
        $deathNoteBGImage = $null
    }
} else {
    Add-Log "Imagem 'death_note.png' não encontrada para Easter Egg." -Type "Warning"
}

# V98: Imagem e Som de Abertura Rara (Easter Egg)
$specialOpeningSoundPath = "$PSScriptRoot\special_opening_sound.wav" # <-- FORNECER .WAV
$specialOpeningSoundPlayer = $null
if (Test-Path $specialOpeningSoundPath) {
    try {
        $specialOpeningSoundPlayer = New-Object System.Media.SoundPlayer $specialOpeningSoundPath
        $specialOpeningSoundPlayer.Load()
    } catch {
        Add-Log "ERRO ao carregar 'special_opening_sound.wav': $($_.Exception.Message)" -Type "Error"
        $specialOpeningSoundPlayer = $null
    }
} else {
    Add-Log "AVISO: 'special_opening_sound.wav' nao encontrado para Easter Egg." -Type "Warning"
}

$specialOpeningImagePath = "$PSScriptRoot\special_opening_image.png" # <-- FORNECER .PNG
$specialOpeningBGImage = $null
if (Test-Path $specialOpeningImagePath) {
    try {
        $specialOpeningBGImage = [System.Drawing.Image]::FromFile($specialOpeningImagePath)
    } catch {
        Add-Log "ERRO ao carregar 'special_opening_image.png': $($_.Exception.Message)" -Type "Error"
        $specialOpeningBGImage = $null
    }
} else {
    Add-Log "Imagem 'special_opening_image.png' não encontrada para Easter Egg." -Type "Warning"
}



# --- ### Variaveis Globais / Script Level ### ---
$script:isClosing = $false # Flag para controlar animação de fecho
$script:currentTheme = 'dark' # V90: Controlar tema atual
$script:playSpecialOpening = (Get-Random -Minimum 1 -Maximum 101) -eq 1 # V100: 1 em 100 de chance
$script:isMuted = $false # V103: Controla a musica de fundo


# --- Som de Abertura / Saudação (V109: Logs alterados) ---
if ($script:playSpecialOpening -eq $false) {
    # Abertura Normal (99% das vezes)
    Add-Log "============================================================"
    Add-Log "Bem-vindo ao TecBox!"
    Add-Log "============================================================"
    Start-Sleep -Seconds 1
} else {
    # Abertura Rara (1% das vezes)
    Add-Log "============================================================"
    Add-Log "!!! ABERTURA RARA ATIVADA !!!" -Type "Warning"
    Add-Log "============================================================"
}

# #############################################################################
# # FUNÇÕES DOS BOTÕES (1 a 14) 
# #############################################################################

# #############################################################################
# # (BOTAO 1) ACAO: Mudar Nome do Computador E Nome Completo do Usuario (V108)
# #############################################################################
function Start-RenameComputer {
    # --- Parte 1: Renomear Computador ---
    try {
        $currentComputerName = $env:COMPUTERNAME
        Add-Log "Etapa 1: Renomear Computador. Nome atual: $currentComputerName"
        [System.Windows.Forms.Application]::DoEvents() # V110: Força atualização do log
        
        $newComputerName = [IdeiaInfo.Neon.Caixa]::Perguntar(
            "ETAPA 1/2: Por favor, insira o novo nome para este COMPUTADOR:",
            "Mudar Nome do Computador",
            $currentComputerName
        )

        # Verifica se o utilizador clicou OK e se o nome é valido
        if ($newComputerName -and $newComputerName -ne $currentComputerName -and $newComputerName -notmatch " ") {
            Add-Log "Tentando renomear o computador de '$currentComputerName' para '$newComputerName'..."
            [System.Windows.Forms.Application]::DoEvents() # V110
            
            Rename-Computer -NewName $newComputerName -Force -ErrorAction Stop
            Add-Log "SUCESSO: Nome do COMPUTADOR alterado para '$newComputerName'. Reinicie para aplicar." -Type "Success"
            [IdeiaInfo.Neon.Caixa]::Show(
                ("O nome do COMPUTADOR foi alterado para '$newComputerName'.`n`nÉ necessário REINICIAR o computador para que esta alteração tenha efeito."),
                "Nome do Computador Alterado",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
        } elseif ($newComputerName -and $newComputerName -eq $currentComputerName) {
            Add-Log "Nome do computador não alterado (igual ao atual)." -Type "Info"
        } elseif ($newComputerName -and $newComputerName -match " ") {
            Add-Log "Nome do computador não pode conter espaços." -Type "Warning"
             [IdeiaInfo.Neon.Caixa]::Show("O nome do computador não pode conter espaços.", "Erro: Nome Inválido", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        } elseif (-not $newComputerName) {
            Add-Log "Ação de renomear cancelada pelo utilizador." -Type "Warning"
            Return
        }

    } catch {
        Add-Log "ERRO ao renomear o COMPUTADOR: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show(
            ("Ocorreu um erro ao tentar renomear o COMPUTADOR:`n" + $_.Exception.Message),
            "Erro ao Renomear Computador",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    }

    # --- Parte 2: Renomear Nome Completo do Usuário Atual ---
    Add-Log "Etapa 2: Iniciando alteração do Nome Completo do usuário..."
    [System.Windows.Forms.Application]::DoEvents() # V110
    
    try {
        # Obter o nome de usuário atual (sem domínio/nome do pc)
        $currentUserNameOnly = (Get-WmiObject -Class Win32_ComputerSystem).UserName.Split('\')[-1]
        
        # V108: Usando Get-CimInstance (compatível com Win7+) em vez de Get-LocalUser
        $currentUserObject = Get-CimInstance -ClassName Win32_UserAccount -Filter "LocalAccount = True AND Name = '$currentUserNameOnly'" -ErrorAction Stop
        $currentFullName = $currentUserObject.FullName
        Add-Log "Usuário atual: '$currentUserNameOnly'. Nome completo atual: '$currentFullName'"

        # Perguntar o novo Nome Completo
        $newUserFullName = [IdeiaInfo.Neon.Caixa]::Perguntar(
            ("ETAPA 2/2: Insira o novo NOME COMPLETO para o usuário atual '$currentUserNameOnly':`n" +
             "(Este é o nome exibido na tela de login/configurações)"),
            "Mudar Nome Completo do Usuário",
            $currentFullName # Preenche com o nome atual
        )

        # Verifica se clicou OK e se o nome mudou
        if ($newUserFullName -ne $null -and $newUserFullName -ne $currentFullName) {
            Add-Log "Tentando alterar o Nome Completo de '$currentUserNameOnly' para '$newUserFullName'..."
            [System.Windows.Forms.Application]::DoEvents() # V110
            
            # V108: Usando 'net user' (compatível com Win7+) em vez de Set-LocalUser
            net user $currentUserNameOnly /fullname:"$newUserFullName"
            
            Add-Log "SUCESSO: Nome Completo do usuário '$currentUserNameOnly' alterado para '$newUserFullName'." -Type "Success"
            [IdeiaInfo.Neon.Caixa]::Show(
                "O Nome Completo do usuário foi alterado com sucesso para '$newUserFullName'.`n`nA alteração pode ser visível após reiniciar a sessão ou o computador.",
                "Nome Completo Alterado",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
        } elseif ($newUserFullName -ne $null -and $newUserFullName -eq $currentFullName) {
             Add-Log "Nome Completo do usuário não alterado (igual ao atual)." -Type "Info"
        } else { # $newUserFullName é $null (usuário clicou Cancelar na segunda caixa)
             Add-Log "Alteração do Nome Completo cancelada pelo utilizador." -Type "Warning"
        }

    } catch {
        Add-Log "ERRO ao alterar o Nome Completo do usuário: $($_.Exception.Message)" -Type "Error"
        # V108: Mensagem de erro atualizada
        if ($_.Exception.ToString() -like "*Get-CimInstance*") {
             [IdeiaInfo.Neon.Caixa]::Show(
                ("Não foi possível encontrar o usuário '$currentUserNameOnly' para alterar o Nome Completo.`n" +
                 "Esta função pode não funcionar corretamente para contas de domínio ou contas da Microsoft."),
                "Erro ao Alterar Nome Completo",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
             )
        } else {
             [IdeiaInfo.Neon.Caixa]::Show(
                ("Ocorreu um erro ao tentar alterar o Nome Completo do usuário:`n" + $_.Exception.Message),
                "Erro ao Alterar Nome Completo",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
             )
        }
    }
}


# #############################################################################
# # (BOTAO 2) ACAO: Mostrar Icones Desktop
# #############################################################################
function Start-ShowDesktopIcons {
    try {
        Add-Log "Mostrando icones classicos do Desktop..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        $RegPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\HideDesktopIcons\NewStartPanel"
        if (-not (Test-Path $RegPath)) { New-Item -Path $RegPath -Force | Out-Null }
        Set-ItemProperty -Path $RegPath -Name '{20D04FE0-3AEA-1069-A2D8-08002B30309D}' -Value 0 -Type DWord -ErrorAction Stop # Computador
        Set-ItemProperty -Path $RegPath -Name '{59031a47-3f72-44a7-89c5-5595fe6b30ee}' -Value 0 -Type DWord -ErrorAction Stop # Ficheiros do Utilizador
        Set-ItemProperty -Path $RegPath -Name '{F02C1A0D-BE21-4350-88B0-7367FC96EF3C}' -Value 0 -Type DWord -ErrorAction Stop # Rede
        Add-Log "SUCESSO: Icones do Desktop definidos para serem mostrados." -Type "Success"
        
        Add-Log "Reiniciando explorer.exe..." -Type "Info"
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 1; Start-Process explorer -ErrorAction SilentlyContinue
        [IdeiaInfo.Neon.Caixa]::Show(
            "Os icones 'Computador', 'Ficheiros do Utilizador' e 'Rede' foram definidos para aparecer na Area de Trabalho.`n`nPode ser necessario atualizar a Area de Trabalho (F5) ou reiniciar o Explorer.",
            "Icones do Desktop",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    } catch {
        Add-Log "ERRO ao definir icones do Desktop: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro nos Icones do Desktop", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 3) ACAO: Definir Energia
# #############################################################################
function Start-SetPowerNever {
    try {
        Add-Log "Definindo plano de energia para Alto Desempenho..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        $HighPerfGuid = "8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c"
        powercfg /setactive $HighPerfGuid
        Add-Log "Plano de energia ativo definido para Alto Desempenho." -Type "Info"

        Add-Log "Definindo configuracoes de energia para 'Nunca' (Tomada e Bateria)..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        # Na Tomada (AC)
        powercfg /change monitor-timeout-ac 0
        powercfg /change standby-timeout-ac 0
        # Na Bateria (DC)
        powercfg /change monitor-timeout-dc 0
        powercfg /change standby-timeout-dc 0
        Add-Log "SUCESSO: Configuracoes de energia aplicadas." -Type "Success"

        [IdeiaInfo.Neon.Caixa]::Show(
            "O plano de energia foi definido para 'Alto Desempenho'.`n`nAs configuracoes de energia (Monitor e Suspensao) foram definidas para 'Nunca' tanto na TOMADA como na BATERIA.",
            "Configuracoes de Energia",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    } catch {
        Add-Log "ERRO ao definir configuracoes de energia: $($_.Exception.Message)" -Type "Error"
        if ($_.Exception.Message -like '*powercfg /setactive*') {
             [IdeiaInfo.Neon.Caixa]::Show("Nao foi possivel definir o plano para Alto Desempenho. O plano pode nao existir nesta versao do Windows.", "Erro de Plano de Energia", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        } else {
             [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro nas Configuracoes de Energia", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
}
# #############################################################################
# # (BOTAO 4) ACAO: Desativar Inicializacao Rapida
# #############################################################################
function Start-DisableFastStartup {
    try {
        Add-Log "Desativando a Inicializacao Rapida..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        $RegPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power"
        if(Test-Path $RegPath) {
             Set-ItemProperty -Path $RegPath -Name "HiberbootEnabled" -Value 0 -Type DWord -ErrorAction Stop
             Add-Log "SUCESSO: Inicializacao Rapida desativada." -Type "Success"
             [IdeiaInfo.Neon.Caixa]::Show(
                 "A Inicializacao Rapida foi desativada com sucesso.`n`nE necessario REINICIAR o computador para que a alteracao tenha efeito.",
                 "Inicializacao Rapida",
                 [System.Windows.Forms.MessageBoxButtons]::OK,
                 [System.Windows.Forms.MessageBoxIcon]::Information
             )
        } else {
            Add-Log "AVISO: Caminho do Registo para Inicializacao Rapida nao encontrado: $RegPath" -Type "Warning"
             [IdeiaInfo.Neon.Caixa]::Show(
                 "Nao foi possivel encontrar a chave do registo para desativar a Inicializacao Rapida.",
                 "Erro",
                 [System.Windows.Forms.MessageBoxButtons]::OK,
                 [System.Windows.Forms.MessageBoxIcon]::Warning
             )
        }
    } catch {
        Add-Log "ERRO ao desativar a Inicializacao Rapida: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro na Inicializacao Rapida", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 5) ACAO: Diagnostico de Drivers (dxdiag, devmgmt)
# #############################################################################
function Start-DriverDiagnostics {
    try {
        Add-Log "Abrindo Ferramentas de Diagnostico de Drivers..."
        [System.Windows.Forms.Application]::DoEvents() # V110

        Add-Log "Abrindo Gestor de Dispositivos (devmgmt.msc)..."
        Start-Process "devmgmt.msc"

        Add-Log "Abrindo Ferramenta de Diagnostico do DirectX (dxdiag.exe)..."
        Start-Process "dxdiag.exe"

        Add-Log "Tentando abrir a Camera..."
        try {
            Start-Process "microsoft.windows.camera:" -ErrorAction Stop
        } catch {
            Add-Log "AVISO: Nao foi possivel abrir a app 'Camera'. Pode nao estar instalada." -Type "Warning"
        }

        [IdeiaInfo.Neon.Caixa]::Show(
            ("As ferramentas de diagnostico foram abertas:`n`n" +
             "1. GESTOR DE DISPOSITIVOS: Procure por icones '!' amarelos (problemas de driver).`n" +
             "2. DXDIAG: Verifique as abas 'Ecra' e 'Som' para problemas reportados.`n" +
             "3. CAMERA: Verifique se a imagem aparece corretamente."),
            "Diagnostico de Drivers",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )

    } catch {
        Add-Log "ERRO ao abrir ferramentas de diagnostico: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro no Diagnostico", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 6) ACAO: Configurar Impressora (V108: Compatibilidade Total)
# #############################################################################
function Start-PrinterScript {
    try {
        Add-Log "Iniciando Assistente de Impressora..."
        [System.Windows.Forms.Application]::DoEvents() # V110

        # --- Etapa 1: Criar Utilizador (REVISADO V108) ---
        Add-Log "[ETAPA 1/4] Verificando/Criando utilizador 'Impressora'..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        $Username = "Impressora"
        # V108: Senha mais complexa para evitar falha de política de segurança (ex: Win10/11 Pro)
        $PasswordString = "Impressora@123" 
        
        # 1. Verificar se o usuário já existe (método compatível com Win7+)
        $userExists = $false
        $netUserTest = net user $Username 2>&1
        if ($LASTEXITCODE -eq 0) {
            $userExists = $true
        }

        if ($userExists) {
            Add-Log "AVISO: Utilizador '$Username' já existe. Pulando criação." -Type "Warning"
        } else {
            # 2. Se não existe, tentar criar
            Add-Log "Utilizador '$Username' não encontrado. Tentando criar..."
            [System.Windows.Forms.Application]::DoEvents() # V110
            
            try {
                # V108: Usando 'net user' para máxima compatibilidade (Win10/11 Home/Pro, Win7)
                net user $Username $PasswordString /add /comment:"Utilizador para acesso a impressoras compartilhadas" /expires:never /passwordchg:no
                
                if ($LASTEXITCODE -ne 0) {
                    # Se net user falhar (ex: $LASTEXITCODE é 2245 para política de senha)
                    throw "Falha ao executar 'net user'. Código de saída: $LASTEXITCODE. Verifique a política de senhas."
                }
                
                Add-Log "SUCESSO: Utilizador '$Username' criado com a senha '$PasswordString'." -Type "Success"
                [IdeiaInfo.Neon.Caixa]::Show(
                    "O usuário 'Impressora' foi criado com sucesso.`n`nSenha: $PasswordString`n`nAnote esta senha, ela pode ser necessária para o compartilhamento.",
                    "Usuário Criado",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information
                )

            } catch {
                # Se 'net user' falhar (ex: política de senha)
                Add-Log "ERRO CRÍTICO ao criar usuário: $($_.Exception.Message)" -Type "Error"
                [IdeiaInfo.Neon.Caixa]::Show(
                    ("Não foi possível criar o usuário 'Impressora'.`n`nERRO: " + $_.Exception.Message + "`n`nVerifique se a política de complexidade de senha do Windows está bloqueando a criação. O script tentou usar a senha '$PasswordString'."),
                    "Erro na Criação do Usuário",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Error
                )
                return # V108: Parar a função aqui, não adianta continuar
            }
        }

        # --- Etapa 2: Aplicar Correcao RPC ---
        Add-Log "[ETAPA 2/4] Aplicando correcao de compartilhamento (RPC)..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        try {
            Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Print" -Name "RpcAuthnLevelPrivacyEnabled" -Value 0 -Type DWord -ErrorAction Stop
            Add-Log "SUCESSO: Chave 'RpcAuthnLevelPrivacyEnabled' definida para 0." -Type "Success"
        } catch {
             Add-Log "ERRO ao definir chave RPC: $($_.Exception.Message)" -Type "Error"
        }

        # --- Etapa 3: Permissoes do Registo (HKCU) ---
        Add-Log "[ETAPA 3/4] Definindo permissoes do Registo (HKCU)..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        try {
            $path = 'Registry::HKEY_CURRENT_USER\Software\Microsoft\Windows NT\CurrentVersion\Windows'
            if(Test-Path $path) {
                $acl = Get-Acl -Path $path
                $rule1 = New-Object System.Security.AccessControl.RegistryAccessRule('Todos', 'FullControl', 'ContainerInherit', 'None', 'Allow')
                $rule2 = New-Object System.Security.AccessControl.RegistryAccessRule('Convidados', 'FullControl', 'ContainerInherit', 'None', 'Allow')
                $acl.SetAccessRule($rule1)
                $acl.SetAccessRule($rule2)
                Set-Acl -Path $path -AclObject $acl -ErrorAction Stop
                Add-Log "SUCESSO: Permissoes do Registo (HKCU) definidas." -Type "Success"
            } else {
                 Add-Log "AVISO: Caminho do Registo HKCU nao encontrado: $path" -Type "Warning"
            }
        } catch {
             Add-Log "ERRO ao definir permissoes HKCU: $($_.Exception.Message)" -Type "Error"
        }

        # --- Etapa 4: Selecao Grafica e Compartilhamento ---
        Add-Log "[ETAPA 4/4] Abrindo selecao de impressora..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        $choice = Get-Printer | Select-Object Name | Out-GridView -Title 'Selecione a impressora e clique OK' -PassThru

        if ($null -eq $choice) { throw 'Nenhuma impressora foi selecionada. Script cancelado.' }

        $PrinterName = $choice.Name
        Add-Log "Voce selecionou: $PrinterName" -Type "Info"
        Set-Printer -Name $PrinterName -Shared $true -ShareName $PrinterName -ErrorAction Stop
        Add-Log "SUCESSO: Impressora '$PrinterName' compartilhada." -Type "Success"

        # --- Etapa Final: Instrucoes Manuais ---
        [IdeiaInfo.Neon.Caixa]::Show(
            "SUCESSO! A impressora foi compartilhada.`n`nA proxima etapa (permissoes de seguranca) deve ser feita manualmente (devido a limitacoes do seu Windows):`n`n1. Clique com o botao direito em '$PrinterName'.`n2. Selecione 'Propriedades da impressora'.`n3. Clique na aba 'Seguranca' e defina as permissoes.`n`nA janela de Impressoras sera aberta.",
            "Processo Concluido",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )

        start ms-settings:printers

    } catch {
        Add-Log "ERRO: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro no Script da Impressora", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 7) ACAO: Reiniciar Spooler
# #############################################################################
function Start-RestartSpooler {
    try {
        Add-Log "Reiniciando o Spooler de Impressao..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        Restart-Service Spooler -Force -ErrorAction Stop
        Add-Log "SUCESSO: Spooler de Impressao reiniciado." -Type "Success"
        [IdeiaInfo.Neon.Caixa]::Show(
            "O servico Spooler de Impressao foi reiniciado com sucesso.",
            "Spooler Reiniciado",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    } catch {
        Add-Log "ERRO ao reiniciar o Spooler: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro ao Reiniciar Spooler", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 8) ACAO: Abrir Ninite.com
# #############################################################################
function Start-OpenNinite {
    $url = "https://ninite.com"
    [IdeiaInfo.Neon.Caixa]::Show(
        ("O site Ninite.com sera aberto no seu navegador padrao.`nUse-o para selecionar e instalar aplicativos essenciais rapidamente."),
        "Abrir Ninite.com",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
    try {
        Add-Log "Abrindo Ninite.com no navegador..."
        Start-Process $url -ErrorAction Stop
        Add-Log "SUCESSO: Link Ninite aberto." -Type "Success"
    } catch {
        Add-Log "ERRO ao abrir Ninite.com: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show(("Ocorreu um erro ao tentar abrir o Ninite:`n" + $_.Exception.Message), "Erro ao Abrir Link", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 9) ACAO: Abrir Link de Download do Office 365
# #############################################################################
function Start-OpenOfficeDownloadLink {
    # --- URL para Instalador ONLINE ---
    $url = "https://c2rsetup.officeapps.live.com/c2r/download.aspx?ProductreleaseID=O365ProPlusRetail&platform=x64&language=pt-br&version=O16GA"
    # Mensagem inicial
    [IdeiaInfo.Neon.Caixa]::Show(
        ("O seu navegador padrao sera aberto no link de download do instalador ONLINE do Office 365 (PT-BR x64).`n`nURL: " + $url + "`n`nClique OK para continuar."),
        "Abrir Link de Download",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
    try {
        Add-Log "Abrindo URL de download do Office 365 no navegador: $url"
        Start-Process $url -ErrorAction Stop
        Add-Log "SUCESSO: Link aberto no navegador." -Type "Success"
    } catch {
        Add-Log "ERRO ao abrir o URL no navegador: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show(("Ocorreu um erro ao tentar abrir o link no seu navegador:`n" + $_.Exception.Message), "Erro ao Abrir Link", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 10) ACAO: Criar Atalhos Office
# #############################################################################
function Start-CreateOfficeShortcuts {
    $ErrorMessages = @()
    $SuccessMessages = @()
    $DesktopPath = [Environment]::GetFolderPath("Desktop")
    # Tenta encontrar os executaveis em locais comuns
    $OfficePaths = @( "$env:ProgramFiles\Microsoft Office\root\Office16", "$env:ProgramFiles(x86)\Microsoft Office\root\Office16", "$env:ProgramFiles\Microsoft Office\Office16", "$env:ProgramFiles(x86)\Microsoft Office\Office16" )
    $Apps = @{ "WINWORD.EXE" = "Microsoft Word"; "EXCEL.EXE" = "Microsoft Excel"; "POWERPNT.EXE" = "Microsoft PowerPoint" }
    $WshShell = New-Object -ComObject WScript.Shell
    Add-Log "Criando atalhos do Office na Area de Trabalho..."
    [System.Windows.Forms.Application]::DoEvents() # V110
    
    foreach ($exeName in $Apps.Keys) {
        $foundPath = $null
        foreach ($officePath in $OfficePaths) { $fullPath = Join-Path -Path $officePath -ChildPath $exeName; if (Test-Path $fullPath) { $foundPath = $fullPath; break } }
        if ($foundPath) {
            $linkName = $Apps[$exeName] + ".lnk"; $linkPath = Join-Path -Path $DesktopPath -ChildPath $linkName
            try { $shortcut = $WshShell.CreateShortcut($linkPath); $shortcut.TargetPath = $foundPath; $shortcut.Save(); $Msg = "Atalho para $($Apps[$exeName]) criado com sucesso."; Add-Log $Msg -Type "Success"; $SuccessMessages += $Apps[$exeName] }
            catch { $ErrorMessage = "ERRO ao criar atalho para $($Apps[$exeName]): $($_.Exception.Message)"; Add-Log $ErrorMessage -Type "Error"; $ErrorMessages += $Apps[$exeName] }
        } else { $ErrorMessage = "AVISO: Executavel $($exeName) nao encontrado nos caminhos padrao."; Add-Log $ErrorMessage -Type "Warning"; $ErrorMessages += $Apps[$exeName] }
    }
    # --- Mensagem Final ---
    $FinalMessage = ""; if ($SuccessMessages.Count -gt 0) { $FinalMessage += "Atalhos criados com sucesso para: " + ($SuccessMessages -join ', ') + ".`n`n" }; if ($ErrorMessages.Count -gt 0) { $FinalMessage += "Falha ao criar/encontrar atalhos para: " + ($ErrorMessages -join ', ') + "." }
    if ($FinalMessage) { if ($ErrorMessages.Count -gt 0) { [IdeiaInfo.Neon.Caixa]::Show($FinalMessage, "Resultado Atalhos Office", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) } else { [IdeiaInfo.Neon.Caixa]::Show($FinalMessage, "Resultado Atalhos Office", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) } }
    else { [IdeiaInfo.Neon.Caixa]::Show("Nenhuma acao realizada para os atalhos do Office (Office nao encontrado?).", "Atalhos Office", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) }
}

# #############################################################################
# # (BOTAO 11) ACAO: Corrigir Compartilhamento de Rede (SMB)
# #############################################################################
function Start-SmbScript {
    # --- AVISO DE SEGURANCA ---
    $aviso = "AVISO DE SEGURANCA GRAVE:`n`nVoce esta prestes a desativar protecoes fundamentais do Windows (assinatura SMB e bloqueio de logon de convidado).`n`nIsto torna o PC vulneravel a ataques de rede e ransomware.`n`nUse apenas se confiar 100% na sua rede privada.`n`nDeseja continuar?"
    $resultado = [IdeiaInfo.Neon.Caixa]::Show($aviso, "Confirmacao de Seguranca", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
    if ($resultado -eq 'No') {
        Add-Log "Acao Corrigir Rede (SMB) cancelada pelo utilizador." -Type "Warning"
        [IdeiaInfo.Neon.Caixa]::Show("Acao cancelada pelo utilizador.", "Cancelado", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }
    # --- Execucao do Script ---
    try {
        Add-Log "Iniciando Correcao de Compartilhamento de Rede (SMB)..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        Add-Log "[ETAPA 1/2] Desativando assinatura SMB..."
        Set-SmbClientConfiguration -RequireSecuritySignature $false -Confirm:$false -ErrorAction Stop
        Add-Log "[ETAPA 2/2] Ativando logons de convidado inseguros..."
        Set-SmbClientConfiguration -EnableInsecureGuestLogons $true -Confirm:$false -ErrorAction Stop
        Add-Log "SUCESSO: Configuracoes inseguras aplicadas." -Type "Error" # Visto como um log de segurança
        $msgFinal = "CONCLUIDO. A SEGURANCA DA SUA REDE FOI REDUZIDA.`n`nE necessario REINICIAR o computador agora para que as alteracoes tenham efeito.`n`nDeseja reiniciar agora?"
        $resultadoFinal = [IdeiaInfo.Neon.Caixa]::Show($msgFinal, "Reiniciar Agora?", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($resultadoFinal -eq 'Yes') {
            Add-Log "Reiniciando o computador..." -Type "Warning"
            Restart-Computer -Force
        }
    } catch {
        Add-Log "ERRO: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro no Script SMB", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 12) ACAO: Ativar Windows e Office
# #############################################################################
function Start-NewButtonAction {
    try {
        Add-Log "Iniciando Ativador..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        # --- ### COLOQUE O SEU CODIGO POWERSHELL AQUI ### ---
        irm https:\\get.activated.win | iex
        # --- Fim do seu comando ---
    } catch {
        Add-Log "ERRO na Acao do Botao 12: $($_.Exception.Message)" -Type "Error"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Erro na Ativacao", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 13) ACAO: Desativar BitLocker (Lab)
# #############################################################################
function Start-DisableBitLocker {
    # --- AVISO DE PERIGO ---
    $aviso = "AVISO DE PERIGO (APENAS LABORATORIO):`n`nVoce esta prestes a DESATIVAR permanentemente o BitLocker na unidade C:.`n`nIsto iniciara a DESCRIPTOGRAFIA total do disco.`n`nEste processo e IRREVERSIVEL e pode demorar MUITO TEMPO.`n`nDeseja continuar?"
    $resultado = [IdeiaInfo.Neon.Caixa]::Show($aviso, "Confirmacao de Descriptografia", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Error)
    if ($resultado -eq 'No') {
        Add-Log "Acao Desativar BitLocker cancelada pelo utilizador." -Type "Warning"
        [IdeiaInfo.Neon.Caixa]::Show("Acao cancelada pelo utilizador.", "Cancelado", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }

    try {
        Add-Log "Iniciando desativacao do BitLocker..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        Add-Log "Verificando status do BitLocker em C:..."
        $status = Get-BitLockerVolume -MountPoint "C:" -ErrorAction SilentlyContinue

        if ($null -eq $status) {
            throw "Nao foi possivel obter o status do BitLocker. A unidade C: existe ou o BitLocker esta instalado?"
        }

        if ($status.ProtectionStatus -eq 'Off') {
            Add-Log "AVISO: BitLocker ja esta desativado em C:." -Type "Warning"
            [IdeiaInfo.Neon.Caixa]::Show(
                "O BitLocker ja esta desativado na unidade C:.",
                "BitLocker Desativado",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
            return
        }

        Add-Log "Iniciando desativacao (descriptografia) do BitLocker em C:..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        Disable-BitLocker -MountPoint "C:" -ErrorAction Stop

        Add-Log "SUCESSO: Descriptografia iniciada." -Type "Success"
        [IdeiaInfo.Neon.Caixa]::Show(
            "SUCESSO! A descriptografia do BitLocker foi iniciada na unidade C:.`n`nO processo continuara em segundo plano e pode demorar muito tempo (horas).`n`nO BitLocker sera permanentemente desativado quando a descriptografia estiver concluida.",
            "Descriptografia Iniciada",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )

    } catch {
        Add-Log "ERRO ao desativar o BitLocker: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show($_.Exception.Message, "Erro ao Desativar BitLocker", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# #############################################################################
# # (BOTAO 14) ACAO: Instalar Win 11 (Bypass) - (NOVO V102)
# #############################################################################
function Start-InstallWin11 {
    # 1. Mensagem de Confirmação (como o 'pause' do .bat)
    $confirmResult = [IdeiaInfo.Neon.Caixa]::Show(
        ("ATENÇÃO: Esta ação tentará iniciar a instalação do Windows 11 (ignorando os requisitos).`n`n" +
         "Certifique-se de que a imagem ISO do Windows 11 já está montada (aparecendo como uma unidade de CD/DVD, ex: D: ou E:).`n`n" +
         "Deseja continuar?"),
        "Instalador do Windows 11 (Bypass)",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    
    if ($confirmResult -eq 'No') {
        Add-Log "Instalação do Win 11 cancelada pelo usuário." -Type "Warning"
        return
    }

    # 2. Encontrar a Unidade da ISO (Lógica do 'for' loop)
    Add-Log "Verificando a unidade da ISO do Windows 11..."
    [System.Windows.Forms.Application]::DoEvents() # V110
    
    $isoDrive = $null
    # Get-Volume é mais confiável para encontrar drives de CD/DVD (ISOs montadas)
    $cdDrives = Get-Volume | Where-Object { $_.DriveType -eq 'CD-ROM' -and $_.DriveLetter }

    foreach ($drive in $cdDrives) {
        $driveLetter = $drive.DriveLetter
        # O .bat procurava por setup.exe na raiz
        $setupPath = "${driveLetter}:\setup.exe"
        if (Test-Path $setupPath) {
            $isoDrive = "${driveLetter}:"
            Add-Log "SUCESSO: Unidade da ISO detectada: $isoDrive" -Type "Success"
            break # Encontramos, parar de procurar
        }
    }

    # 3. Lidar com Erro (Se não encontrar)
    if ($null -eq $isoDrive) {
        Add-Log "ERRO: Unidade da ISO não encontrada!" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show(
            "Nenhuma unidade de ISO montada com 'setup.exe' foi encontrada.`n`nPor favor, monte a imagem ISO do Windows 11 e tente novamente.",
            "Erro: ISO Não Encontrada",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return
    }

    # 4. Preparar e Executar o Comando (Setupprep.exe)
    $sourcesDir = Join-Path -Path $isoDrive -ChildPath "sources"
    $setupPrepExe = Join-Path -Path $sourcesDir -ChildPath "Setupprep.exe"

    if (-not (Test-Path $setupPrepExe)) {
        Add-Log "ERRO: 'Setupprep.exe' não encontrado em $sourcesDir" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show(
            "Erro: 'Setupprep.exe' não foi encontrado em '$sourcesDir'.`n`nA ISO pode estar corrompida ou não é uma ISO de instalação do Windows.",
            "Erro: Arquivo Faltando",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return
    }
    
    # 5. Executar o comando do .bat
    try {
        Add-Log "Iniciando o processo de instalação: $setupPrepExe /product server"
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        Start-Process -FilePath $setupPrepExe -ArgumentList "/product server" -WorkingDirectory $sourcesDir -ErrorAction Stop
        
        [IdeiaInfo.Neon.Caixa]::Show(
            "O instalador do Windows 11 (Bypass) foi iniciado!`n`nSiga as instruções na nova janela para concluir a instalação.",
            "Instalação Iniciada",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )

    } catch {
        Add-Log "ERRO ao executar o Setupprep.exe: $($_.Exception.Message)" -Type "Error"
        [IdeiaInfo.Neon.Caixa]::Show(
            ("Ocorreu um erro ao tentar iniciar o instalador:`n" + $_.Exception.Message),
            "Erro na Execução",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    }
}


# #############################################################################
# # (EASTER EGG - Icone Matrix) ACAO: Alternar Tema (V90)
# #############################################################################
# A lógica agora está no evento Add_Click do $matrixIcon


# #############################################################################
# # V111: EXECUTOR DE TAREFAS EM SEGUNDO PLANO
# # Roda a tarefa num processo separado (Start-Job) e manda as mensagens para o
# # log da janela, sem travar a ferramenta. Dentro da tarefa, escreva linhas
# # começando com "OK|", "AVISO|" ou "ERRO|" para colorir o log.
# #############################################################################
$script:tarefasAtivas = New-Object System.Collections.ArrayList
$script:timerTarefas = New-Object System.Windows.Forms.Timer
$script:timerTarefas.Interval = 700
$script:timerTarefas.Add_Tick({
    foreach ($t in @($script:tarefasAtivas)) {
        $saida = @(Receive-Job -Job $t.Job -ErrorAction SilentlyContinue 2>&1)
        foreach ($item in $saida) {
            if ($item -is [System.Management.Automation.ErrorRecord]) { Add-Log "$($t.Nome): $($item.Exception.Message)" -Type "Error"; continue }
            $linha = "$item".Trim()
            if (-not $linha) { continue }
            if ($linha -match '^(OK|AVISO|ERRO)\|(.*)$') {
                $tipo = @{ 'OK' = 'Success'; 'AVISO' = 'Warning'; 'ERRO' = 'Error' }[$Matches[1]]
                Add-Log $Matches[2] -Type $tipo
            } else { Add-Log $linha }
        }
        if ($t.Job.State -in @('Completed', 'Failed', 'Stopped')) {
            if ($t.Job.State -eq 'Failed') { Add-Log "$($t.Nome): falhou." -Type "Error" }
            else { Add-Log "$($t.Nome): concluído." -Type "Success" }
            Remove-Job -Job $t.Job -Force -ErrorAction SilentlyContinue
            if ($t.Botao -ne $null -and -not $t.Botao.IsDisposed) { try { $t.Botao.Enabled = $true } catch {} }
            [void]$script:tarefasAtivas.Remove($t)
        }
    }
    if ($script:tarefasAtivas.Count -eq 0) { $script:timerTarefas.Stop() }
})

function Start-TarefaFundo {
    param(
        [string]$Nome,
        [scriptblock]$Script,
        [System.Windows.Forms.Button]$Botao = $null,
        [object[]]$Argumentos = @()
    )
    if (@($script:tarefasAtivas | Where-Object { $_.Nome -eq $Nome }).Count -gt 0) {
        Add-Log "$Nome já está em andamento." -Type "Warning"; return
    }
    Add-Log "$Nome`: iniciado (a janela continua livre)." -Type "Info"
    $job = Start-Job -Name $Nome -ScriptBlock $Script -ArgumentList $Argumentos
    if ($Botao -ne $null) { $Botao.Enabled = $false }
    [void]$script:tarefasAtivas.Add([pscustomobject]@{ Nome = $Nome; Job = $job; Botao = $Botao })
    $script:timerTarefas.Start()
}

function Confirm-Acao {
    param([string]$Texto, [string]$Titulo = "Confirmar")
    $r = [IdeiaInfo.Neon.Caixa]::Show($Texto, $Titulo, [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
    return ($r -eq [System.Windows.Forms.DialogResult]::Yes)
}

# #############################################################################
# # (NOVO V111) ACAO: Informações do PC e saúde (discos, bateria)
# #############################################################################
function Get-InfoPCTexto {
    $sb = New-Object System.Text.StringBuilder
    function L([string]$t = "") { [void]$sb.AppendLine($t) }
    function GB($b) { if ($b) { "{0:N0} GB" -f ($b / 1GB) } else { "?" } }

    L "INFORMAÇÕES DO PC - $env:COMPUTERNAME  ($(Get-Date -Format 'dd/MM/yyyy HH:mm'))"
    L ("=" * 60)

    try {
        $cs = Get-CimInstance Win32_ComputerSystem
        $bios = Get-CimInstance Win32_BIOS
        $placa = Get-CimInstance Win32_BaseBoard
        L "COMPUTADOR"
        $fabModelo = "$($cs.Manufacturer) $($cs.Model)"
        if ($fabModelo -match 'System manufacturer|System Product Name|To be filled|Default string') { $fabModelo = "Genérico (PC montado - veja a placa-mãe)" }
        L "  Fabricante/Modelo : $fabModelo"
        L "  Placa-mãe         : $($placa.Manufacturer) $($placa.Product)"
        L "  Serial (BIOS)     : $($bios.SerialNumber)"
        L "  BIOS              : $($bios.SMBIOSBIOSVersion) ($(if ($bios.ReleaseDate) { $bios.ReleaseDate.ToString('dd/MM/yyyy') }))"
        $fw = try { if (Confirm-SecureBootUEFI -ErrorAction Stop) { "UEFI (Secure Boot ligado)" } else { "UEFI (Secure Boot desligado)" } } catch { if ($env:firmware_type) { $env:firmware_type } else { "Legacy/BIOS" } }
        L "  Firmware          : $fw"
        L
    } catch { L "  (erro ao ler dados do computador)"; L }

    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $reg = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
        L "WINDOWS"
        L "  Versão            : $($os.Caption) $($reg.DisplayVersion) (build $($os.BuildNumber).$($reg.UBR)) $($os.OSArchitecture)"
        L "  Instalado em      : $($os.InstallDate.ToString('dd/MM/yyyy'))"
        $up = (Get-Date) - $os.LastBootUpTime
        L "  Ligado há         : $($up.Days)d $($up.Hours)h $($up.Minutes)min"
        L
    } catch {}

    try {
        $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
        L "PROCESSADOR"
        L "  $($cpu.Name.Trim())"
        L "  $($cpu.NumberOfCores) núcleos / $($cpu.NumberOfLogicalProcessors) threads"
        L
    } catch {}

    try {
        $mods = @(Get-CimInstance Win32_PhysicalMemory)
        $tot = ($mods | Measure-Object Capacity -Sum).Sum
        L "MEMÓRIA RAM  - total $(GB $tot)"
        foreach ($m in $mods) {
            L ("  {0,-12} {1,6}  {2} MHz  {3} {4}" -f $m.DeviceLocator, (GB $m.Capacity), $m.ConfiguredClockSpeed, "$($m.Manufacturer)".Trim(), "$($m.PartNumber)".Trim())
        }
        L
    } catch {}

    try {
        L "VÍDEO"
        foreach ($v in Get-CimInstance Win32_VideoController) { L "  $($v.Name)  (driver $($v.DriverVersion))" }
        L
    } catch {}

    L "DISCOS E SAÚDE"
    try {
        $falha = @{}
        try { Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus -ErrorAction Stop | ForEach-Object { $falha[$_.InstanceName] = $_.PredictFailure } } catch {}
        foreach ($d in Get-PhysicalDisk | Sort-Object DeviceId) {
            $tipo = if ($d.MediaType -eq 'SSD') { 'SSD' } elseif ($d.MediaType -eq 'HDD') { 'HD' } else { "$($d.MediaType)" }
            $saude = switch ("$($d.HealthStatus)") { 'Healthy' { 'Saudável' } 'Warning' { 'ATENÇÃO' } 'Unhealthy' { 'COM DEFEITO' } default { "$($d.HealthStatus)" } }
            L ("  Disco {0}: {1}  [{2}, {3}, {4}]  Saúde: {5}" -f $d.DeviceId, $d.FriendlyName, $tipo, $d.BusType, (GB $d.Size), $saude)
            try {
                $r = $d | Get-StorageReliabilityCounter -ErrorAction Stop
                $extra = @()
                if ($r.Temperature) { $extra += "Temp $($r.Temperature)°C" }
                if ($d.MediaType -ne 'HDD') {
                    $vs = Get-VidaSmart -Numero ([int]$d.DeviceId)
                    if ($vs) { $extra += "Desgaste $(100 - $vs.Vida)% (vida restante $($vs.Vida)%)" + $(if ($vs.Aviso) { " - ATENÇÃO: $($vs.Aviso)" } else { '' }) }
                    elseif ($r.Wear -ne $null -and ($r.Wear -gt 0 -or "$($d.BusType)" -eq 'NVMe')) { $extra += "Desgaste $($r.Wear)%" }
                    else { $extra += "Desgaste não informado" }
                }
                if ($r.PowerOnHours) { $extra += "Ligado $($r.PowerOnHours) h" }
                if ($r.ReadErrorsTotal) { $extra += "Erros de leitura $($r.ReadErrorsTotal)" }
                if ($extra.Count) { L "           $($extra -join '  |  ')" }
            } catch {}
        }
        if ($falha.Values -contains $true) { L "  !!! SMART: algum disco está avisando que vai falhar. Faça backup !!!" }
        elseif ($falha.Count -gt 0) { L "  SMART: nenhum aviso de falha." }
    } catch { L "  (não foi possível ler os discos)" }
    try {
        foreach ($v in Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3") {
            L ("  Unidade {0}  {1} livres de {2}" -f $v.DeviceID, (GB $v.FreeSpace), (GB $v.Size))
        }
    } catch {}
    L

    try {
        $bat = Get-CimInstance Win32_Battery -ErrorAction Stop
        if ($bat) {
            L "BATERIA"
            L "  Carga atual       : $($bat.EstimatedChargeRemaining)%"
            try {
                $proj = (Get-CimInstance -Namespace root\wmi -ClassName BatteryStaticData -ErrorAction Stop | Select-Object -First 1).DesignedCapacity
                $atual = (Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity -ErrorAction Stop | Select-Object -First 1).FullChargedCapacity
                if ($proj -gt 0 -and $atual -gt 0) {
                    L ("  Saúde            : {0:N0}%  (carga máxima {1} mWh de {2} mWh de fábrica)" -f ($atual * 100 / $proj), $atual, $proj)
                }
            } catch {}
            L
        }
    } catch {}

    try {
        L "REDE"
        foreach ($n in Get-CimInstance Win32_NetworkAdapterConfiguration -Filter "IPEnabled=true") {
            $ip = ($n.IPAddress | Where-Object { $_ -match '^\d+\.' }) -join ', '
            L "  $($n.Description)"
            L "      IP $ip   MAC $($n.MACAddress)   Gateway $(($n.DefaultIPGateway) -join ', ')"
        }
    } catch {}

    return $sb.ToString()
}

function Show-InfoPC {
    Add-Log "Coletando informações do PC..." -Type "Info"
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try { $texto = Get-InfoPCTexto } finally { $form.Cursor = [System.Windows.Forms.Cursors]::Default }

    # V113: cada seção do relatório vira um cartão, em duas colunas; o texto puro continua para o "Copiar tudo"
    $c = Get-CoresTema
    $dlg = New-JanelaAuxiliar -Titulo "Informações do PC  ·  $env:COMPUTERNAME" -Largura 920 -Altura 640
    $dlg.StartPosition = "CenterScreen"
    $rolagem = New-Object System.Windows.Forms.Panel
    $rolagem.Location = New-Object System.Drawing.Point(0, 0); $rolagem.Size = New-Object System.Drawing.Size(920, 586)
    $rolagem.AutoScroll = $true; $rolagem.BackColor = $c.Fundo

    # separa o texto em seções: linha sem recuo = título; linhas com recuo = conteúdo
    $secoes = New-Object System.Collections.ArrayList; $atual = $null
    foreach ($linha in ($texto -split "`r?`n")) {
        if ($linha -match '^\s*$' -or $linha -match '^=+$' -or $linha -like 'INFORMAÇÕES DO PC*') { continue }
        if ($linha -notmatch '^\s') { $atual = @{ Titulo = $linha.Trim(); Linhas = New-Object System.Collections.ArrayList }; [void]$secoes.Add($atual); continue }
        if ($atual -eq $null) { $atual = @{ Titulo = ''; Linhas = New-Object System.Collections.ArrayList }; [void]$secoes.Add($atual) }
        [void]$atual.Linhas.Add($linha)
    }

    $larg = 428; $alturaCol = @(12, 12); $xCol = @(16, 456)
    $fonte = New-Object System.Drawing.Font($defaultFontFamily, 9)
    $fonteChave = New-Object System.Drawing.Font($defaultFontFamily, 8.5)
    foreach ($sec in $secoes) {
        $k = New-Cartao -X 0 -Y 0 -Largura $larg -Altura 40 -Titulo $sec.Titulo
        $y = 32
        foreach ($l in $sec.Linhas) {
            $t = $l.Trim()
            $cor = if ($t -match '!!!|COM DEFEITO|vai falhar') { $c.Vermelho } elseif ($t -cmatch 'ATENÇÃO|Saúde: Aviso') { $c.Ambar } elseif ($t -match 'nenhum aviso de falha') { $c.Verde } else { $c.Texto }
            $recuo = if ($l -match '^\s{5,}') { 14 } else { 0 }   # linhas de detalhe (ex.: temperatura do disco)
            if ($t -match '^(.+?)\s+:\s(.*)$') {
                # "Chave : valor" vira rótulo apagado + valor
                $ch = New-RotuloNeon -Texto $Matches[1] -X 14 -Y $y -Largura 120 -Altura 18 -Apagado
                $ch.Font = $fonteChave
                $v = New-RotuloNeon -Texto $Matches[2] -X 136 -Y $y -Cor $cor
                $v.Font = $fonte; $v.MaximumSize = New-Object System.Drawing.Size(($larg - 150), 0)
                $k.Controls.AddRange(@($ch, $v)); $y += [math]::Max(20, $v.PreferredHeight + 3)
            } else {
                $v = New-RotuloNeon -Texto $t -X (14 + $recuo) -Y $y -Cor $(if ($recuo) { $c.Apagado } else { $cor })
                $v.Font = $(if ($recuo) { $fonteChave } else { $fonte }); $v.MaximumSize = New-Object System.Drawing.Size(($larg - 28 - $recuo), 0)
                $k.Controls.Add($v); $y += $v.PreferredHeight + 3
            }
        }
        $k.Height = $y + 10
        # vai para a coluna mais baixa
        $col = if ($alturaCol[1] -lt $alturaCol[0]) { 1 } else { 0 }
        $k.Location = New-Object System.Drawing.Point($xCol[$col], $alturaCol[$col])
        $alturaCol[$col] += $k.Height + 10
        $rolagem.Controls.Add($k)
    }
    # folga no fim da rolagem
    $fim = New-Object System.Windows.Forms.Label; $fim.Size = New-Object System.Drawing.Size(1, 6); $fim.Location = New-Object System.Drawing.Point(0, ([math]::Max($alturaCol[0], $alturaCol[1])))
    $rolagem.Controls.Add($fim)
    $dlg.Controls.Add($rolagem)

    $btnCopiar = New-BotaoJanela -Texto "Copiar tudo" -X 676 -Y 594 -Largura 120 -Altura 34 -Destaque
    $btnCopiar.Add_Click({ [System.Windows.Forms.Clipboard]::SetText(($texto -replace "`r?`n", "`r`n")); Add-Log "Informações do PC copiadas." -Type "Success" })
    $btnFechar = New-BotaoJanela -Texto "Fechar" -X 804 -Y 594 -Largura 100 -Altura 34 -Fantasma
    $btnFechar.Add_Click({ $dlg.Close() })
    $dlg.Controls.AddRange(@($btnCopiar, $btnFechar))

    Add-Log "Informações do PC prontas." -Type "Success"
    if ($texto -match 'SMART: algum disco|COM DEFEITO|ATENÇÃO') { Add-Log "ATENÇÃO: algum disco está com problema de saúde!" -Type "Error" }
    [void]$dlg.ShowDialog((Get-JanelaDona))
    $fonte.Dispose(); $fonteChave.Dispose()
    $dlg.Dispose()
}

# #############################################################################
# # (NOVO V111) ACAO: Relatório de bateria (notebook)
# #############################################################################
function Start-RelatorioBateria {
    if (-not (Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue)) {
        Add-Log "Este PC não tem bateria (não é notebook)." -Type "Warning"; return
    }
    $arquivo = Join-Path ([Environment]::GetFolderPath('Desktop')) "Relatorio_Bateria_$env:COMPUTERNAME.html"
    Add-Log "Gerando relatório de bateria..." -Type "Info"
    & powercfg.exe /batteryreport /output "$arquivo" | Out-Null
    if (Test-Path $arquivo) {
        Add-Log "Relatório salvo na Área de Trabalho. Abrindo..." -Type "Success"
        Start-Process $arquivo
    } else { Add-Log "Não foi possível gerar o relatório de bateria." -Type "Error" }
}

# #############################################################################
# # (NOVO V111) ACAO: Testar rede
# #############################################################################
function Start-TestarRede {
    Start-TarefaFundo -Nome "Teste de rede" -Botao $buttonTestarRede -Script {
        $cfg = Get-CimInstance Win32_NetworkAdapterConfiguration -Filter "IPEnabled=true" | Where-Object { $_.DefaultIPGateway } | Select-Object -First 1
        if (-not $cfg) { "ERRO|Nenhuma placa de rede com gateway. Cabo/Wi-Fi conectado?"; return }
        $ip = $cfg.IPAddress | Where-Object { $_ -match '^\d+\.' } | Select-Object -First 1
        $gw = $cfg.DefaultIPGateway | Select-Object -First 1
        "Placa: $($cfg.Description)"
        "IP $ip  |  Gateway $gw  |  DNS $(($cfg.DNSServerSearchOrder) -join ', ')"
        if ($ip -like '169.254.*') { "ERRO|IP 169.254.x.x: o PC não recebeu IP do roteador (DHCP)." }
        if (Test-Connection -ComputerName $gw -Count 2 -Quiet) { "OK|Roteador ($gw) responde." } else { "ERRO|Roteador ($gw) NÃO responde." }
        if (Test-Connection -ComputerName 8.8.8.8 -Count 2 -Quiet) { "OK|Internet (8.8.8.8) responde." } else { "ERRO|Sem resposta da internet (8.8.8.8)." }
        try { $null = [System.Net.Dns]::GetHostAddresses('www.google.com'); "OK|DNS funcionando (google.com resolvido)." } catch { "ERRO|DNS não resolve nomes. Tente 'Reparar Rede'." }
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            $sw = [Diagnostics.Stopwatch]::StartNew()
            $null = Invoke-WebRequest -Uri 'https://www.google.com' -UseBasicParsing -TimeoutSec 10
            "OK|Navegação HTTPS ok ($($sw.ElapsedMilliseconds) ms)."
        } catch { "ERRO|Não abriu site HTTPS: $($_.Exception.Message)" }
    }
}

# #############################################################################
# # (NOVO V111) ACAO: Reparar rede (DNS, Winsock, IP)
# #############################################################################
function Start-RepararRede {
    if (-not (Confirm-Acao "Vai limpar o DNS, renovar o IP e resetar Winsock e TCP/IP.`nA rede cai por alguns segundos e é recomendado reiniciar depois.`n`nContinuar?" "Reparar Rede")) { return }
    Start-TarefaFundo -Nome "Reparo de rede" -Botao $buttonRepararRede -Script {
        ipconfig /flushdns | Out-Null;          if ($LASTEXITCODE -eq 0) { "OK|Cache de DNS limpo." } else { "AVISO|Falha ao limpar DNS." }
        ipconfig /release | Out-Null;           "Liberando IP..."
        ipconfig /renew | Out-Null;             if ($LASTEXITCODE -eq 0) { "OK|IP renovado." } else { "AVISO|Não conseguiu renovar o IP (verifique o cabo/Wi-Fi)." }
        netsh winsock reset | Out-Null;         if ($LASTEXITCODE -eq 0) { "OK|Winsock resetado." } else { "AVISO|Falha ao resetar Winsock." }
        netsh int ip reset | Out-Null;          if ($LASTEXITCODE -eq 0) { "OK|TCP/IP resetado." } else { "AVISO|Falha ao resetar TCP/IP." }
        "AVISO|Reinicie o computador para concluir o reparo de rede."
    }
}

# #############################################################################
# # (NOVO V111) ACAO: Reparar Windows (DISM + SFC)
# #############################################################################
function Start-RepararWindows {
    if (-not (Confirm-Acao "Vai rodar DISM (RestoreHealth) e depois SFC /scannow.`nLeva de 15 a 40 minutos e precisa de internet para o DISM.`nVocê pode continuar usando a ferramenta enquanto isso.`n`nContinuar?" "Reparar Windows")) { return }
    Start-TarefaFundo -Nome "Reparo do Windows" -Botao $buttonRepararWindows -Script {
        $tmp = Join-Path $env:TEMP "ideia_reparo"; New-Item -ItemType Directory -Path $tmp -Force | Out-Null
        "Etapa 1/2: DISM RestoreHealth (pode parecer parado em 20% ou 60%, é normal)..."
        cmd /c "dism /Online /Cleanup-Image /RestoreHealth > `"$tmp\dism.txt`" 2>&1"
        $codDism = $LASTEXITCODE
        if ($codDism -eq 0) { "OK|DISM: imagem do Windows reparada/íntegra." } else { "ERRO|DISM terminou com erro (código $codDism). Veja C:\Windows\Logs\DISM\dism.log" }

        "Etapa 2/2: SFC /scannow (verificando arquivos do sistema)..."
        cmd /c "sfc /scannow > `"$tmp\sfc.txt`" 2>&1"
        $linhas = @(Get-Content "$tmp\sfc.txt" -Encoding Unicode -ErrorAction SilentlyContinue | ForEach-Object { ($_ -replace "`0", '').Trim() } | Where-Object { $_ -and $_ -notmatch '\d+\s*%' })
        $resumo = ($linhas | Select-Object -Last 3) -join ' '
        if ($resumo -match 'n.o encontrou|did not find') { "OK|SFC: nenhum problema encontrado." }
        elseif ($resumo -match 'reparou|successfully repaired') { "OK|SFC: arquivos corrompidos foram reparados. Reinicie o PC." }
        elseif ($resumo -match 'n.o p.de|unable to fix') { "ERRO|SFC achou arquivos que não conseguiu reparar. Veja C:\Windows\Logs\CBS\CBS.log" }
        elseif ($resumo) { "SFC: $resumo" }
        else { "AVISO|SFC terminou (código $LASTEXITCODE)." }
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# #############################################################################
# # (NOVO V111) ACAO: Limpar arquivos temporários
# #############################################################################
function Start-LimparTemporarios {
    if (-not (Confirm-Acao "Vai apagar os arquivos temporários do usuário e do Windows`n(%TEMP%, C:\Windows\Temp e cache de miniaturas).`nArquivos em uso são pulados.`n`nContinuar?" "Limpar Temporários")) { return }
    Start-TarefaFundo -Nome "Limpeza de temporários" -Botao $buttonLimparTemp -Script {
        $pastas = @($env:TEMP, "$env:SystemRoot\Temp")
        function Tamanho($p) { (Get-ChildItem $p -Recurse -Force -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum }
        $total = 0
        foreach ($p in $pastas) {
            if (-not (Test-Path $p)) { continue }
            $antes = Tamanho $p
            # Não apaga a pasta da própria ferramenta (ela roda de dentro do %TEMP%)
            Get-ChildItem $p -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike 'IdeiaInformatica*' } |
                Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
            $liberado = [math]::Max(0, $antes - (Tamanho $p))
            $total += $liberado
            "Limpo: $p ({0:N0} MB)" -f ($liberado / 1MB)
        }
        $thumb = "$env:LOCALAPPDATA\Microsoft\Windows\Explorer"
        Get-ChildItem $thumb -Filter "thumbcache_*.db" -Force -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        "OK|Espaço liberado: {0:N0} MB" -f ($total / 1MB)
    }
}

# #############################################################################
# # (NOVO V111) ACAO: Resetar Windows Update
# #############################################################################
function Start-ResetWindowsUpdate {
    if (-not (Confirm-Acao "Vai parar os serviços do Windows Update, renomear as pastas`nSoftwareDistribution e catroot2 (cache) e iniciar os serviços de novo.`nUse quando o Windows Update trava ou dá erro.`n`nContinuar?" "Resetar Windows Update")) { return }
    Start-TarefaFundo -Nome "Reset do Windows Update" -Botao $buttonResetWU -Script {
        $servicos = @('wuauserv', 'bits', 'cryptsvc', 'msiserver')
        foreach ($s in $servicos) { Stop-Service -Name $s -Force -ErrorAction SilentlyContinue }
        "Serviços parados."
        foreach ($pasta in @("$env:SystemRoot\SoftwareDistribution", "$env:SystemRoot\System32\catroot2")) {
            $velha = "$pasta.old"
            if (Test-Path $velha) { Remove-Item $velha -Recurse -Force -ErrorAction SilentlyContinue }
            try { Rename-Item $pasta $velha -ErrorAction Stop; "OK|Renomeado: $pasta" } catch { "AVISO|Não deu para renomear $pasta ($($_.Exception.Message))" }
        }
        foreach ($s in $servicos) { Start-Service -Name $s -ErrorAction SilentlyContinue }
        "OK|Serviços iniciados de novo. Rode o Windows Update outra vez."
    }
}

# #############################################################################
# # V114: BLOQUEAR / DESBLOQUEAR ATUALIZAÇÕES DO WINDOWS (10 e 11)
# # 1) políticas (desliga a automática e aponta o Windows Update para um servidor inexistente)
# # 2) serviços desativados e parados  3) proteção: "Acesso negado" ao iniciar/alterar os serviços e as chaves deles
# # 4) tarefas agendadas do Windows Update desativadas. O Desbloquear volta tudo como estava antes (fica um backup).
# # Roda como SYSTEM (tarefa agendada temporária): o serviço de reparo (Medic) e as tarefas recusam até administrador.
# #############################################################################
$script:scriptBloqueioWU = @'
param([string]$Acao, [string]$Log)
function S([string]$t) { Add-Content -LiteralPath $Log -Value $t -Encoding UTF8 }
$base = 'HKLM:\SOFTWARE\IdeiaInformatica\BloqueioWU'
$servicos = @('wuauserv', 'UsoSvc', 'WaaSMedicSvc', 'dosvc', 'uhssvc')
$padrao = @{ wuauserv = @(3, 0); UsoSvc = @(2, 1); WaaSMedicSvc = @(3, 0); dosvc = @(2, 1); uhssvc = @(2, 1) }   # Start, DelayedAutostart
$pastasTarefas = @('\Microsoft\Windows\WindowsUpdate\', '\Microsoft\Windows\UpdateOrchestrator\', '\Microsoft\Windows\WaaSMedic\')
$pol = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'
$politicas = @(
    @{ C = $pol; N = 'WUServer'; V = 'http://127.0.0.1:1'; T = 'String' }
    @{ C = $pol; N = 'WUStatusServer'; V = 'http://127.0.0.1:1'; T = 'String' }
    @{ C = $pol; N = 'UpdateServiceUrlAlternate'; V = 'http://127.0.0.1:1'; T = 'String' }
    @{ C = $pol; N = 'DoNotConnectToWindowsUpdateInternetLocations'; V = 1; T = 'DWord' }
    @{ C = $pol; N = 'DisableWindowsUpdateAccess'; V = 1; T = 'DWord' }
    @{ C = "$pol\AU"; N = 'NoAutoUpdate'; V = 1; T = 'DWord' }
    @{ C = "$pol\AU"; N = 'UseWUServer'; V = 1; T = 'DWord' }
)
$todos = New-Object System.Security.Principal.SecurityIdentifier('S-1-1-0')
$negarSddl = '(D;;RPWPDTDC;;;WD)'   # Todos: negado iniciar, parar, pausar e alterar configuração
$direitosNegados = [System.Security.AccessControl.RegistryRights]'SetValue, CreateSubKey'
function Abrir-Chave($s, $direitos) {
    [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey("SYSTEM\CurrentControlSet\Services\$s", [Microsoft.Win32.RegistryKeyPermissionCheck]::ReadWriteSubTree, $direitos)
}
function Tirar-Protecao($s) {
    try {
        $k = Abrir-Chave $s ([System.Security.AccessControl.RegistryRights]'ChangePermissions, ReadPermissions')
        if ($k) {
            $acl = $k.GetAccessControl()
            foreach ($r in @($acl.GetAccessRules($true, $false, [System.Security.Principal.SecurityIdentifier]))) {
                if ($r.AccessControlType -eq 'Deny' -and $r.IdentityReference -eq $todos) { [void]$acl.RemoveAccessRuleSpecific($r) }
            }
            $k.SetAccessControl($acl); $k.Close()
        }
    } catch { S "AVISO|$s`: não deu para tirar a proteção do registro ($($_.Exception.Message))" }
    $sd = "$(sc.exe sdshow $s)".Trim()
    if ($sd.Contains($negarSddl)) { [void](sc.exe sdset $s $sd.Replace($negarSddl, '')) }
}
$existe = { param($s) Test-Path "HKLM:\SYSTEM\CurrentControlSet\Services\$s" }

if ($Acao -eq 'bloquear') {
    # 1) backup do estado original (só na primeira vez: bloquear de novo não pode gravar o bloqueado como original)
    if (-not (Test-Path $base) -or (Get-ItemProperty $base -ErrorAction SilentlyContinue).Bloqueado -ne 1) {
        New-Item -Path $base -Force | Out-Null
        foreach ($s in $servicos) {
            if (-not (& $existe $s)) { continue }
            $p = Get-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$s"
            Set-ItemProperty $base -Name "$s.Start" -Value "$($p.Start)"
            Set-ItemProperty $base -Name "$s.Atrasado" -Value "$([int]$p.DelayedAutostart)"
            Set-ItemProperty $base -Name "$s.Sddl" -Value ("$(sc.exe sdshow $s)".Trim())
        }
        foreach ($p in $politicas) {
            $v = (Get-ItemProperty $p.C -Name $p.N -ErrorAction SilentlyContinue).($p.N)
            Set-ItemProperty $base -Name "pol.$($p.N)" -Value $(if ($v -ne $null) { "$v" } else { '<ausente>' })
        }
        $ativas = @()
        foreach ($pt in $pastasTarefas) { $ativas += @(Get-ScheduledTask -TaskPath $pt -ErrorAction SilentlyContinue | Where-Object { $_.State -ne 'Disabled' } | ForEach-Object { $_.TaskPath + $_.TaskName }) }
        Set-ItemProperty $base -Name 'TarefasAtivas' -Value ($ativas -join '|')
        S "Backup do estado original salvo."
    }
    # 2) políticas
    foreach ($p in $politicas) {
        if (-not (Test-Path $p.C)) { New-Item -Path $p.C -Force | Out-Null }
        New-ItemProperty -Path $p.C -Name $p.N -Value $p.V -PropertyType $p.T -Force | Out-Null
    }
    S "OK|Políticas aplicadas (automática desligada e servidor de atualização bloqueado)."
    # 3) serviços: tira proteção antiga (se houver), para e desativa
    foreach ($s in $servicos) {
        if (-not (& $existe $s)) { continue }
        Tirar-Protecao $s
        Stop-Service -Name $s -Force -ErrorAction SilentlyContinue
        try { Set-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$s" -Name Start -Value 4 -ErrorAction Stop; S "OK|Serviço $s desativado." }
        catch { S "ERRO|Serviço $s`: não deu para desativar ($($_.Exception.Message))" }
    }
    # 4) tarefas agendadas
    $nt = 0; $nf = 0
    foreach ($pt in $pastasTarefas) {
        foreach ($t in @(Get-ScheduledTask -TaskPath $pt -ErrorAction SilentlyContinue | Where-Object { $_.State -ne 'Disabled' })) {
            try { Disable-ScheduledTask -TaskPath $t.TaskPath -TaskName $t.TaskName -ErrorAction Stop | Out-Null; $nt++ } catch { $nf++ }
        }
    }
    S $(if ($nf) { "AVISO|Tarefas agendadas: $nt desativadas, $nf recusaram." } else { "OK|Tarefas agendadas: $nt desativadas." })
    # 5) proteção: "Acesso negado" para iniciar/alterar o serviço e para mexer na chave dele no regedit
    foreach ($s in $servicos) {
        if (-not (& $existe $s)) { continue }
        $sd = "$(sc.exe sdshow $s)".Trim()
        if ($sd -and -not $sd.Contains($negarSddl)) {
            $novo = [regex]::Replace($sd, '(D:(?:P|AI|AR)*)', "`$1$negarSddl", 1)
            [void](sc.exe sdset $s $novo)
        }
        try {
            $k = Abrir-Chave $s ([System.Security.AccessControl.RegistryRights]'ChangePermissions, ReadPermissions')
            $acl = $k.GetAccessControl()
            $regra = New-Object System.Security.AccessControl.RegistryAccessRule($todos, $direitosNegados, 'ContainerInherit', 'None', 'Deny')
            $acl.AddAccessRule($regra); $k.SetAccessControl($acl); $k.Close()
            S "OK|Serviço $s protegido (acesso negado para iniciar ou alterar)."
        } catch { S "AVISO|$s`: desativado, mas não deu para proteger o registro ($($_.Exception.Message))" }
    }
    Set-ItemProperty $base -Name 'Bloqueado' -Value 1 -Type DWord
    S "OK|ATUALIZAÇÕES BLOQUEADAS. Reinicie o PC para garantir."
}
elseif ($Acao -eq 'desbloquear') {
    $bk = Get-ItemProperty $base -ErrorAction SilentlyContinue
    foreach ($s in $servicos) {
        if (-not (& $existe $s)) { continue }
        Tirar-Protecao $s
        $sddl = if ($bk) { $bk."$s.Sddl" } else { $null }
        if ($sddl -and -not $sddl.Contains($negarSddl)) { [void](sc.exe sdset $s $sddl) }
        $st = if ($bk -and $bk."$s.Start" -ne $null) { [int]$bk."$s.Start" } else { $padrao[$s][0] }
        $at = if ($bk -and $bk."$s.Atrasado" -ne $null) { [int]$bk."$s.Atrasado" } else { $padrao[$s][1] }
        try {
            Set-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$s" -Name Start -Value $st -ErrorAction Stop
            if ($st -eq 2) { Set-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$s" -Name DelayedAutostart -Value $at -Type DWord }
            S "OK|Serviço $s liberado."
        } catch { S "ERRO|Serviço $s`: não deu para liberar ($($_.Exception.Message))" }
    }
    foreach ($p in $politicas) {
        $orig = if ($bk) { $bk."pol.$($p.N)" } else { '<ausente>' }
        if ($orig -eq $null -or $orig -eq '<ausente>') { Remove-ItemProperty -Path $p.C -Name $p.N -ErrorAction SilentlyContinue }
        else { New-ItemProperty -Path $p.C -Name $p.N -Value $(if ($p.T -eq 'DWord') { [int]$orig } else { $orig }) -PropertyType $p.T -Force | Out-Null }
    }
    S "OK|Políticas removidas (voltaram como estavam)."
    $lista = if ($bk -and $bk.TarefasAtivas) { @($bk.TarefasAtivas -split '\|') } else { @() }
    if (-not $lista.Count) { foreach ($pt in $pastasTarefas) { $lista += @(Get-ScheduledTask -TaskPath $pt -ErrorAction SilentlyContinue | ForEach-Object { $_.TaskPath + $_.TaskName }) } }
    $nt = 0
    foreach ($t in $lista) {
        $i = $t.LastIndexOf('\'); if ($i -lt 0) { continue }
        try { Enable-ScheduledTask -TaskPath $t.Substring(0, $i + 1) -TaskName $t.Substring($i + 1) -ErrorAction Stop | Out-Null; $nt++ } catch {}
    }
    S "OK|Tarefas agendadas: $nt reativadas."
    Start-Service -Name UsoSvc -ErrorAction SilentlyContinue
    Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
    S "OK|ATUALIZAÇÕES LIBERADAS. Reinicie o PC e rode o Windows Update."
}
S 'FIM'
'@

function Get-StatusBloqueioWU {
    # Leitura rápida (não precisa de SYSTEM): quantos serviços estão desativados/protegidos e se as políticas estão lá
    $linhas = @(); $desat = 0; $prot = 0; $total = 0
    foreach ($s in 'wuauserv', 'UsoSvc', 'WaaSMedicSvc', 'dosvc', 'uhssvc') {
        $chave = "HKLM:\SYSTEM\CurrentControlSet\Services\$s"
        if (-not (Test-Path $chave)) { continue }
        $total++
        $st = (Get-ItemProperty $chave -ErrorAction SilentlyContinue).Start
        $p = "$(sc.exe sdshow $s)".Contains('(D;;RPWPDTDC;;;WD)')
        if ($st -eq 4) { $desat++ }; if ($p) { $prot++ }
        $linhas += ("  {0,-13} {1}{2}" -f $s, $(switch ($st) { 2 { 'automático' } 3 { 'manual' } 4 { 'DESATIVADO' } default { "tipo $st" } }), $(if ($p) { ' + protegido' } else { '' }))
    }
    $pol = (Get-ItemProperty 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU' -ErrorAction SilentlyContinue).NoAutoUpdate -eq 1
    # o uhssvc já vem desativado em muitos PCs: conta só o wuauserv, a proteção e a política
    $wuDesat = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Services\wuauserv' -ErrorAction SilentlyContinue).Start -eq 4
    $bloqueado = ($desat -eq $total -and $prot -eq $total -and $total -gt 0)
    $parcial = -not $bloqueado -and ($wuDesat -or $prot -gt 0 -or $pol)
    return @{ Bloqueado = $bloqueado; Texto = ($(if ($bloqueado) { 'Situação atual: BLOQUEADO' } elseif ($parcial) { 'Situação atual: bloqueio PARCIAL' } else { 'Situação atual: atualizações LIBERADAS' }) + "`n" + ($linhas -join "`n")) }
}

function Start-BloqueioAtualizacoes {
    param([ValidateSet('bloquear', 'desbloquear')][string]$Acao)
    $st = Get-StatusBloqueioWU
    if ($Acao -eq 'bloquear') {
        $txt = "$($st.Texto)`n`nVai BLOQUEAR as atualizações do Windows de vez:`n- desativa e protege os serviços (até o administrador recebe 'Acesso negado')`n- políticas e tarefas agendadas do Windows Update`n`nAtenção: o PC deixa de receber correções de segurança. Para voltar, use 'Desbloquear Atualizações'.`n`nContinuar?"
    } else {
        $txt = "$($st.Texto)`n`nVai LIBERAR as atualizações e devolver serviços, políticas e tarefas como estavam antes do bloqueio.`n`nContinuar?"
    }
    if (-not (Confirm-Acao $txt $(if ($Acao -eq 'bloquear') { 'Bloquear Atualizações' } else { 'Desbloquear Atualizações' }))) { return }
    $nome = if ($Acao -eq 'bloquear') { 'Bloqueio das atualizações' } else { 'Desbloqueio das atualizações' }
    Start-TarefaFundo -Nome $nome -Argumentos @($Acao, $script:scriptBloqueioWU) -Script {
        param($Acao, $Codigo)
        # pasta só de SYSTEM e Administradores (ninguém troca o script antes de ele rodar como SYSTEM)
        $dir = Join-Path $env:ProgramData 'IdeiaInformatica\wu'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        [void](icacls.exe $dir /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F')
        $arq = Join-Path $dir 'acao.ps1'; $log = Join-Path $dir 'acao.log'
        [IO.File]::WriteAllText($arq, $Codigo, (New-Object System.Text.UTF8Encoding($true)))
        if (Test-Path $log) { Remove-Item $log -Force }
        $nomeTarefa = 'IdeiaInformatica_BloqueioWU'
        try {
            $a = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$arq`" -Acao $Acao -Log `"$log`""
            $p = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
            $c = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
            Register-ScheduledTask -TaskName $nomeTarefa -Action $a -Principal $p -Settings $c -Force -ErrorAction Stop | Out-Null
            Start-ScheduledTask -TaskName $nomeTarefa -ErrorAction Stop
        } catch { "ERRO|Não deu para rodar como SYSTEM: $($_.Exception.Message)"; Remove-Item $dir -Recurse -Force -ErrorAction SilentlyContinue; return }
        $lidas = 0; $fim = $false
        for ($i = 0; $i -lt 300 -and -not $fim; $i++) {
            Start-Sleep -Milliseconds 500
            $linhas = @(Get-Content -LiteralPath $log -Encoding UTF8 -ErrorAction SilentlyContinue)
            for (; $lidas -lt $linhas.Count; $lidas++) { if ($linhas[$lidas] -eq 'FIM') { $fim = $true } else { $linhas[$lidas] } }
            if (-not $fim -and $i -gt 10 -and (Get-ScheduledTask -TaskName $nomeTarefa -ErrorAction SilentlyContinue).State -ne 'Running') {
                $linhas = @(Get-Content -LiteralPath $log -Encoding UTF8 -ErrorAction SilentlyContinue)
                for (; $lidas -lt $linhas.Count; $lidas++) { if ($linhas[$lidas] -ne 'FIM') { $linhas[$lidas] } }
                if (-not ($linhas -contains 'FIM')) { "ERRO|A tarefa parou antes de terminar. Rode de novo." }
                $fim = $true
            }
        }
        if (-not $fim) { "ERRO|Passou do tempo (2,5 min) esperando a tarefa terminar." }
        Unregister-ScheduledTask -TaskName $nomeTarefa -Confirm:$false -ErrorAction SilentlyContinue
        Remove-Item $dir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# #############################################################################
# # (NOVO V111) ACAO: Backup de drivers
# #############################################################################
function Start-BackupDrivers {
    param([string]$PastaBase) # Opcional: sem ela, pergunta onde salvar
    if (-not $PastaBase) {
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Escolha onde salvar o backup dos drivers (de preferência um pendrive ou outro disco):"
        $dlg.SelectedPath = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog((Get-JanelaDona)) -ne [System.Windows.Forms.DialogResult]::OK) { Add-Log "Backup de drivers cancelado." -Type "Info"; return }
        $PastaBase = $dlg.SelectedPath
    }
    $destino = Join-Path $PastaBase ("Drivers_{0}_{1}" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy-MM-dd'))
    Start-TarefaFundo -Nome "Backup de drivers" -Botao $buttonBackupDrivers -Argumentos @($destino) -Script {
        param($destino)
        New-Item -ItemType Directory -Path $destino -Force | Out-Null
        "Exportando drivers para $destino ..."
        pnputil /export-driver * "$destino" | Out-Null
        if ($LASTEXITCODE -ne 0) {
            "AVISO|pnputil falhou, tentando pelo DISM..."
            try { Export-WindowsDriver -Online -Destination $destino -ErrorAction Stop | Out-Null } catch { "ERRO|Falha ao exportar: $($_.Exception.Message)"; return }
        }
        $qtd = @(Get-ChildItem $destino -Directory -ErrorAction SilentlyContinue).Count
        $mb = (Get-ChildItem $destino -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum / 1MB
        "OK|$qtd drivers exportados ({0:N0} MB) em $destino" -f $mb
        "Para reinstalar depois: Gerenciador de Dispositivos > Atualizar driver > Procurar nesta pasta (marque 'incluir subpastas')."
    }
}

# #############################################################################
# # (NOVO V111) ACAO: Desativar Controle Inteligente de Aplicativos (Win 11)
# # Segurança do Windows > Controle de aplicativos e do navegador >
# # Controle Inteligente de Aplicativos. Bloqueia Office e instaladores.
# #############################################################################
function Start-DesativarControleInteligente {
    $chave = 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy'
    $build = [int](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion').CurrentBuildNumber
    if ($build -lt 22621) {
        Add-Log "Controle Inteligente de Aplicativos só existe no Windows 11 22H2 ou mais novo. Este PC não tem, nada a fazer." -Type "Warning"
        return
    }
    $estado = (Get-ItemProperty $chave -Name VerifiedAndReputablePolicyState -ErrorAction SilentlyContinue).VerifiedAndReputablePolicyState
    $nomes = @{ 0 = 'Desativado'; 1 = 'Ativado'; 2 = 'Em avaliação' }
    if ($estado -eq $null) {
        Add-Log "Configuração do Controle Inteligente não encontrada neste Windows (normalmente significa que já está desativado)." -Type "Warning"
        return
    }
    if ($estado -eq 0) {
        Add-Log "Controle Inteligente de Aplicativos já está DESATIVADO." -Type "Success"
        return
    }
    Add-Log "Controle Inteligente de Aplicativos está: $($nomes[[int]$estado])." -Type "Info"

    $msg = "Vai DESATIVAR o Controle Inteligente de Aplicativos (Segurança do Windows).`n`n" +
           "Resolve bloqueios no Office e em instaladores (ex.: acesso remoto), mas o Windows deixa de bloquear programas desconhecidos.`n`n" +
           "ATENÇÃO: depois de desativado, o Windows pode não deixar ativar de novo sem reinstalar o sistema.`n`nContinuar?"
    if (-not (Confirm-Acao $msg "Controle Inteligente de Aplicativos")) { Add-Log "Cancelado." -Type "Info"; return }

    try {
        Set-ItemProperty -Path $chave -Name VerifiedAndReputablePolicyState -Value 0 -Type DWord -ErrorAction Stop
        $ciTool = Join-Path $env:SystemRoot 'System32\CiTool.exe'
        if (Test-Path $ciTool) {
            # Aplica a política sem esperar o reinício. Roda separado, sem janela, com a
            # entrada fechada (em alguns Windows o CiTool fica esperando uma tecla) e
            # com limite de 20 s, para a ferramenta nunca travar aqui.
            Add-Log "Aplicando a mudança (CiTool)..." -Type "Info"
            try {
                $psi = New-Object System.Diagnostics.ProcessStartInfo
                $psi.FileName = $ciTool
                $psi.Arguments = '--refresh'
                $psi.UseShellExecute = $false
                $psi.CreateNoWindow = $true
                $psi.RedirectStandardInput = $true
                $psi.RedirectStandardOutput = $true
                $psi.RedirectStandardError = $true
                $proc = [System.Diagnostics.Process]::Start($psi)
                $proc.StandardInput.Close()
                $null = $proc.StandardOutput.ReadToEndAsync()
                $null = $proc.StandardError.ReadToEndAsync()
                $limite = (Get-Date).AddSeconds(20)
                while (-not $proc.WaitForExit(200)) {
                    [System.Windows.Forms.Application]::DoEvents()
                    if ((Get-Date) -gt $limite) {
                        try { $proc.Kill() } catch {}
                        Add-Log "O CiTool não respondeu e foi encerrado. Sem problema: a mudança vale depois de reiniciar." -Type "Warning"
                        break
                    }
                }
            } catch {
                Add-Log "Não foi possível rodar o CiTool ($($_.Exception.Message)). A mudança vale depois de reiniciar." -Type "Warning"
            }
        }
        $novo = (Get-ItemProperty $chave -Name VerifiedAndReputablePolicyState -ErrorAction SilentlyContinue).VerifiedAndReputablePolicyState
        if ($novo -eq 0) {
            Add-Log "Controle Inteligente de Aplicativos DESATIVADO. Reinicie o PC antes de instalar o Office/programas." -Type "Success"
        } else {
            Add-Log "Não confirmou a mudança (valor atual: $novo). Desative manualmente em Segurança do Windows." -Type "Error"
        }
    } catch {
        Add-Log "Erro ao desativar: $($_.Exception.Message)" -Type "Error"
    }
}

# #############################################################################
# # V112: SUBMENUS E JANELAS AUXILIARES
# # As ferramentas novas ficam em janelas de submenu, para não apertar a tela
# # principal. O submenu abre por cima dos botões e deixa o log à direita.
# #############################################################################
$script:janelaAtiva = $null

function Get-JanelaDona {
    # Janela que deve ser "dona" das caixas de diálogo (o submenu aberto, se houver)
    if ($script:janelaAtiva -ne $null -and -not $script:janelaAtiva.IsDisposed -and $script:janelaAtiva.Visible) { return $script:janelaAtiva }
    return $form
}

# #############################################################################
# # V113: KIT VISUAL "NEON"
# #############################################################################
# Peças desenhadas por código (nada de imagem para baixar): janela sem a barra branca do Windows,
# botão neon, cartão com filete ciano/magenta, etiqueta de status com bolinha e barra de medida.
# Compila uma vez só, na primeira janela secundária que abrir.
$script:codigoNeon = @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace IdeiaInfo.Neon {
    public static class Paleta {
        public static Color Fundo, Painel, Painel2, Linha, Texto, Apagado, Ciano, Magenta, Violeta, Verde, Ambar, Vermelho;
        public static string FonteMono = "Consolas";
        public static Color Alfa(Color c, int a) { return Color.FromArgb(Math.Max(0, Math.Min(255, a)), c.R, c.G, c.B); }
        // Mistura duas cores (t = 0 -> a, t = 1 -> b). Usado onde o Windows não desenha transparência (texto).
        public static Color Misturar(Color a, Color b, double t) {
            return Color.FromArgb((int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));
        }
        public static GraphicsPath Arredondado(RectangleF r, float raio) {
            GraphicsPath p = new GraphicsPath();
            float d = Math.Min(raio * 2, Math.Min(r.Width, r.Height));
            if (d <= 0.5f) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
        // Filete neon horizontal: transparente -> ciano -> magenta -> transparente
        public static void Filete(Graphics g, float x1, float x2, float y, int opacidade) {
            if (x2 - x1 < 4) return;
            RectangleF r = new RectangleF(x1, y, x2 - x1, 1);
            using (LinearGradientBrush b = new LinearGradientBrush(new RectangleF(x1 - 1, y, x2 - x1 + 2, 1), Color.Black, Color.Black, 0f)) {
                ColorBlend cb = new ColorBlend(4);
                cb.Colors = new Color[] { Alfa(Ciano, 0), Alfa(Ciano, opacidade), Alfa(Magenta, opacidade), Alfa(Magenta, 0) };
                cb.Positions = new float[] { 0f, 0.3f, 0.7f, 1f };
                b.InterpolationColors = cb;
                g.FillRectangle(b, r);
            }
        }
        public static Color FundoDoPai(Control c) {
            Control p = c.Parent;
            while (p != null && p.BackColor.A < 255) p = p.Parent;
            return p != null ? p.BackColor : Fundo;
        }
    }

    // Janela sem a barra de título do Windows: topo próprio com a marca, o título e o X.
    // Os controles colocados pelo código antigo (posições fixas) descem sozinhos para baixo do topo.
    public class Janela : Form {
        public const int Topo = 42;
        Rectangle rFechar;
        bool sobreFechar, deslocado;
        public Janela() {
            FormBorderStyle = FormBorderStyle.None;
            DoubleBuffered = true;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            SetStyle(ControlStyles.ResizeRedraw, true);
        }
        protected override CreateParams CreateParams {
            get { CreateParams cp = base.CreateParams; cp.ClassStyle |= 0x20000; return cp; } // sombra
        }
        protected override void OnLoad(EventArgs e) {
            if (!deslocado) {
                deslocado = true;
                SuspendLayout();
                foreach (Control c in Controls) c.Top += Topo;
                ClientSize = new Size(ClientSize.Width, ClientSize.Height + Topo);
                ResumeLayout();
                if (StartPosition == FormStartPosition.CenterParent && Owner != null) CenterToParent();
                else if (StartPosition == FormStartPosition.CenterScreen || StartPosition == FormStartPosition.CenterParent) CenterToScreen();
                Estilizar(this);
            }
            base.OnLoad(e);
        }
        // Caixas de seleção, de texto e listas no escuro (senão ficam brancas, do jeito do Windows)
        static void Estilizar(Control pai) {
            foreach (Control c in pai.Controls) {
                if (c is ComboBox) {
                    ComboBox cb = (ComboBox)c;
                    cb.FlatStyle = FlatStyle.Flat; cb.BackColor = Paleta.Painel2; cb.ForeColor = Paleta.Texto;
                    cb.DrawMode = DrawMode.OwnerDrawFixed; cb.ItemHeight = Math.Max(cb.ItemHeight, 18);
                    cb.DrawItem += DesenharItem;
                    PintorCombo.Ligar(cb);
                }
                else if (c is TextBox) { TextBox t = (TextBox)c; t.BorderStyle = BorderStyle.FixedSingle; t.BackColor = Paleta.Painel2; t.ForeColor = Paleta.Texto; }
                else if (c is ListBox) { ListBox l = (ListBox)c; l.BorderStyle = BorderStyle.None; l.BackColor = Paleta.Painel2; l.ForeColor = Paleta.Texto; }
                if (c.HasChildren) Estilizar(c);
            }
        }
        static void DesenharItem(object s, DrawItemEventArgs e) {
            ComboBox cb = (ComboBox)s;
            if (e.Index < 0) return;
            bool edicao = (e.State & DrawItemState.ComboBoxEdit) != 0;
            bool sel = (e.State & DrawItemState.Selected) != 0 && !edicao;
            Color fundo = sel ? Paleta.Misturar(Paleta.Painel2, Paleta.Ciano, 0.22) : Paleta.Painel2;
            using (SolidBrush b = new SolidBrush(fundo)) e.Graphics.FillRectangle(b, e.Bounds);
            TextRenderer.DrawText(e.Graphics, cb.GetItemText(cb.Items[e.Index]), cb.Font,
                new Rectangle(e.Bounds.X + 4, e.Bounds.Y, e.Bounds.Width - 6, e.Bounds.Height),
                cb.Enabled ? Paleta.Texto : Paleta.Apagado, TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
        }

        protected override void OnPaint(PaintEventArgs e) {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int w = ClientSize.Width, h = ClientSize.Height;
            using (LinearGradientBrush b = new LinearGradientBrush(new Rectangle(0, 0, w, Topo), Paleta.Painel2, Paleta.Fundo, 90f)) g.FillRectangle(b, 0, 0, w, Topo);
            using (Pen p = new Pen(Paleta.Linha)) g.DrawLine(p, 0, Topo - 1, w, Topo - 1);
            Paleta.Filete(g, 0, w * 0.6f, Topo - 1, 150);
            // marca: losango + TECBOX (mono) + título
            PointF[] los = { new PointF(18, 14), new PointF(24, 20), new PointF(18, 26), new PointF(12, 20) };
            using (SolidBrush b = new SolidBrush(Paleta.Alfa(Paleta.Ciano, 70))) g.FillEllipse(b, 9, 11, 18, 18);
            using (SolidBrush b = new SolidBrush(Paleta.Ciano)) g.FillPolygon(b, los);
            using (Font fm = new Font(Paleta.FonteMono, 10f, FontStyle.Bold))
            using (Font ft = new Font("Segoe UI Semibold", 10f)) {
                Size sm = TextRenderer.MeasureText(g, "TECBOX", fm, Size.Empty, TextFormatFlags.NoPadding);
                TextRenderer.DrawText(g, "TECBOX", fm, new Point(32, 13), Paleta.Ciano, TextFormatFlags.NoPadding);
                int x = 32 + sm.Width + 8;
                using (SolidBrush b = new SolidBrush(Paleta.Magenta)) g.FillEllipse(b, x, 19, 4, 4);
                TextRenderer.DrawText(g, Text, ft, new Rectangle(x + 12, 0, w - x - 70, Topo - 1), Paleta.Texto,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
            }
            // fechar
            rFechar = new Rectangle(w - 46, 0, 46, Topo - 1);
            if (sobreFechar) using (SolidBrush b = new SolidBrush(Paleta.Vermelho)) g.FillRectangle(b, rFechar);
            using (Pen p = new Pen(sobreFechar ? Color.White : Paleta.Apagado, 1.6f)) {
                int cx = rFechar.X + rFechar.Width / 2, cy = Topo / 2;
                g.DrawLine(p, cx - 5, cy - 5, cx + 5, cy + 5); g.DrawLine(p, cx + 5, cy - 5, cx - 5, cy + 5);
            }
            // borda neon da janela
            using (Pen p = new Pen(Paleta.Alfa(Paleta.Ciano, 80))) g.DrawRectangle(p, 0, 0, w - 1, h - 1);
        }
        protected override void OnMouseMove(MouseEventArgs e) {
            bool s = rFechar.Contains(e.Location);
            if (s != sobreFechar) { sobreFechar = s; Invalidate(rFechar); }
            base.OnMouseMove(e);
        }
        protected override void OnMouseLeave(EventArgs e) {
            if (sobreFechar) { sobreFechar = false; Invalidate(rFechar); }
            base.OnMouseLeave(e);
        }
        protected override void OnMouseClick(MouseEventArgs e) {
            if (e.Button == MouseButtons.Left && rFechar.Contains(e.Location)) { Close(); return; }
            base.OnMouseClick(e);
        }
        protected override void WndProc(ref Message m) {
            base.WndProc(ref m);
            if (m.Msg == 0x84 && m.Result.ToInt64() == 1) { // WM_NCHITTEST: arrastar pelo topo
                long lp = m.LParam.ToInt64();
                Point p = PointToClient(new Point((short)(lp & 0xFFFF), (short)((lp >> 16) & 0xFFFF)));
                if (p.Y < Topo && !rFechar.Contains(p)) m.Result = (IntPtr)2; // HTCAPTION
            }
        }
    }

    // Pinta a borda e a setinha da caixa de seleção por cima do desenho do Windows
    public class PintorCombo : NativeWindow {
        static System.Collections.Generic.List<PintorCombo> vivos = new System.Collections.Generic.List<PintorCombo>();
        ComboBox cb;
        public static void Ligar(ComboBox c) {
            PintorCombo p = new PintorCombo(); p.cb = c; vivos.Add(p);
            if (c.IsHandleCreated) p.AssignHandle(c.Handle);
            c.HandleCreated += delegate { p.ReleaseHandle(); p.AssignHandle(c.Handle); };
            c.Disposed += delegate { p.ReleaseHandle(); vivos.Remove(p); };
            c.GotFocus += delegate { c.Invalidate(); };
            c.LostFocus += delegate { c.Invalidate(); };
        }
        protected override void WndProc(ref Message m) {
            base.WndProc(ref m);
            if (m.Msg == 0x0F && cb != null && !cb.IsDisposed) {
                using (Graphics g = cb.CreateGraphics()) {
                    int la = SystemInformation.VerticalScrollBarWidth;
                    Rectangle seta = new Rectangle(cb.Width - la - 1, 1, la, cb.Height - 2);
                    using (SolidBrush b = new SolidBrush(Paleta.Painel2)) g.FillRectangle(b, seta);
                    using (Pen p = new Pen(cb.Focused ? Paleta.Ciano : Paleta.Linha)) g.DrawRectangle(p, 0, 0, cb.Width - 1, cb.Height - 1);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    int cx = seta.X + seta.Width / 2, cy = cb.Height / 2;
                    using (Pen p = new Pen(cb.Enabled ? Paleta.Ciano : Paleta.Apagado, 1.6f))
                        g.DrawLines(p, new Point[] { new Point(cx - 4, cy - 2), new Point(cx, cy + 2), new Point(cx + 4, cy - 2) });
                }
            }
        }
    }

    public enum EstiloBotao { Contorno, Principal, Fantasma, Bloco }

    // Botão neon. No estilo Contorno a cor do destaque é a ForeColor (ciano normal, âmbar nos de risco).
    public class Botao : Button {
        EstiloBotao estilo = EstiloBotao.Contorno;
        bool sobre, apertado;
        public EstiloBotao Estilo { get { return estilo; } set { estilo = value; Invalidate(); } }
        public Botao() {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            ForeColor = Paleta.Ciano;
        }
        protected override void OnMouseEnter(EventArgs e) { sobre = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { sobre = false; apertado = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { apertado = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { apertado = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics;
            Color fundo = Paleta.FundoDoPai(this);
            g.Clear(fundo);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            bool ativo = Enabled;
            bool quente = sobre && ativo;
            int dy = (apertado && ativo) ? 1 : 0;
            RectangleF r = new RectangleF(0.5f, 0.5f + dy, Width - 1.5f, Height - 1.5f - dy);
            Color corTexto;
            using (GraphicsPath path = Paleta.Arredondado(r, 9)) {
                if (estilo == EstiloBotao.Principal) {
                    Color c1 = quente ? Color.FromArgb(0, 207, 238) : Color.FromArgb(0, 184, 212);
                    Color c2 = quente ? Color.FromArgb(138, 80, 255) : Paleta.Violeta;
                    if (!ativo) { c1 = Paleta.Misturar(fundo, c1, 0.35); c2 = Paleta.Misturar(fundo, c2, 0.35); }
                    using (LinearGradientBrush b = new LinearGradientBrush(new RectangleF(0, 0, Width, Height), c1, c2, 20f)) g.FillPath(b, path);
                    if (quente) using (Pen p = new Pen(Paleta.Alfa(Color.White, 90), 1f)) g.DrawPath(p, path);
                    corTexto = ativo ? Color.White : Paleta.Misturar(fundo, Color.White, 0.5);
                } else if (estilo == EstiloBotao.Bloco) {
                    // Botão da tela principal: bloco discreto; acende em ciano (ou na cor dele) ao passar o mouse
                    Color acc = ForeColor;
                    Color brilho = (acc.ToArgb() == Paleta.Texto.ToArgb()) ? Paleta.Ciano : acc;
                    if (!ativo) acc = Paleta.Misturar(fundo, acc, 0.4);
                    using (SolidBrush b = new SolidBrush(quente ? Paleta.Misturar(Paleta.Painel2, brilho, 0.14) : Paleta.Painel2)) g.FillPath(b, path);
                    using (Pen p = new Pen(quente ? Paleta.Alfa(brilho, 220) : Paleta.Linha, 1f)) g.DrawPath(p, path);
                    corTexto = quente ? Paleta.Misturar(brilho, Color.White, 0.35) : acc;
                } else if (estilo == EstiloBotao.Fantasma) {
                    if (quente) using (SolidBrush b = new SolidBrush(Paleta.Alfa(Paleta.Texto, 18))) g.FillPath(b, path);
                    corTexto = quente ? Paleta.Texto : Paleta.Apagado;
                    if (!ativo) corTexto = Paleta.Misturar(fundo, Paleta.Apagado, 0.5);
                } else {
                    Color acc = ForeColor;
                    if (!ativo) acc = Paleta.Misturar(fundo, acc, 0.4);
                    using (SolidBrush b = new SolidBrush(Paleta.Alfa(acc, quente ? 40 : 16))) g.FillPath(b, path);
                    using (Pen p = new Pen(Paleta.Alfa(acc, quente ? 230 : 120), 1f)) g.DrawPath(p, path);
                    corTexto = quente ? Paleta.Misturar(acc, Color.White, 0.25) : acc;
                }
            }
            Rectangle rt = new Rectangle(4, dy, Width - 8, Height);
            TextRenderer.DrawText(g, Text, Font, rt, corTexto,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis);
        }
    }

    // Cartão: painel arredondado com filete neon no topo e título pequeno em maiúsculas.
    public class Cartao : Panel {
        string titulo = "";
        public string Titulo { get { return titulo; } set { titulo = value ?? ""; Invalidate(); } }
        public Color CorTitulo = Color.Empty;
        public Cartao() {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Paleta.Painel;
        }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics;
            g.Clear(Paleta.FundoDoPai(this));
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath path = Paleta.Arredondado(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), 12)) {
                using (SolidBrush b = new SolidBrush(BackColor)) g.FillPath(b, path);
                using (Pen p = new Pen(Paleta.Linha)) g.DrawPath(p, path);
            }
            Paleta.Filete(g, 18, Width - 18, 0, 180);
            if (titulo.Length > 0)
                using (Font f = new Font(Paleta.FonteMono, 8f, FontStyle.Bold))
                    TextRenderer.DrawText(g, titulo.ToUpper(), f, new Point(14, 10), CorTitulo.IsEmpty ? Paleta.Apagado : CorTitulo, TextFormatFlags.NoPadding);
        }
    }

    // Ícone redondo das caixas de mensagem (!, ?, i, ×)
    public class IconeCaixa : Control {
        public Color Cor = Color.Gray; public string Simbolo = "i";
        public IconeCaixa() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.SupportsTransparentBackColor, true); BackColor = Color.Transparent; }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
            float w = Width - 1, h = Height - 1;
            using (SolidBrush b = new SolidBrush(Paleta.Alfa(Cor, 34))) g.FillEllipse(b, 0, 0, w, h);
            using (Pen p = new Pen(Paleta.Alfa(Cor, 200), 1.5f)) g.DrawEllipse(p, 1, 1, w - 2, h - 2);
            using (Font f = new Font("Segoe UI", Height * 0.42f, FontStyle.Bold, GraphicsUnit.Pixel))
                TextRenderer.DrawText(g, Simbolo, f, new Rectangle(0, 0, Width, Height), Cor, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    // Caixa de mensagem neon: substitui a MessageBox e a InputBox do Windows (que ficam sempre brancas)
    public static class Caixa {
        public static DialogResult Show(string texto) { return Show(texto, "", MessageBoxButtons.OK, MessageBoxIcon.None); }
        public static DialogResult Show(string texto, string titulo) { return Show(texto, titulo, MessageBoxButtons.OK, MessageBoxIcon.None); }
        public static DialogResult Show(string texto, string titulo, MessageBoxButtons botoes) { return Show(texto, titulo, botoes, MessageBoxIcon.None); }
        public static DialogResult Show(string texto, string titulo, MessageBoxButtons botoes, MessageBoxIcon icone) {
            Color cor; string simb;
            switch (icone) {
                case MessageBoxIcon.Error: cor = Paleta.Vermelho; simb = "×"; break;
                case MessageBoxIcon.Warning: cor = Paleta.Ambar; simb = "!"; break;
                case MessageBoxIcon.Question: cor = Paleta.Ciano; simb = "?"; break;
                case MessageBoxIcon.Information: cor = Paleta.Ciano; simb = "i"; break;
                default: cor = Color.Empty; simb = ""; break;
            }
            using (Janela j = Montar(titulo)) {
                int x = 22;
                if (!cor.IsEmpty) { IconeCaixa ic = new IconeCaixa(); ic.Cor = cor; ic.Simbolo = simb; ic.Bounds = new Rectangle(20, 20, 38, 38); j.Controls.Add(ic); x = 74; }
                Label l = Texto(texto ?? "", x, 470 - x - 22);
                j.Controls.Add(l);
                int alto = Math.Max(cor.IsEmpty ? 0 : 38, l.PreferredHeight + (cor.IsEmpty ? 0 : 8));
                int yb = 20 + alto + 22;
                string[] nomes; DialogResult[] res;
                switch (botoes) {
                    case MessageBoxButtons.YesNo: nomes = new[] { "Sim", "Não" }; res = new[] { DialogResult.Yes, DialogResult.No }; break;
                    case MessageBoxButtons.YesNoCancel: nomes = new[] { "Sim", "Não", "Cancelar" }; res = new[] { DialogResult.Yes, DialogResult.No, DialogResult.Cancel }; break;
                    case MessageBoxButtons.OKCancel: nomes = new[] { "OK", "Cancelar" }; res = new[] { DialogResult.OK, DialogResult.Cancel }; break;
                    case MessageBoxButtons.RetryCancel: nomes = new[] { "Tentar de novo", "Cancelar" }; res = new[] { DialogResult.Retry, DialogResult.Cancel }; break;
                    case MessageBoxButtons.AbortRetryIgnore: nomes = new[] { "Anular", "Tentar de novo", "Ignorar" }; res = new[] { DialogResult.Abort, DialogResult.Retry, DialogResult.Ignore }; break;
                    default: nomes = new[] { "OK" }; res = new[] { DialogResult.OK }; break;
                }
                Botoes(j, nomes, res, yb);
                j.ClientSize = new Size(470, yb + 34 + 18);
                DialogResult r = Abrir(j);
                if (r == DialogResult.Cancel && Array.IndexOf(res, DialogResult.Cancel) < 0)
                    r = Array.IndexOf(res, DialogResult.No) >= 0 ? DialogResult.No : res[res.Length - 1];
                return r;
            }
        }
        // Igual à InputBox: devolve "" se cancelar
        public static string Perguntar(string texto, string titulo, string padrao) {
            using (Janela j = Montar(titulo)) {
                Label l = Texto(texto ?? "", 22, 426);
                j.Controls.Add(l);
                int y = 20 + l.PreferredHeight + 12;
                TextBox t = new TextBox(); t.Text = padrao ?? ""; t.Font = new Font("Segoe UI", 10.5f); t.Bounds = new Rectangle(22, y, 426, 28);
                j.Controls.Add(t);
                int yb = y + 30 + 20;
                Botoes(j, new[] { "OK", "Cancelar" }, new[] { DialogResult.OK, DialogResult.Cancel }, yb);
                j.ClientSize = new Size(470, yb + 34 + 18);
                j.Shown += delegate { t.Focus(); t.SelectAll(); };
                return Abrir(j) == DialogResult.OK ? t.Text : "";
            }
        }
        public static string Perguntar(string texto, string titulo) { return Perguntar(texto, titulo, ""); }
        static Janela Montar(string titulo) {
            Janela j = new Janela();
            j.Text = string.IsNullOrEmpty(titulo) ? "Aviso" : titulo;
            j.BackColor = Paleta.Fundo; j.ForeColor = Paleta.Texto;
            j.Font = new Font("Segoe UI", 9.5f);
            j.StartPosition = FormStartPosition.CenterScreen;
            j.KeyPreview = true;
            return j;
        }
        static Label Texto(string texto, int x, int largura) {
            Label l = new Label(); l.Text = texto; l.AutoSize = true; l.MaximumSize = new Size(largura, 0);
            l.BackColor = Color.Transparent; l.ForeColor = Paleta.Texto; l.Font = new Font("Segoe UI", 10f);
            l.Location = new Point(x, 22);
            return l;
        }
        static void Botoes(Janela j, string[] nomes, DialogResult[] res, int y) {
            int larg = 112, gap = 8, xx = 470 - 22 - nomes.Length * larg - (nomes.Length - 1) * gap;
            for (int i = 0; i < nomes.Length; i++) {
                Botao b = new Botao(); b.Text = nomes[i]; b.DialogResult = res[i];
                b.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
                b.Estilo = i == 0 ? EstiloBotao.Principal : EstiloBotao.Contorno;
                b.Bounds = new Rectangle(xx + i * (larg + gap), y, larg, 34);
                j.Controls.Add(b);
                if (i == 0) j.AcceptButton = b;
                if (res[i] == DialogResult.Cancel || res[i] == DialogResult.No || nomes.Length == 1) j.CancelButton = b;
            }
        }
        static DialogResult Abrir(Janela j) {
            Form dono = Form.ActiveForm;
            if (dono == null || !dono.Visible) { j.TopMost = true; return j.ShowDialog(); }
            j.StartPosition = FormStartPosition.CenterParent;
            return j.ShowDialog(dono);
        }
    }

    // Cabeçalho da tela principal: fundo em degradê com brilho ciano/magenta e filete embaixo
    public class Cabecalho : Panel {
        public Cabecalho() {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Paleta.Painel;
        }
        void Brilho(Graphics g, float cx, float cy, float rx, float ry, Color cor, int alfa) {
            using (GraphicsPath p = new GraphicsPath()) {
                p.AddEllipse(cx - rx, cy - ry, rx * 2, ry * 2);
                using (PathGradientBrush b = new PathGradientBrush(p)) {
                    b.CenterColor = Paleta.Alfa(cor, alfa);
                    b.SurroundColors = new Color[] { Paleta.Alfa(cor, 0) };
                    g.FillPath(b, p);
                }
            }
        }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (LinearGradientBrush b = new LinearGradientBrush(ClientRectangle, Paleta.Painel, Paleta.Fundo, 0f)) g.FillRectangle(b, ClientRectangle);
            Brilho(g, 60, 10, 260, 90, Paleta.Ciano, 34);
            Brilho(g, Width - 120, Height, 300, 80, Paleta.Magenta, 26);
            Brilho(g, Width * 0.55f, 0, 220, 50, Paleta.Violeta, 18);
            // losango do logotipo
            float x = 24, y = 25, r = 7;
            PointF[] los = { new PointF(x, y - r), new PointF(x + r, y), new PointF(x, y + r), new PointF(x - r, y) };
            using (SolidBrush b = new SolidBrush(Paleta.Alfa(Paleta.Ciano, 60))) g.FillEllipse(b, x - r - 4, y - r - 4, (r + 4) * 2, (r + 4) * 2);
            using (SolidBrush b = new SolidBrush(Paleta.Ciano)) g.FillPolygon(b, los);
            using (Pen p = new Pen(Paleta.Linha)) g.DrawLine(p, 0, Height - 1, Width, Height - 1);
            Paleta.Filete(g, 0, Width, Height - 1, 255);
        }
    }

    // Etiqueta de status: pílula com bolinha brilhante (verde = bom, âmbar = atenção, vermelho = ruim).
    public class Etiqueta : Control {
        Color cor = Color.Gray;
        public Color Cor { get { return cor; } set { cor = value; Invalidate(); } }
        public Etiqueta() {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            cor = Paleta.Apagado;
        }
        protected override void OnTextChanged(EventArgs e) { Ajustar(); Invalidate(); base.OnTextChanged(e); }
        protected override void OnFontChanged(EventArgs e) { Ajustar(); base.OnFontChanged(e); }
        void Ajustar() {
            Size s = TextRenderer.MeasureText(Text ?? "", Font, Size.Empty, TextFormatFlags.NoPadding);
            Width = s.Width + Height + 22;
        }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics;
            g.Clear(Paleta.FundoDoPai(this));
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath path = Paleta.Arredondado(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), Height / 2f)) {
                using (SolidBrush b = new SolidBrush(Paleta.Alfa(cor, 30))) g.FillPath(b, path);
                using (Pen p = new Pen(Paleta.Alfa(cor, 120))) g.DrawPath(p, path);
            }
            float d = Height * 0.32f, cx = Height * 0.55f, cy = Height / 2f;
            using (SolidBrush b = new SolidBrush(Paleta.Alfa(cor, 70))) g.FillEllipse(b, cx - d, cy - d, d * 2, d * 2);
            using (SolidBrush b = new SolidBrush(cor)) g.FillEllipse(b, cx - d / 2, cy - d / 2, d, d);
            TextRenderer.DrawText(g, Text, Font, new Rectangle((int)(cx + d + 4), 0, Width, Height), cor,
                TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    // Barra de medida com degradê e, opcionalmente, uma marca (ex.: limite do SATA).
    public class Barra : Control {
        double valor, maximo = 100, marca = -1;
        Color cor = Color.Cyan, cor2 = Color.Empty;
        public double Valor { get { return valor; } set { valor = value; Invalidate(); } }
        public double Maximo { get { return maximo; } set { maximo = value; Invalidate(); } }
        public double Marca { get { return marca; } set { marca = value; Invalidate(); } }
        public Color Cor { get { return cor; } set { cor = value; Invalidate(); } }
        public Color Cor2 { get { return cor2; } set { cor2 = value; Invalidate(); } }
        public Barra() {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            cor = Paleta.Ciano;
        }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics;
            g.Clear(Paleta.FundoDoPai(this));
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float raio = Height / 2f;
            using (GraphicsPath trilho = Paleta.Arredondado(new RectangleF(0, 0, Width - 1, Height - 1), raio))
            using (SolidBrush b = new SolidBrush(Paleta.Alfa(Paleta.Linha, 255))) g.FillPath(b, trilho);
            if (maximo > 0 && valor > 0) {
                float w = (float)Math.Min(Width - 1, (Width - 1) * valor / maximo);
                if (w >= 2) {
                    Color c2 = cor2.IsEmpty ? Paleta.Misturar(cor, Color.White, 0.35) : cor2;
                    using (GraphicsPath cheio = Paleta.Arredondado(new RectangleF(0, 0, Math.Max(w, Height), Height - 1), raio))
                    using (LinearGradientBrush b = new LinearGradientBrush(new RectangleF(0, 0, Math.Max(w, Height) + 1, Height), cor, c2, 0f))
                        g.FillPath(b, cheio);
                }
            }
            if (marca > 0 && maximo > 0 && marca < maximo) {
                float x = (float)((Width - 1) * marca / maximo);
                using (Pen p = new Pen(Paleta.Texto, 2f)) g.DrawLine(p, x, -1, x, Height);
            }
        }
    }

    // Barra de rolagem fina no estilo neon para uma tabela (DataGridView), no lugar da barra branca do Windows.
    // Roda com a rodinha do mouse, arrastando o puxador ou clicando no trilho; some quando tudo cabe na tabela.
    public class Rolagem : Control {
        DataGridView grade;
        bool sobre, arrastando;
        int yAgarre, primeiroAgarre, ultimoPrimeiro = -1;
        public Rolagem() {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Width = 8; Cursor = Cursors.Hand;
        }
        public DataGridView Grade {
            get { return grade; }
            set {
                grade = value;
                grade.ScrollBars = ScrollBars.None;
                grade.MouseWheel += (s, e) => Rolar(-Math.Sign(e.Delta) * 3);
                grade.RowsAdded += (s, e) => Invalidate();
                grade.RowsRemoved += (s, e) => Invalidate();
                // teclado (setas) também rola a tabela: redesenha quando a primeira linha visível muda
                grade.Paint += (s, e) => { int p = Primeiro(); if (p != ultimoPrimeiro) { ultimoPrimeiro = p; Invalidate(); } };
            }
        }
        int Total() { return grade == null ? 0 : grade.Rows.Count; }
        int Visiveis() {
            if (grade == null) return 0;
            int alt = grade.RowTemplate.Height > 0 ? grade.RowTemplate.Height : 22;
            int area = grade.ClientSize.Height - (grade.ColumnHeadersVisible ? grade.ColumnHeadersHeight : 0);
            return Math.Max(1, area / alt);
        }
        int Primeiro() { try { return grade == null || grade.Rows.Count == 0 ? 0 : Math.Max(0, grade.FirstDisplayedScrollingRowIndex); } catch { return 0; } }
        int MaxPrimeiro() { return Math.Max(0, Total() - Visiveis()); }
        public void Rolar(int linhas) { IrPara(Primeiro() + linhas); }
        void IrPara(int p) {
            if (grade == null || Total() == 0) return;
            p = Math.Max(0, Math.Min(MaxPrimeiro(), p));
            try { grade.FirstDisplayedScrollingRowIndex = p; } catch { }
            Invalidate();
        }
        RectangleF Puxador() {
            int total = Total(), vis = Visiveis();
            if (total <= vis) return RectangleF.Empty;
            float h = Math.Max(24f, Height * (float)vis / total);
            float y = (Height - h) * Primeiro() / Math.Max(1, MaxPrimeiro());
            return new RectangleF(1, y, Width - 2, h);
        }
        protected override void OnPaint(PaintEventArgs e) {
            Graphics g = e.Graphics;
            g.Clear(Paleta.FundoDoPai(this));
            RectangleF p = Puxador();
            if (p.IsEmpty) return;   // tudo cabe: sem barra
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float meio = Width / 2f;
            using (GraphicsPath trilho = Paleta.Arredondado(new RectangleF(meio - 1.5f, 0, 3, Height - 1), 1.5f))
            using (SolidBrush b = new SolidBrush(Paleta.Linha)) g.FillPath(b, trilho);
            int a = (sobre || arrastando) ? 255 : 200;
            using (GraphicsPath cheio = Paleta.Arredondado(p, (Width - 2) / 2f))
            using (LinearGradientBrush b = new LinearGradientBrush(new RectangleF(p.X, p.Y - 1, p.Width, p.Height + 2), Paleta.Alfa(Paleta.Ciano, a), Paleta.Alfa(Paleta.Magenta, a), 90f))
                g.FillPath(b, cheio);
        }
        protected override void OnMouseEnter(EventArgs e) { sobre = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { sobre = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) {
            RectangleF p = Puxador();
            if (p.IsEmpty) return;
            if (e.Y >= p.Top && e.Y <= p.Bottom) { arrastando = true; yAgarre = e.Y; primeiroAgarre = Primeiro(); Capture = true; }
            else Rolar(e.Y < p.Top ? -Visiveis() : Visiveis());
            base.OnMouseDown(e);
        }
        protected override void OnMouseMove(MouseEventArgs e) {
            if (arrastando) {
                RectangleF p = Puxador();
                float curso = Height - p.Height;
                if (curso > 0) IrPara(primeiroAgarre + (int)Math.Round((e.Y - yAgarre) * MaxPrimeiro() / curso));
            }
            base.OnMouseMove(e);
        }
        protected override void OnMouseUp(MouseEventArgs e) { arrastando = false; Capture = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnMouseWheel(MouseEventArgs e) { Rolar(-Math.Sign(e.Delta) * 3); base.OnMouseWheel(e); }
    }
}
'@

function Initialize-Neon {
    # Compila o kit na primeira vez e acerta a paleta conforme o tema (escuro = igual ao Conecta)
    if (-not ('IdeiaInfo.Neon.Janela' -as [type])) {
        Add-Type -TypeDefinition $script:codigoNeon -ReferencedAssemblies System.Windows.Forms, System.Drawing -ErrorAction Stop
    }
    $P = [IdeiaInfo.Neon.Paleta]
    $rgb = { param($h) [System.Drawing.ColorTranslator]::FromHtml($h) }
    if ($script:currentTheme -eq 'light') {
        $P::Fundo = & $rgb '#eef1f8'; $P::Painel = & $rgb '#ffffff'; $P::Painel2 = & $rgb '#f7f9fd'; $P::Linha = & $rgb '#d3d9e8'
        $P::Texto = & $rgb '#18203a'; $P::Apagado = & $rgb '#5f6b8a'; $P::Ciano = & $rgb '#0089ad'; $P::Magenta = & $rgb '#c0189e'
        $P::Violeta = & $rgb '#6a2fe0'; $P::Verde = & $rgb '#0b9a5f'; $P::Ambar = & $rgb '#c26f00'; $P::Vermelho = & $rgb '#d02848'
    } else {
        $P::Fundo = & $rgb '#070912'; $P::Painel = & $rgb '#0d1120'; $P::Painel2 = & $rgb '#0b0f1d'; $P::Linha = & $rgb '#1e2848'
        $P::Texto = & $rgb '#dfe8f7'; $P::Apagado = & $rgb '#7f8fb0'; $P::Ciano = & $rgb '#00e5ff'; $P::Magenta = & $rgb '#ff2bd6'
        $P::Violeta = & $rgb '#7a3cff'; $P::Verde = & $rgb '#00ffa6'; $P::Ambar = & $rgb '#ffb020'; $P::Vermelho = & $rgb '#ff3b5c'
    }
    if (-not $script:fonteMonoNeon) {
        $script:fonteMonoNeon = if ([System.Drawing.FontFamily]::Families | Where-Object { $_.Name -eq 'Cascadia Mono' }) { 'Cascadia Mono' } else { 'Consolas' }
    }
    $P::FonteMono = $script:fonteMonoNeon
}

function Get-CoresTema {
    # V113: as janelas secundárias usam a paleta neon (a janela principal continua com o tema dela)
    Initialize-Neon
    $P = [IdeiaInfo.Neon.Paleta]
    $mistura = { param($a, $b, $t) [IdeiaInfo.Neon.Paleta]::Misturar($a, $b, $t) }
    return @{ Fundo = $P::Fundo; Texto = $P::Texto; Botao = $P::Painel; Borda = $P::Linha
              Hover = (& $mistura $P::Painel $P::Ciano 0.12); Down = (& $mistura $P::Painel $P::Ciano 0.22)
              Secao = $P::Ciano; Aviso = $P::Ambar; LogFundo = $P::Painel; LogTexto = $P::Texto
              Painel = $P::Painel; Painel2 = $P::Painel2; Linha = $P::Linha; Apagado = $P::Apagado
              Ciano = $P::Ciano; Magenta = $P::Magenta; Violeta = $P::Violeta; Verde = $P::Verde; Ambar = $P::Ambar; Vermelho = $P::Vermelho
              Mono = $P::FonteMono }
}

function New-JanelaAuxiliar {
    # V113: janela neon (topo próprio, sem a barra branca do Windows). Os controles descem sozinhos para baixo do topo.
    param([string]$Titulo, [int]$Largura, [int]$Altura)
    $c = Get-CoresTema
    $j = New-Object IdeiaInfo.Neon.Janela
    $j.Text = $Titulo
    $j.ClientSize = New-Object System.Drawing.Size($Largura, $Altura)
    $j.BackColor = $c.Fundo; $j.ForeColor = $c.Texto; $j.Font = $defaultFont
    return $j
}

function New-BotaoJanela {
    param([string]$Texto, [int]$X, [int]$Y, [int]$Largura = 120, [int]$Altura = 30, [switch]$Destaque, [switch]$Fantasma)
    $c = Get-CoresTema
    $b = New-Object IdeiaInfo.Neon.Botao
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($Largura, [math]::Max($Altura, 32))
    $b.Text = $Texto
    $b.Font = New-Object System.Drawing.Font($defaultFontFamily, 9, [System.Drawing.FontStyle]::Bold)
    $b.ForeColor = $c.Ciano
    if ($Destaque) { $b.Estilo = [IdeiaInfo.Neon.EstiloBotao]::Principal }
    elseif ($Fantasma) { $b.Estilo = [IdeiaInfo.Neon.EstiloBotao]::Fantasma }
    return $b
}

function Set-TituloEscuro {
    # Deixa escura a barra de título padrão do Windows (janelas que não usam a Janela neon)
    param([IntPtr]$Handle, [bool]$Escuro = $true)
    try {
        if (-not ('IdeiaInfo.Dwm' -as [type])) {
            Add-Type -Namespace IdeiaInfo -Name Dwm -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr h, int a, ref int v, int s);'
        }
        $um = [int]$Escuro
        if ([IdeiaInfo.Dwm]::DwmSetWindowAttribute($Handle, 20, [ref]$um, 4) -ne 0) { [void][IdeiaInfo.Dwm]::DwmSetWindowAttribute($Handle, 19, [ref]$um, 4) }
    } catch {}
}

function New-Cartao {
    param([int]$X, [int]$Y, [int]$Largura, [int]$Altura, [string]$Titulo = '')
    [void](Get-CoresTema)
    $k = New-Object IdeiaInfo.Neon.Cartao
    $k.Location = New-Object System.Drawing.Point($X, $Y); $k.Size = New-Object System.Drawing.Size($Largura, $Altura)
    $k.Titulo = $Titulo
    return $k
}

# #############################################################################
# # V114: SENHA PARA ABRIR A FERRAMENTA
# # O repositório é público: aqui fica só a "impressão" da senha (PBKDF2, 200 mil voltas), nunca a senha.
# # Com SAL e HASH vazios, a ferramenta abre sem pedir senha.
# #############################################################################
$script:senhaSal = 'fgf0KMU4hczKquR782mp1w=='
$script:senhaHash = '4E6PgI8udvM5YURlWWEr89A8gBa3GyLg4J8OwknDSaM='

function Test-SenhaAbertura {
    if (-not $script:senhaHash -or -not $script:senhaSal) { return $true }
    $c = Get-CoresTema
    $j = New-JanelaAuxiliar -Titulo 'Acesso restrito' -Largura 380 -Altura 176
    $j.StartPosition = 'CenterScreen'; $j.TopMost = $true; $j.ShowInTaskbar = $true
    $l = New-RotuloNeon -Texto 'Digite a senha para abrir as ferramentas' -X 22 -Y 18 -Largura 336 -Altura 22 -Tamanho 10
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point(22, 48); $t.Size = New-Object System.Drawing.Size(336, 28)
    $t.UseSystemPasswordChar = $true; $t.BorderStyle = 'FixedSingle'
    $t.BackColor = $c.Painel; $t.ForeColor = $c.Texto
    $t.Font = New-Object System.Drawing.Font($defaultFontFamily, 12)
    $aviso = New-RotuloNeon -Texto '' -X 22 -Y 84 -Largura 336 -Altura 20 -Tamanho 9 -Cor $c.Vermelho
    $btnSair = New-BotaoJanela -Texto 'Sair' -X 120 -Y 116 -Largura 110 -Altura 36 -Fantasma
    $btnEntrar = New-BotaoJanela -Texto 'Entrar' -X 238 -Y 116 -Largura 120 -Altura 36 -Destaque
    $j.Controls.AddRange(@($l, $t, $aviso, $btnSair, $btnEntrar))
    $estado = @{ Tentativas = 0; Liberado = $false }
    $btnEntrar.Add_Click({
        $sal = [Convert]::FromBase64String($script:senhaSal)
        $k = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($t.Text, $sal, 200000)
        $h = [Convert]::ToBase64String($k.GetBytes(32)); $k.Dispose()
        if ($h -eq $script:senhaHash) { $estado.Liberado = $true; $j.Close(); return }
        $estado.Tentativas++
        $t.Clear(); $t.Focus()
        if ($estado.Tentativas -ge 3) { $j.Close(); return }
        $aviso.Text = "Senha errada. Restam $(3 - $estado.Tentativas) tentativa(s)."
    })
    $btnSair.Add_Click({ $j.Close() })
    $j.AcceptButton = $btnEntrar
    $j.Add_Shown({ $j.Activate(); $t.Focus() })
    [void]$j.ShowDialog()
    $j.Dispose()
    return $estado.Liberado
}

function New-RotuloNeon {
    # Texto simples dentro de janelas/cartões. -Mono = fonte de código; -Apagado = cinza azulado.
    param([string]$Texto, [int]$X, [int]$Y, [int]$Largura = 0, [int]$Altura = 0, [float]$Tamanho = 9,
          [switch]$Negrito, [switch]$Mono, [switch]$Apagado, [System.Drawing.Color]$Cor = [System.Drawing.Color]::Empty)
    $c = Get-CoresTema
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Texto; $l.BackColor = [System.Drawing.Color]::Transparent
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    if ($Largura -gt 0) { $l.Size = New-Object System.Drawing.Size($Largura, $(if ($Altura -gt 0) { $Altura } else { [int]($Tamanho * 2.2) + 4 })) } else { $l.AutoSize = $true }
    $familia = if ($Mono) { $c.Mono } else { $defaultFontFamily }
    $l.Font = New-Object System.Drawing.Font($familia, $Tamanho, $(if ($Negrito) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }))
    $l.ForeColor = if (-not $Cor.IsEmpty) { $Cor } elseif ($Apagado) { $c.Apagado } else { $c.Texto }
    return $l
}

function Show-Submenu {
    param([string]$Titulo, [object[]]$Secoes, [int]$Colunas = 3)
    $c = Get-CoresTema
    $larg = 190; $alt = 36; $gap = 10; $margem = 20
    $areaW = $Colunas * $larg + ($Colunas - 1) * $gap

    $dlg = New-JanelaAuxiliar -Titulo $Titulo -Largura ($areaW + 2 * $margem) -Altura 100
    # V113: cada seção é um cartão neon com o título em cima e os botões dentro
    $pad = 14
    $larg = [math]::Floor(($areaW - 2 * $pad - ($Colunas - 1) * $gap) / $Colunas)
    $y = 14; $n = 0
    foreach ($sec in $Secoes) {
        $linhas = [math]::Ceiling($sec.Itens.Count / $Colunas)
        $altCartao = 34 + $linhas * ($alt + 8) + 6
        $cartao = New-Cartao -X $margem -Y $y -Largura $areaW -Altura $altCartao -Titulo $sec.Titulo
        $i = 0
        foreach ($item in $sec.Itens) {
            $col = $i % $Colunas; $row = [math]::Floor($i / $Colunas); $n++
            $b = New-BotaoJanela -Texto "$n. $($item.Texto)" -X ($pad + $col * ($larg + $gap)) -Y (32 + $row * ($alt + 8)) -Largura $larg -Altura $alt
            if ($item.Risco) { $b.ForeColor = $c.Aviso }
            $ToolTip.SetToolTip($b, $item.Dica)
            $b.Tag = $item.Acao
            $b.Add_Click({ param($s, $e) Play-ClickSound; & $s.Tag })
            $cartao.Controls.Add($b); $i++
        }
        $dlg.Controls.Add($cartao)
        $y += $altCartao + 12
    }
    $voltar = New-BotaoJanela -Texto "Voltar" -X ($margem + $areaW - 110) -Y $y -Largura 110
    $ToolTip.SetToolTip($voltar, "Fecha este menu (Esc).")
    $voltar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $dlg.Controls.Add($voltar)
    $dlg.CancelButton = $voltar
    $dlg.ClientSize = New-Object System.Drawing.Size(($areaW + 2 * $margem), ($y + 32 + 16))

    # Abre por cima da área de botões, deixando o log da direita à vista
    $dlg.StartPosition = "Manual"
    $dlg.Location = $form.PointToScreen((New-Object System.Drawing.Point(0, $header.Height)))

    $anterior = $script:janelaAtiva
    $script:janelaAtiva = $dlg
    Add-Log "Menu aberto: $Titulo"
    try { [void]$dlg.ShowDialog($form) } finally { $script:janelaAtiva = $anterior; $dlg.Dispose() }
}

function Get-AlturaTexto([string]$Texto, [int]$Largura, [System.Drawing.Font]$Fonte) {
    $flags = [System.Windows.Forms.TextFormatFlags]::WordBreak
    return [System.Windows.Forms.TextRenderer]::MeasureText($Texto, $Fonte, (New-Object System.Drawing.Size($Largura, 0)), $flags).Height + 4
}

# Caixa com várias opções em botões. Devolve o índice escolhido ou -1 (cancelou).
function Select-Opcao {
    param([string]$Titulo, [string]$Texto, [string[]]$Opcoes)
    $d = New-JanelaAuxiliar -Titulo $Titulo -Largura 470 -Altura 100
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 14)
    $lbl.Text = $Texto
    $lbl.Size = New-Object System.Drawing.Size(438, (Get-AlturaTexto $Texto 438 $defaultFont))
    $d.Controls.Add($lbl)
    $y = $lbl.Bottom + 14
    $d.Tag = -1
    for ($i = 0; $i -lt $Opcoes.Count; $i++) {
        $b = New-BotaoJanela -Texto $Opcoes[$i] -X 16 -Y $y -Largura 438 -Altura 34
        $b.Tag = $i
        $b.Add_Click({ param($s, $e) $f = $s.FindForm(); $f.Tag = $s.Tag; $f.Close() })
        $d.Controls.Add($b); $y += 42
    }
    $cancelar = New-BotaoJanela -Texto "Cancelar" -X 334 -Y ($y + 4) -Largura 120
    $cancelar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $d.Controls.Add($cancelar); $d.CancelButton = $cancelar
    $d.ClientSize = New-Object System.Drawing.Size(470, ($y + 48))
    [void]$d.ShowDialog((Get-JanelaDona))
    $r = [int]$d.Tag; $d.Dispose()
    return $r
}

# Lista com caixinhas. Itens: @{ Texto = '...'; Marcado = $true }.
# Devolve os índices marcados (pode ser vazio) ou $null se cancelou.
function Show-Checklist {
    param([string]$Titulo, [string]$Texto, [object[]]$Itens, [string]$TextoAplicar = "Aplicar")
    $c = Get-CoresTema
    $d = New-JanelaAuxiliar -Titulo $Titulo -Largura 540 -Altura 100
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 14)
    $lbl.Text = $Texto
    $lbl.Size = New-Object System.Drawing.Size(508, (Get-AlturaTexto $Texto 508 $defaultFont))
    $d.Controls.Add($lbl)

    $lista = New-Object System.Windows.Forms.CheckedListBox
    $lista.CheckOnClick = $true
    $lista.Location = New-Object System.Drawing.Point(16, ($lbl.Bottom + 10))
    $lista.Size = New-Object System.Drawing.Size(508, [math]::Min(380, 22 * $Itens.Count + 8))
    $lista.BackColor = $c.LogFundo; $lista.ForeColor = $c.LogTexto
    $lista.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $lista.Font = New-Object System.Drawing.Font($defaultFontFamily, 10)
    foreach ($it in $Itens) { [void]$lista.Items.Add($it.Texto, [bool]$it.Marcado) }
    $d.Controls.Add($lista)

    $y = $lista.Bottom + 12
    $todos = New-BotaoJanela -Texto "Marcar todos" -X 16 -Y $y -Largura 110
    $todos.Add_Click({ for ($k = 0; $k -lt $lista.Items.Count; $k++) { $lista.SetItemChecked($k, $true) } })
    $nenhum = New-BotaoJanela -Texto "Desmarcar" -X 132 -Y $y -Largura 100
    $nenhum.Add_Click({ for ($k = 0; $k -lt $lista.Items.Count; $k++) { $lista.SetItemChecked($k, $false) } })
    $aplicar = New-BotaoJanela -Texto $TextoAplicar -X 278 -Y $y -Largura 120 -Destaque
    $aplicar.Add_Click({ param($s, $e) $f = $s.FindForm(); $f.DialogResult = [System.Windows.Forms.DialogResult]::OK; $f.Close() })
    $cancelar = New-BotaoJanela -Texto "Cancelar" -X 404 -Y $y -Largura 120
    $cancelar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $d.Controls.AddRange(@($todos, $nenhum, $aplicar, $cancelar))
    $d.CancelButton = $cancelar
    $d.ClientSize = New-Object System.Drawing.Size(540, ($y + 44))

    $ok = $d.ShowDialog((Get-JanelaDona)) -eq [System.Windows.Forms.DialogResult]::OK
    $sel = @($lista.CheckedIndices | ForEach-Object { [int]$_ })
    $d.Dispose()
    if (-not $ok) { return $null }
    return , $sel
}

function Set-RegValor {
    param([string]$Caminho, [string]$Nome, $Valor, [string]$Tipo = 'DWord')
    if (-not (Test-Path $Caminho)) { New-Item -Path $Caminho -Force | Out-Null }
    New-ItemProperty -Path $Caminho -Name $Nome -Value $Valor -PropertyType $Tipo -Force -ErrorAction Stop | Out-Null
}

# #############################################################################
# # V112: SUBMENU "MAIS FERRAMENTAS" E SUBMENU DE DRIVERS
# #############################################################################
function Show-MaisFerramentas {
    Show-Submenu -Titulo "Mais Ferramentas" -Secoes @(
        @{ Titulo = "PÓS-FORMATAÇÃO"; Itens = @(
            @{ Texto = "Ajustes Pós-Formatação"; Dica = "Mostra extensões, tira anúncios/sugestões e widgets, menu clássico no Win 11 etc. Você marca o que quer."; Acao = { Start-PosFormatacao } },
            @{ Texto = "Remover Apps de Fábrica"; Dica = "Lista os apps inúteis instalados (Candy Crush, TikTok, Clipchamp...) para marcar e remover."; Acao = { Start-RemoverApps } },
            @{ Texto = "Acertar Data e Hora"; Dica = "Escolhe o fuso horário e sincroniza o relógio pela internet (resolve erro de certificado nos sites)."; Acao = { Start-AcertarDataHora } },
            @{ Texto = "Chave do Windows (BIOS)"; Dica = "Mostra a chave original do Windows gravada na placa (notebooks e PCs de marca). Só leitura."; Acao = { Show-ChaveWindows } },
            @{ Texto = "Histórico do Windows"; Dica = "Mostra se o Windows foi formatado do zero, atualizado por cima (ex.: 10 para 11) ou restaurado pelo 'Restaurar o PC', com a linha do tempo e a recomendação (ex.: atualizado por cima e lento = backup e formatação limpa). Só leitura."; Acao = { Show-HistoricoWindows } },
            @{ Texto = "Ponto de Restauração"; Dica = "Liga a Proteção do Sistema na unidade C: e cria um ponto de restauração agora."; Acao = { Start-PontoRestauracao } }
        ) },
        @{ Titulo = "WINDOWS UPDATE"; Itens = @(
            @{ Texto = "Bloquear Atualizações"; Dica = "Bloqueia de vez as atualizações do Windows 10/11: serviços desativados e protegidos (dá 'Acesso negado'), políticas e tarefas."; Acao = { Start-BloqueioAtualizacoes -Acao bloquear } },
            @{ Texto = "Desbloquear Atualizações"; Dica = "Desfaz o bloqueio: devolve serviços, permissões, políticas e tarefas como estavam antes."; Acao = { Start-BloqueioAtualizacoes -Acao desbloquear } }
        ) },
        @{ Titulo = "DISCO"; Itens = @(
            @{ Texto = "Teste de Disco (SMART)"; Dica = "Mostra o SMART detalhado e faz teste de leitura da superfície (rápido ou completo), estilo HD Scan."; Acao = { Show-TesteDisco } },
            @{ Texto = "Velocidade do Disco"; Dica = "Mede leitura e gravação como o CrystalDiskMark (sequencial e aleatório) e mostra a velocidade da conexão SATA."; Acao = { Show-VelocidadeDisco } },
            @{ Texto = "Verificar Disco (chkdsk)"; Dica = "Verifica a unidade C: agora ou agenda a correção (chkdsk /f ou /r) para o próximo reinício."; Acao = { Start-VerificarDisco } },
            @{ Texto = "Otimizar Disco"; Dica = "SSD: faz o TRIM. HD: desfragmenta. Em todas as unidades internas."; Acao = { Start-OtimizarDisco } }
        ) },
        @{ Titulo = "TESTES DE HARDWARE"; Itens = @(
            @{ Texto = "Teste de Tela"; Dica = "Tela cheia com cores sólidas para achar pixel morto, manchas e listras."; Acao = { Start-TesteTela } },
            @{ Texto = "Teste de Teclado"; Dica = "Teclado ABNT2 na tela: cada tecla apertada fica verde."; Acao = { Start-TesteTeclado } }
        ) },
        @{ Titulo = "REDES WI-FI"; Itens = @(
            @{ Texto = "Exportar Wi-Fi Salvas"; Dica = "Salva as redes Wi-Fi e senhas deste PC numa pasta (pendrive) para levar para a formatação nova."; Acao = { Start-ExportarWifi } },
            @{ Texto = "Importar Wi-Fi"; Dica = "Importa as redes Wi-Fi salvas com 'Exportar Wi-Fi Salvas'."; Acao = { Start-ImportarWifi } }
        ) }
    )
}

function Show-MenuDrivers {
    Show-Submenu -Titulo "Drivers" -Colunas 2 -Secoes @(
        @{ Titulo = "BACKUP E RESTAURAÇÃO DE DRIVERS"; Itens = @(
            @{ Texto = "Fazer Backup (exportar)"; Dica = "Exporta todos os drivers do PC para uma pasta (pendrive) antes de formatar."; Acao = { Start-BackupDrivers } },
            @{ Texto = "Restaurar do Backup"; Dica = "Instala os drivers de uma pasta de backup (lê as subpastas). Os que não servem para o PC são ignorados."; Acao = { Start-RestaurarDrivers } }
        ) }
    )
}

# #############################################################################
# # V112: Restaurar drivers de um backup
# #############################################################################
function Start-RestaurarDrivers {
    $fb = New-Object System.Windows.Forms.FolderBrowserDialog
    $fb.Description = "Escolha a pasta do backup de drivers (ex.: Drivers_NOMEDOPC_data). As subpastas também são lidas."
    $fb.ShowNewFolderButton = $false
    if ($fb.ShowDialog((Get-JanelaDona)) -ne [System.Windows.Forms.DialogResult]::OK) { Add-Log "Restauração de drivers cancelada." -Type "Info"; return }
    $pasta = $fb.SelectedPath
    $qtdInf = @(Get-ChildItem $pasta -Recurse -Filter *.inf -File -ErrorAction SilentlyContinue).Count
    if ($qtdInf -eq 0) { Add-Log "Nenhum driver (.inf) encontrado nessa pasta." -Type "Warning"; return }
    if (-not (Confirm-Acao "Encontrados $qtdInf drivers (.inf) em:`n$pasta`n`nO Windows instala os que servirem para este PC e ignora os outros.`nA tela pode piscar e a rede cair por um instante.`n`nContinuar?" "Restaurar Drivers")) { return }
    Start-TarefaFundo -Nome "Restauração de drivers" -Botao $buttonBackupDrivers -Argumentos @($pasta) -Script {
        param($pasta)
        "Instalando drivers (pode levar alguns minutos)..."
        $saida = @(pnputil /add-driver "$pasta\*.inf" /subdirs /install 2>&1)
        $cod = $LASTEXITCODE
        $resumo = @($saida | ForEach-Object { "$_".Trim() } | Where-Object { $_ -match ':\s*\d+\s*$' } | Select-Object -Last 3)
        foreach ($r in $resumo) { $r }
        if ($cod -eq 0) { "OK|Drivers restaurados." }
        elseif ($cod -eq 3010) { "OK|Drivers restaurados. REINICIE o PC para concluir." }
        elseif ($cod -eq 259) { "AVISO|Nenhum driver novo foi instalado (os do backup já estavam instalados ou não servem para este PC)." }
        else { "AVISO|pnputil terminou com código $cod. Alguns drivers podem não ter servido; confira o Gerenciador de Dispositivos." }
    }
}

# #############################################################################
# # V112: Ajustes pós-formatação (escolhidos numa lista)
# #############################################################################
function Start-PosFormatacao {
    $build = [int](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion').CurrentBuildNumber
    $win11 = $build -ge 22000
    $adv = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced'
    $cdm = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager'
    $busca = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Search'

    $ajustes = @(
        @{ Texto = 'Mostrar extensões dos arquivos (.pdf, .exe, .docx...)'; Marcado = $true; Acao = { Set-RegValor $adv 'HideFileExt' 0 } },
        @{ Texto = 'Mostrar arquivos e pastas ocultos'; Marcado = $false; Acao = { Set-RegValor $adv 'Hidden' 1 } },
        @{ Texto = 'Explorador de Arquivos abre em "Este Computador"'; Marcado = $true; Acao = { Set-RegValor $adv 'LaunchTo' 1 } },
        @{ Texto = 'Tirar anúncios, sugestões e apps que se instalam sozinhos'; Marcado = $true; Acao = {
            foreach ($n in 'SilentInstalledAppsEnabled', 'SystemPaneSuggestionsEnabled', 'SoftLandingEnabled', 'PreInstalledAppsEnabled', 'OemPreInstalledAppsEnabled',
                           'RotatingLockScreenOverlayEnabled', 'SubscribedContent-310093Enabled', 'SubscribedContent-338388Enabled', 'SubscribedContent-338389Enabled',
                           'SubscribedContent-338393Enabled', 'SubscribedContent-353694Enabled', 'SubscribedContent-353696Enabled') { Set-RegValor $cdm $n 0 }
            Set-RegValor 'HKCU:\Software\Microsoft\Windows\CurrentVersion\AdvertisingInfo' 'Enabled' 0
            Set-RegValor $adv 'ShowSyncProviderNotifications' 0
            Set-RegValor $adv 'Start_IrisRecommendations' 0
            Set-RegValor 'HKCU:\Software\Microsoft\Windows\CurrentVersion\UserProfileEngagement' 'ScoobeSystemSettingEnabled' 0
            Set-RegValor 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CloudContent' 'DisableWindowsConsumerFeatures' 1 } },
        @{ Texto = 'Desligar Notícias e Widgets da barra de tarefas'; Marcado = $true; Acao = {
            Set-RegValor 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Feeds' 'EnableFeeds' 0
            Set-RegValor 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh' 'AllowNewsAndInterests' 0 } },
        @{ Texto = 'Tirar Bing/internet da pesquisa do Iniciar'; Marcado = $true; Acao = {
            Set-RegValor $busca 'BingSearchEnabled' 0
            Set-RegValor 'HKCU:\Software\Policies\Microsoft\Windows\Explorer' 'DisableSearchBoxSuggestions' 1 } },
        @{ Texto = 'Pesquisa da barra de tarefas só como ícone (lupa)'; Marcado = $false; Acao = { Set-RegValor $busca 'SearchboxTaskbarMode' 1 } },
        @{ Texto = 'Esconder o botão "Visão de Tarefas"'; Marcado = $false; Acao = { Set-RegValor $adv 'ShowTaskViewButton' 0 } }
    )
    if ($win11) {
        $ajustes += @{ Texto = 'Windows 11: menu clássico no botão direito (sem "Mostrar mais opções")'; Marcado = $true; Acao = {
            $k = 'HKCU:\Software\Classes\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}\InprocServer32'
            if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
            Set-ItemProperty -Path $k -Name '(default)' -Value '' -ErrorAction Stop } }
        $ajustes += @{ Texto = 'Windows 11: botão Iniciar e ícones alinhados à esquerda'; Marcado = $true; Acao = { Set-RegValor $adv 'TaskbarAl' 0 } }
    }

    $sel = Show-Checklist -Titulo "Ajustes Pós-Formatação" -Itens $ajustes `
        -Texto "Marque o que aplicar neste PC. Vale para o usuário que está logado.`nNo final o Explorer (barra de tarefas) reinicia sozinho."
    if ($null -eq $sel) { Add-Log "Ajustes pós-formatação cancelados." -Type "Info"; return }
    if ($sel.Count -eq 0) { Add-Log "Nenhum ajuste marcado." -Type "Warning"; return }

    Add-Log "Aplicando $($sel.Count) ajustes pós-formatação..."
    foreach ($i in $sel) {
        $a = $ajustes[$i]
        try { & $a.Acao; Add-Log "OK: $($a.Texto)" -Type "Success" }
        catch { Add-Log "Falhou: $($a.Texto) ($($_.Exception.Message))" -Type "Error" }
    }
    Add-Log "Reiniciando o Explorer..."
    Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
    if (-not (Get-Process explorer -ErrorAction SilentlyContinue)) { Start-Process explorer }
    Add-Log "Ajustes aplicados. Widgets e anúncios podem precisar sair e entrar na conta (ou reiniciar)." -Type "Success"
}

# #############################################################################
# # V112: Remover apps de fábrica (só os que estiverem instalados)
# #############################################################################
function Start-RemoverApps {
    Add-Log "Procurando apps de fábrica instalados..."
    $dona = Get-JanelaDona
    $dona.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $nomes = @(Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        try { $nomes += @(Get-AppxProvisionedPackage -Online -ErrorAction Stop | ForEach-Object { $_.DisplayName }) } catch {}
        $nomes = @($nomes | Sort-Object -Unique)
    } finally { $dona.Cursor = [System.Windows.Forms.Cursors]::Default }

    # Nome amigável, vem marcado?, padrões dos pacotes
    $catalogo = @(
        @('Candy Crush e outros jogos King', $true, @('*CandyCrush*', 'king.com.*')),
        @('TikTok', $true, @('*TikTok*')),
        @('Instagram', $true, @('*Instagram*')),
        @('Facebook / Messenger', $true, @('*Facebook*')),
        @('Spotify (atalho de instalação)', $true, @('*Spotify*')),
        @('Disney+', $true, @('*Disney*')),
        @('Prime Video', $true, @('*AmazonVideo*', '*PrimeVideo*')),
        @('LinkedIn', $true, @('*LinkedIn*')),
        @('Twitter / X', $true, @('*Twitter*')),
        @('Clipchamp (editor de vídeo)', $true, @('Clipchamp.Clipchamp')),
        @('Notícias (Bing News)', $true, @('Microsoft.BingNews')),
        @('Bing Search', $true, @('Microsoft.BingSearch')),
        @('Dicas / Introdução', $true, @('Microsoft.Getstarted')),
        @('Obter Ajuda', $true, @('Microsoft.GetHelp')),
        @('Hub de Comentários', $true, @('Microsoft.WindowsFeedbackHub')),
        @('Paciência (Solitaire Collection)', $true, @('Microsoft.MicrosoftSolitaireCollection')),
        @('Microsoft 365 (Office Hub)', $true, @('Microsoft.MicrosoftOfficeHub')),
        @('Skype', $true, @('Microsoft.SkypeApp')),
        @('Teams pessoal (chat do Windows 11)', $true, @('MicrosoftTeams')),
        @('Pessoas', $true, @('Microsoft.People')),
        @('Mapas', $true, @('Microsoft.WindowsMaps')),
        @('Portal de Realidade Misturada', $true, @('Microsoft.MixedReality.Portal')),
        @('Visualizador 3D', $true, @('Microsoft.Microsoft3DViewer')),
        @('Paint 3D', $true, @('Microsoft.MSPaint')),
        @('Cortana', $true, @('Microsoft.549981C3F5F10')),
        @('Power Automate', $true, @('Microsoft.PowerAutomateDesktop')),
        @('Família Microsoft', $true, @('MicrosoftCorporationII.MicrosoftFamily')),
        @('Dev Home', $true, @('Microsoft.Windows.DevHome')),
        @('Xbox (app e barra de jogo)', $false, @('Microsoft.XboxApp', 'Microsoft.GamingApp', 'Microsoft.XboxGamingOverlay', 'Microsoft.XboxGameOverlay', 'Microsoft.XboxSpeechToTextOverlay')),
        @('Clima', $false, @('Microsoft.BingWeather')),
        @('Filmes e TV', $false, @('Microsoft.ZuneVideo')),
        @('To Do (tarefas)', $false, @('Microsoft.Todos')),
        @('Outlook novo', $false, @('Microsoft.OutlookForWindows')),
        @('Copilot', $false, @('Microsoft.Copilot'))
    )
    $itens = @()
    foreach ($c in $catalogo) {
        $achados = @($nomes | Where-Object { $n = $_; @($c[2] | Where-Object { $n -like $_ }).Count -gt 0 })
        if ($achados.Count -gt 0) { $itens += @{ Texto = $c[0]; Marcado = $c[1]; Pacotes = $achados } }
    }
    if ($itens.Count -eq 0) { Add-Log "Nenhum app de fábrica da lista está instalado. PC limpo!" -Type "Success"; return }

    $sel = Show-Checklist -Titulo "Remover Apps de Fábrica" -Itens $itens -TextoAplicar "Remover" `
        -Texto "Apps encontrados neste PC. Marque os que quer remover (para todos os usuários e para usuários novos).`nCalculadora, Fotos, Loja, Câmera e Bloco de Notas não aparecem aqui de propósito."
    if ($null -eq $sel) { Add-Log "Remoção de apps cancelada." -Type "Info"; return }
    if ($sel.Count -eq 0) { Add-Log "Nenhum app marcado." -Type "Warning"; return }
    $pacotes = @($sel | ForEach-Object { $itens[$_].Pacotes } | Sort-Object -Unique)

    Start-TarefaFundo -Nome "Remoção de apps" -Argumentos @(, $pacotes) -Script {
        param($pacotes)
        $removidos = 0
        foreach ($p in $pacotes) {
            $ok = $false
            foreach ($pk in @(Get-AppxPackage -AllUsers -Name $p -ErrorAction SilentlyContinue)) {
                try { Remove-AppxPackage -Package $pk.PackageFullName -AllUsers -ErrorAction Stop; $ok = $true }
                catch { try { Remove-AppxPackage -Package $pk.PackageFullName -ErrorAction Stop; $ok = $true } catch {} }
            }
            foreach ($pv in @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq $p })) {
                try { Remove-AppxProvisionedPackage -Online -PackageName $pv.PackageName -ErrorAction Stop | Out-Null; $ok = $true } catch {}
            }
            if ($ok) { $removidos++; "Removido: $p" } else { "AVISO|Não removeu: $p" }
        }
        "OK|$removidos de $($pacotes.Count) pacotes removidos."
    }
}

# #############################################################################
# # V112: Acertar data, hora e fuso horário
# #############################################################################
function Start-AcertarDataHora {
    $zonas = [ordered]@{
        'E. South America Standard Time'  = 'Brasília (SP, RJ, MG, ES, Sul, GO, DF) - UTC-3'
        'SA Eastern Standard Time'        = 'Fortaleza / Recife / Belém (NE, PA, AP) - UTC-3'
        'Bahia Standard Time'             = 'Salvador (BA) - UTC-3'
        'Tocantins Standard Time'         = 'Palmas (TO) - UTC-3'
        'Central Brazilian Standard Time' = 'Cuiabá / Campo Grande (MT, MS) - UTC-4'
        'SA Western Standard Time'        = 'Manaus / Porto Velho / Boa Vista - UTC-4'
        'SA Pacific Standard Time'        = 'Rio Branco (AC) - UTC-5'
        'UTC-02'                          = 'Fernando de Noronha - UTC-2'
    }
    $tzAtual = Get-TimeZone
    $ids = @($zonas.Keys)
    $textos = @($zonas.Values)
    if ($ids -notcontains $tzAtual.Id) { $ids = @($tzAtual.Id) + $ids; $textos = @("Manter o atual: $($tzAtual.DisplayName)") + $textos }

    $d = New-JanelaAuxiliar -Titulo "Acertar Data e Hora" -Largura 470 -Altura 190
    $info = New-Object System.Windows.Forms.Label
    $info.Location = New-Object System.Drawing.Point(16, 14); $info.Size = New-Object System.Drawing.Size(438, 40)
    $info.Text = "Relógio agora: $(Get-Date -Format 'dd/MM/yyyy HH:mm')`nFuso atual: $($tzAtual.DisplayName)"
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 64); $lbl.AutoSize = $true; $lbl.Text = "Fuso horário:"
    $cmb = New-Object System.Windows.Forms.ComboBox
    $cmb.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmb.Location = New-Object System.Drawing.Point(16, 84); $cmb.Size = New-Object System.Drawing.Size(438, 24)
    foreach ($t in $textos) { [void]$cmb.Items.Add($t) }
    $cmb.SelectedIndex = [math]::Max(0, [array]::IndexOf($ids, $tzAtual.Id))
    $ok = New-BotaoJanela -Texto "Acertar agora" -X 208 -Y 140 -Largura 120 -Destaque
    $ok.Add_Click({ param($s, $e) $f = $s.FindForm(); $f.DialogResult = [System.Windows.Forms.DialogResult]::OK; $f.Close() })
    $cancelar = New-BotaoJanela -Texto "Cancelar" -X 334 -Y 140 -Largura 120
    $cancelar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $d.Controls.AddRange(@($info, $lbl, $cmb, $ok, $cancelar)); $d.CancelButton = $cancelar
    $resposta = $d.ShowDialog((Get-JanelaDona))
    $idEscolhido = $ids[$cmb.SelectedIndex]; $textoEscolhido = $textos[$cmb.SelectedIndex]
    $d.Dispose()
    if ($resposta -ne [System.Windows.Forms.DialogResult]::OK) { Add-Log "Acerto de data e hora cancelado." -Type "Info"; return }

    if ($idEscolhido -ne $tzAtual.Id) {
        try { Set-TimeZone -Id $idEscolhido -ErrorAction Stop; [System.TimeZoneInfo]::ClearCachedData(); Add-Log "Fuso horário definido: $textoEscolhido" -Type "Success" }
        catch { Add-Log "Não consegui mudar o fuso horário: $($_.Exception.Message)" -Type "Error" }
    }

    Start-TarefaFundo -Nome "Acerto de data e hora" -Script {
        # Deixa o Windows acertando o relógio sozinho daqui para frente
        Set-Service -Name w32time -StartupType Automatic -ErrorAction SilentlyContinue
        Start-Service -Name w32time -ErrorAction SilentlyContinue
        w32tm /config /manualpeerlist:"a.st1.ntp.br,0x9 b.st1.ntp.br,0x9 time.windows.com,0x9" /syncfromflags:manual /update 2>&1 | Out-Null

        function Get-HoraNtp([string]$servidor) {
            $udp = New-Object System.Net.Sockets.UdpClient
            $udp.Client.ReceiveTimeout = 3000
            try {
                $udp.Connect($servidor, 123)
                $pacote = New-Object byte[] 48; $pacote[0] = 0x1B
                [void]$udp.Send($pacote, 48)
                $ep = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
                $r = $udp.Receive([ref]$ep)
                $seg = [long]$r[40] * 16777216 + [long]$r[41] * 65536 + [long]$r[42] * 256 + [long]$r[43]
                $fra = [long]$r[44] * 16777216 + [long]$r[45] * 65536 + [long]$r[46] * 256 + [long]$r[47]
                $ms = $seg * 1000.0 + ($fra * 1000.0) / 4294967296.0
                return (New-Object DateTime(1900, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)).AddMilliseconds($ms)
            } finally { $udp.Close() }
        }

        $utc = $null
        foreach ($s in 'a.st1.ntp.br', 'time.windows.com', 'pool.ntp.org') {
            try { $utc = Get-HoraNtp $s; "Hora obtida de $s"; break } catch {}
        }
        if (-not $utc) {
            # Porta 123 bloqueada: usa a hora do cabeçalho de um site (HTTP simples, sem certificado)
            try {
                $resp = Invoke-WebRequest -Uri 'http://www.google.com' -Method Head -UseBasicParsing -TimeoutSec 10
                $utc = [DateTime]::Parse($resp.Headers['Date'], [Globalization.CultureInfo]::InvariantCulture).ToUniversalTime()
                "Hora obtida pela internet (HTTP)"
            } catch {}
        }
        if (-not $utc) { "ERRO|Não consegui pegar a hora da internet. O PC está conectado?"; return }

        $dif = ($utc - [DateTime]::UtcNow).TotalSeconds
        if ([math]::Abs($dif) -gt 2) {
            $ts = [TimeSpan]::FromSeconds([math]::Abs($dif))
            $quanto = if ($ts.TotalDays -ge 1) { "{0:N0} dias" -f $ts.TotalDays } elseif ($ts.TotalHours -ge 1) { "{0:N1} horas" -f $ts.TotalHours } elseif ($ts.TotalMinutes -ge 1) { "{0:N0} minutos" -f $ts.TotalMinutes } else { "{0:N0} segundos" -f $ts.TotalSeconds }
            $sentido = if ($dif -gt 0) { "atrasado" } else { "adiantado" }
            try { Set-Date -Date $utc.ToLocalTime() -ErrorAction Stop | Out-Null; "OK|Relógio estava $sentido $quanto. Corrigido." }
            catch { "ERRO|Não consegui mudar a hora: $($_.Exception.Message)" }
        } else {
            "OK|Relógio já estava certo."
        }
        w32tm /resync /force 2>&1 | Out-Null
        "OK|Agora: $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss'). Horário automático ligado."
    }
}

# #############################################################################
# # V112: Mostrar a chave original do Windows gravada na BIOS (OEM)
# #############################################################################
function Show-ChaveWindows {
    $sls = Get-CimInstance SoftwareLicensingService -ErrorAction SilentlyContinue
    $chave = "$($sls.OA3xOriginalProductKey)".Trim()
    $desc = "$($sls.OA3xOriginalProductKeyDescription)".Trim()
    if (-not $chave) {
        Add-Log "Este PC não tem chave do Windows gravada na BIOS (comum em PC montado ou licença digital)." -Type "Warning"
        [IdeiaInfo.Neon.Caixa]::Show("Este PC não tem chave do Windows gravada na BIOS.`n`nIsso é normal em PC montado ou quando a licença é digital (vinculada à conta Microsoft ou ao hardware).", "Chave do Windows", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return
    }
    $nomesEdicao = @{ 'CoreSingleLanguage' = 'Home Single Language'; 'CoreCountrySpecific' = 'Home (China)'; 'Core' = 'Home'; 'Professional' = 'Pro'; 'ProfessionalWorkstation' = 'Pro for Workstations'; 'Education' = 'Education'; 'Enterprise' = 'Enterprise' }
    $edBios = ''
    foreach ($k in ($nomesEdicao.Keys | Sort-Object Length -Descending)) { if ($desc -match "\b$k\b") { $edBios = $k; break } }
    $reg = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $edAtual = "$($reg.EditionID)"
    $ativado = @(Get-CimInstance SoftwareLicensingProduct -Filter "PartialProductKey IS NOT NULL AND Name LIKE 'Windows%'" -ErrorAction SilentlyContinue | Where-Object { $_.LicenseStatus -eq 1 }).Count -gt 0

    $txtEdicao = if ($edBios) { $nomesEdicao[$edBios] } else { $desc }
    $txtAtual = if ($nomesEdicao.ContainsKey($edAtual)) { $nomesEdicao[$edAtual] } else { $edAtual }
    $obs = "Chave da BIOS: Windows $txtEdicao`nInstalado agora: Windows $txtAtual  -  $(if ($ativado) { 'ATIVADO' } else { 'NÃO ativado' })"
    if ($edBios -and $edAtual -and $edBios -ne $edAtual) { $obs += "`n`nATENÇÃO: a chave é de outra edição. Para usar essa chave, instale o Windows $txtEdicao." }

    $c = Get-CoresTema
    $d = New-JanelaAuxiliar -Titulo "Chave do Windows (BIOS)" -Largura 470 -Altura 200
    $txt = New-Object System.Windows.Forms.TextBox
    $txt.ReadOnly = $true; $txt.Text = $chave; $txt.TextAlign = "Center"
    $txt.Font = New-Object System.Drawing.Font("Consolas", 14, [System.Drawing.FontStyle]::Bold)
    $txt.Location = New-Object System.Drawing.Point(16, 16); $txt.Size = New-Object System.Drawing.Size(438, 30)
    $txt.BackColor = $c.LogFundo; $txt.ForeColor = $c.LogTexto
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 60); $lbl.Size = New-Object System.Drawing.Size(438, 80); $lbl.Text = $obs
    $copiar = New-BotaoJanela -Texto "Copiar chave" -X 208 -Y 154 -Largura 120 -Destaque
    $copiar.Add_Click({ [System.Windows.Forms.Clipboard]::SetText($txt.Text); Add-Log "Chave copiada para a área de transferência." -Type "Success" })
    $fechar = New-BotaoJanela -Texto "Fechar" -X 334 -Y 154 -Largura 120
    $fechar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $d.Controls.AddRange(@($txt, $lbl, $copiar, $fechar)); $d.CancelButton = $fechar
    Add-Log "Chave OEM encontrada na BIOS (Windows $txtEdicao)." -Type "Success"
    [void]$d.ShowDialog((Get-JanelaDona))
    $d.Dispose()
}

# #############################################################################
# # V115: Histórico do Windows (formatado, atualizado por cima ou restaurado?)
# # Só leitura: registro (Source OS), pastas Windows.old / $SysReset e perfis de usuário.
# #############################################################################
function Get-DadosInstalacao {
    $paraData = { param($s) if ($s) { [DateTimeOffset]::FromUnixTimeSeconds([long]$s).LocalDateTime } else { $null } }
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $dados = @{
        Atual = @{ Produto = "$($cv.ProductName)"; Build = [int]$cv.CurrentBuild; Ubr = $cv.UBR; Edicao = "$($cv.EditionID)"
                   Versao = $(if ($cv.DisplayVersion) { "$($cv.DisplayVersion)" } else { "$($cv.ReleaseId)" }); Instalado = (& $paraData $cv.InstallDate) }
        Anteriores = @(); WindowsOld = $null; SysReset = $null; Perfis = @()
    }
    # Cada atualização grande (inclusive 10 -> 11) deixa uma chave "Source OS (Updated on M/d/yyyy H:mm:ss)" com o Windows de antes
    foreach ($k in @(Get-ChildItem 'HKLM:\SYSTEM\Setup' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -like 'Source OS*' })) {
        $p = Get-ItemProperty $k.PSPath -ErrorAction SilentlyContinue
        if (-not $p -or -not $p.InstallDate) { continue }
        $quando = $null
        if ($k.PSChildName -match '\((?:Updated on )?([^)]+)\)') {
            $d = [datetime]::MinValue
            if ([datetime]::TryParseExact($Matches[1].Trim(), @('M/d/yyyy H:mm:ss', 'M/d/yyyy h:mm:ss tt'), [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$d)) { $quando = $d }
        }
        $dados.Anteriores += @{ Produto = "$($p.ProductName)"; Build = [int]$p.CurrentBuild; Edicao = "$($p.EditionID)"
                                Versao = $(if ($p.DisplayVersion) { "$($p.DisplayVersion)" } else { "$($p.ReleaseId)" })
                                Instalado = (& $paraData $p.InstallDate); Atualizado = $quando }
    }
    $old = Get-Item -LiteralPath "$env:SystemDrive\Windows.old" -Force -ErrorAction SilentlyContinue
    if ($old) { $dados.WindowsOld = $old.CreationTime }
    $rst = Get-Item -LiteralPath "$env:SystemDrive\`$SysReset" -Force -ErrorAction SilentlyContinue
    if ($rst) { $dados.SysReset = $rst.CreationTime }
    foreach ($u in @(Get-CimInstance Win32_UserProfile -Filter "Special=False" -ErrorAction SilentlyContinue)) {
        $pasta = Get-Item -LiteralPath $u.LocalPath -Force -ErrorAction SilentlyContinue
        if ($pasta) { $dados.Perfis += $pasta.CreationTime }
    }
    return $dados
}

function Get-HistoricoWindows {
    param($Dados)
    $mapa = @{ 10240 = '1507'; 10586 = '1511'; 14393 = '1607'; 15063 = '1703'; 16299 = '1709'; 17134 = '1803'; 17763 = '1809'; 18362 = '1903'; 18363 = '1909'
               19041 = '2004'; 19042 = '20H2'; 19043 = '21H1'; 19044 = '21H2'; 19045 = '22H2'; 22000 = '21H2'; 22621 = '22H2'; 22631 = '23H2'; 26100 = '24H2'; 26200 = '25H2' }
    $familia = { param($w) if ($w.Build -ge 22000) { 11 } else { 10 } }
    $nome = {
        param($w)
        $n = ("$($w.Produto)" -replace '^Microsoft\s+', '')
        if ($w.Build -ge 22000) { $n = $n -replace 'Windows 10', 'Windows 11' }
        if (-not $n) { $n = "Windows $(& $familia $w)" }
        $v = if ($w.Versao) { $w.Versao } elseif ($mapa.ContainsKey([int]$w.Build)) { $mapa[[int]$w.Build] } else { '' }
        if ($v) { "$n $v" } else { "$n (build $($w.Build))" }
    }
    $fmt = { param($d) if ($d) { $d.ToString('dd/MM/yyyy') } else { '?' } }
    $idade = {
        param($d)
        if (-not $d) { return '' }
        $dias = ((Get-Date) - $d).TotalDays
        if ($dias -ge 730) { "há {0:N0} anos" -f [math]::Floor($dias / 365) } elseif ($dias -ge 365) { 'há 1 ano' }
        elseif ($dias -ge 60) { "há {0:N0} meses" -f [math]::Floor($dias / 30) } elseif ($dias -ge 2) { "há {0:N0} dias" -f [math]::Floor($dias) } else { 'agora há pouco' }
    }

    $atual = $Dados.Atual
    # Tira repetidas (o Windows às vezes grava a mesma chave duas vezes)
    $vistos = @{}; $ant = @()
    foreach ($a in @($Dados.Anteriores | Where-Object { $_.Instalado } | Sort-Object { $_.Instalado })) {
        $id = "$($a.Instalado.ToString('s'))|$($a.Build)"
        if ($vistos.ContainsKey($id)) { continue }
        $vistos[$id] = 1; $ant += $a
    }

    $eventos = New-Object System.Collections.ArrayList
    $original = if ($ant.Count) { $ant[0] } else { $atual }
    [void]$eventos.Add(@{ Data = $original.Instalado; Tipo = 'instalado'; Texto = "Instalação do $(& $nome $original)" })
    $trocou = $null; $nAtualiz = 0
    $semVersao = { param($w) (& $nome $w) -replace '\s+(\d\d[H\d]\d|\(build \d+\))$', '' }
    $soVersao = { param($w) $t = (& $nome $w); if ($t -match '(\d\d[H\d]\d|build \d+)\)?$') { $Matches[1] } else { $t } }
    for ($i = 0; $i -lt $ant.Count; $i++) {
        $de = $ant[$i]; $para = if ($i + 1 -lt $ant.Count) { $ant[$i + 1] } else { $atual }
        $quando = if ($de.Atualizado) { $de.Atualizado } else { $para.Instalado }
        # A própria restauração ("Restaurar o PC") também deixa uma chave, com a mesma versão: não conta como atualização
        if ($de.Build -eq $para.Build -and $Dados.SysReset -and $quando -and [math]::Abs(($quando - $Dados.SysReset).TotalDays) -le 3) { continue }
        $nAtualiz++
        if ($de.Build -eq $para.Build) {
            [void]$eventos.Add(@{ Data = $quando; Tipo = 'atualizacao'; Texto = "Reinstalado por cima (mesma versão): $(& $nome $para)" })
        } elseif ((& $semVersao $de) -eq (& $semVersao $para)) {
            [void]$eventos.Add(@{ Data = $quando; Tipo = 'atualizacao'; Texto = "Atualização grande do $(& $semVersao $para): $(& $soVersao $de)  >  $(& $soVersao $para)" })
            continue
        } elseif ((& $familia $de) -ne (& $familia $para)) {
            $trocou = @{ Data = $quando; De = (& $nome $de); Para = (& $nome $para) }
            [void]$eventos.Add(@{ Data = $quando; Tipo = 'troca'; Texto = "ATUALIZADO por cima: $(& $nome $de)  >  $(& $nome $para)" })
        } else {
            [void]$eventos.Add(@{ Data = $quando; Tipo = 'atualizacao'; Texto = "Atualização grande: $(& $nome $de)  >  $(& $nome $para)" })
        }
    }
    $resetRecente = $Dados.SysReset -and $atual.Instalado -and [math]::Abs(($Dados.SysReset - $atual.Instalado).TotalDays) -le 3
    if ($Dados.SysReset) { [void]$eventos.Add(@{ Data = $Dados.SysReset; Tipo = 'restaurado'; Texto = "Restaurar o PC (o Windows se reinstalou sozinho)" }) }
    $eventos = @($eventos | Sort-Object { if ($_.Data) { $_.Data } else { [datetime]::MinValue } })

    $perfis = @($Dados.Perfis | Where-Object { $_ } | Sort-Object)
    $perfilAntigo = $atual.Instalado -and $perfis.Count -and $perfis[0] -lt $atual.Instalado.AddDays(-1)

    $r = @{ Eventos = $eventos; Atual = (& $nome $atual); Edicao = $atual.Edicao; Build = "$($atual.Build).$($atual.Ubr)"
            Instalado = (& $fmt $atual.Instalado); Original = (& $fmt $original.Instalado); IdadeOriginal = (& $idade $original.Instalado)
            Atualizacoes = $nAtualiz; Dica = '' }
    if ($resetRecente) {
        $r.Status = 'RESTAURADO'; $r.Cor = 'Magenta'
        $r.Titulo = "Restaurado pelo 'Restaurar o PC' em $(& $fmt $Dados.SysReset)"
        $r.Texto = "Não foi formatado com pendrive: o próprio Windows se reinstalou" + $(if ($perfilAntigo) { ", mantendo os arquivos e o perfil do usuário." } else { "." }) +
                   $(if ($original -ne $atual) { " O Windows original é de $($r.Original) ($($r.IdadeOriginal))." } else { '' })
        $r.Dica = "A restauração reaproveita a imagem do próprio Windows (com os drivers e programas do fabricante). Se continuar lento, o ideal é formatação limpa com pendrive."
    } elseif ($trocou) {
        $r.Status = 'ATUALIZADO'; $r.Cor = 'Ambar'
        $r.Titulo = "ATUALIZADO por cima em $(& $fmt $trocou.Data): NÃO foi formatado"
        $r.Texto = "Era $($trocou.De) e virou $($trocou.Para) pela atualização do próprio Windows. A instalação original é de $($r.Original) ($($r.IdadeOriginal))."
        $r.Dica = "Windows atualizado por cima carrega restos do sistema antigo (programas, drivers e lixo). Se está lento, o ideal é backup e formatação limpa."
    } elseif ($nAtualiz) {
        $r.Status = 'FORMATADO + ATUALIZADO'; $r.Cor = 'Ciano'
        $r.Titulo = "Formatado em $($r.Original) e depois atualizado $nAtualiz vez(es)"
        $r.Texto = "Instalação limpa do $(& $nome $original) ($($r.IdadeOriginal)). Depois recebeu atualização grande pelo Windows Update, sem trocar de Windows; a última em $(& $fmt $eventos[-1].Data)."
    } elseif ($perfilAntigo) {
        $r.Status = 'ATENÇÃO'; $r.Cor = 'Ambar'
        $r.Titulo = "Instalação de $($r.Instalado), mas com perfil de usuário mais antigo"
        $r.Texto = "Tem perfil de usuário de $(& $fmt $perfis[0]), antes da instalação: os dados vieram da instalação anterior. Provavelmente não foi formatação limpa."
    } else {
        $r.Status = 'FORMATADO'; $r.Cor = 'Verde'
        $r.Titulo = "Formatado (instalação limpa) em $($r.Instalado)"
        $r.Texto = "Nenhum rastro de Windows anterior: foi instalado do zero ($(& $idade $atual.Instalado)) e não recebeu atualização grande desde então."
    }
    $r.Rastros = @(
        "Atualizações grandes registradas (Source OS): $nAtualiz"
        $(if ($Dados.WindowsOld) { "Pasta Windows.old: existe, de $(& $fmt $Dados.WindowsOld) (sobra da última atualização ou restauração)" } else { "Pasta Windows.old: não existe (o Windows apaga uns 10 dias depois)" })
        $(if ($Dados.SysReset) { "Pasta `$SysReset: existe, de $(& $fmt $Dados.SysReset) (usaram o 'Restaurar o PC')" } else { "Pasta `$SysReset: não existe (não usaram o 'Restaurar o PC')" })
        $(if ($perfis.Count) { "Perfis de usuário: $($perfis.Count), o mais antigo de $(& $fmt $perfis[0])" + $(if ($perfilAntigo) { " (mais antigo que a instalação: veio do Windows anterior)" } else { '' }) } else { "Perfis de usuário: nenhum encontrado" })
    )
    return $r
}

function Show-HistoricoWindows {
    try { $h = Get-HistoricoWindows -Dados (Get-DadosInstalacao) }
    catch { Add-Log "Histórico do Windows: $($_.Exception.Message)" -Type "Error"; return }
    $c = Get-CoresTema
    $corDe = @{ 'Verde' = $c.Verde; 'Ciano' = $c.Ciano; 'Ambar' = $c.Ambar; 'Magenta' = $c.Magenta; 'Vermelho' = $c.Vermelho }
    $w = New-JanelaAuxiliar -Titulo "Histórico do Windows  ·  formatado ou atualizado?" -Largura 760 -Altura 648

    # Veredito
    $cab = New-Cartao -X 16 -Y 16 -Largura 728 -Altura 118
    $chip = New-Object IdeiaInfo.Neon.Etiqueta
    $chip.Height = 30; $chip.Font = New-Object System.Drawing.Font($defaultFontFamily, 10, [System.Drawing.FontStyle]::Bold)
    $chip.Location = New-Object System.Drawing.Point(16, 14); $chip.Text = $h.Status; $chip.Cor = $corDe[$h.Cor]
    $lblTit = New-RotuloNeon -Texto $h.Titulo -X 16 -Y 52 -Largura 696 -Altura 26 -Tamanho 12.5 -Negrito
    $lblTxt = New-RotuloNeon -Texto $h.Texto -X 16 -Y 80 -Largura 696 -Altura 34 -Tamanho 9 -Apagado
    $cab.Controls.AddRange(@($chip, $lblTit, $lblTxt))

    # Cartõezinhos
    $fonteValor = New-Object System.Drawing.Font($defaultFontFamily, 12.5, [System.Drawing.FontStyle]::Bold)
    $infos = @(
        @('Windows agora', ($h.Atual -replace '^Windows ', '' -replace 'Single Language', 'SL')),
        @('Instalação atual', $h.Instalado),
        @('Windows original de', $h.Original),
        @('Atualizações grandes', "$($h.Atualizacoes)")
    )
    $cartoes = @()
    for ($i = 0; $i -lt 4; $i++) {
        $k = New-Cartao -X (16 + $i * 185) -Y 146 -Largura 173 -Altura 66 -Titulo $infos[$i][0]
        $v = New-RotuloNeon -Texto $infos[$i][1] -X 12 -Y 28 -Largura 156 -Altura 28
        $v.Font = $fonteValor
        if ($i -eq 2 -and $h.Status -in "ATUALIZADO", "RESTAURADO") { $v.ForeColor = $c.Ambar }
        $k.Controls.Add($v); $cartoes += $k
    }

    # Linha do tempo (desenhada)
    $cartTempo = New-Cartao -X 16 -Y 224 -Largura 728 -Altura 252 -Titulo 'Linha do tempo'
    $ev = @($h.Eventos)
    if ($ev.Count -gt 7) { $ev = @($ev[0]) + @(@{ Data = $null; Tipo = 'mais'; Texto = "... mais $($ev.Count - 7) atualização(ões) no meio" }) + @($ev[-6..-1]) }
    $pnl = New-Object System.Windows.Forms.Panel
    $pnl.Location = New-Object System.Drawing.Point(10, 36); $pnl.Size = New-Object System.Drawing.Size(708, 208); $pnl.BackColor = $c.Painel
    $corTipo = @{ 'instalado' = $c.Verde; 'troca' = $c.Ambar; 'atualizacao' = $c.Ciano; 'restaurado' = $c.Magenta; 'mais' = $c.Apagado }
    $fData = New-Object System.Drawing.Font($c.Mono, 9)
    $fTexto = New-Object System.Drawing.Font($defaultFontFamily, 9.5)
    $fForte = New-Object System.Drawing.Font($defaultFontFamily, 9.5, [System.Drawing.FontStyle]::Bold)
    $pnl.Add_Paint({
        param($s, $e)
        $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'
        $passo = 29; $x = 104
        if ($ev.Count -gt 1) {
            $caneta = New-Object System.Drawing.Pen($c.Linha, 2)
            $g.DrawLine($caneta, $x, 14, $x, 14 + ($ev.Count - 1) * $passo); $caneta.Dispose()
        }
        for ($i = 0; $i -lt $ev.Count; $i++) {
            $y = 14 + $i * $passo; $cor = $corTipo[$ev[$i].Tipo]
            $data = if ($ev[$i].Data) { $ev[$i].Data.ToString('dd/MM/yyyy') } else { '' }
            [System.Windows.Forms.TextRenderer]::DrawText($g, $data, $fData, (New-Object System.Drawing.Rectangle(0, ($y - 9), 90, 18)), $c.Apagado, [System.Windows.Forms.TextFormatFlags]'Right, VerticalCenter')
            $pincel = New-Object System.Drawing.SolidBrush($cor)
            $g.FillEllipse($pincel, $x - 6, $y - 6, 12, 12); $pincel.Dispose()
            $ultimo = ($i -eq $ev.Count - 1)
            if ($ultimo) { $anel = New-Object System.Drawing.Pen($cor, 1.5); $g.DrawEllipse($anel, $x - 10, $y - 10, 20, 20); $anel.Dispose() }
            $fonte = if ($ev[$i].Tipo -in 'troca', 'restaurado' -or $ultimo) { $fForte } else { $fTexto }
            $corTxt = if ($ev[$i].Tipo -in 'troca', 'restaurado') { $cor } elseif ($ev[$i].Tipo -eq 'mais') { $c.Apagado } else { $c.Texto }
            [System.Windows.Forms.TextRenderer]::DrawText($g, $ev[$i].Texto, $fonte, (New-Object System.Drawing.Rectangle(($x + 20), ($y - 10), 580, 20)), $corTxt, [System.Windows.Forms.TextFormatFlags]'Left, VerticalCenter, EndEllipsis')
        }
    })
    $cartTempo.Controls.Add($pnl)

    # Rastros e dica
    $cartRastro = New-Cartao -X 16 -Y 488 -Largura 728 -Altura 108 -Titulo 'Rastros encontrados'
    $lblRastro = New-RotuloNeon -Texto ($h.Rastros -join "`n") -X 14 -Y 30 -Largura 700 -Altura 74 -Tamanho 8.5 -Apagado
    $cartRastro.Controls.Add($lblRastro)

    $btnCopiar = New-BotaoJanela -Texto "Copiar resultado" -X 16 -Y 606 -Largura 150 -Altura 34 -Destaque
    $lblDica = New-RotuloNeon -Texto $(if ($h.Dica) { "Recomendação: $($h.Dica)" } else { "" }) -X 176 -Y 606 -Largura 460 -Altura 36 -Tamanho 8.5 -Cor $c.Ambar
    $btnFechar = New-BotaoJanela -Texto "Fechar" -X 646 -Y 606 -Largura 98 -Altura 34
    $btnFechar.Add_Click({ $w.Close() })
    $btnCopiar.Add_Click({
        $t = "HISTÓRICO DO WINDOWS - $env:COMPUTERNAME - $(Get-Date -Format 'dd/MM/yyyy HH:mm')`r`n" +
             "$($h.Status): $($h.Titulo)`r`n$($h.Texto)`r`n`r`nWindows agora: $($h.Atual) (build $($h.Build))`r`n`r`nLINHA DO TEMPO`r`n" +
             (($h.Eventos | ForEach-Object { "  $(if ($_.Data) { $_.Data.ToString('dd/MM/yyyy') } else { '          ' })  $($_.Texto)" }) -join "`r`n") +
             "`r`n`r`nRASTROS`r`n" + (($h.Rastros | ForEach-Object { "  $_" }) -join "`r`n") + $(if ($h.Dica) { "`r`n`r`nRECOMENDAÇÃO: $($h.Dica)" } else { '' })
        [System.Windows.Forms.Clipboard]::SetText($t)
        Add-Log "Histórico do Windows copiado para a área de transferência." -Type "Success"
    })
    $w.Controls.AddRange(@($cab) + $cartoes + @($cartTempo, $cartRastro, $btnCopiar, $lblDica, $btnFechar)); $w.CancelButton = $btnFechar
    Add-Log "Histórico do Windows: $($h.Status) - $($h.Titulo)" -Type $(if ($h.Cor -eq 'Ambar' -or $h.Cor -eq 'Magenta') { 'Warning' } else { 'Success' })
    [void]$w.ShowDialog((Get-JanelaDona))
    $w.Dispose()
}

# #############################################################################
# # V112: Criar ponto de restauração
# #############################################################################
function Start-PontoRestauracao {
    Start-TarefaFundo -Nome "Ponto de restauração" -Script {
        try { Enable-ComputerRestore -Drive "$env:SystemDrive\" -ErrorAction Stop; "Proteção do Sistema ligada na unidade $env:SystemDrive" }
        catch { "AVISO|Não consegui ligar a Proteção do Sistema: $($_.Exception.Message)" }
        # Por padrão o Windows só deixa criar 1 ponto a cada 24 h
        $k = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SystemRestore'
        Set-ItemProperty -Path $k -Name SystemRestorePointCreationFrequency -Value 0 -Type DWord -ErrorAction SilentlyContinue
        $antes = @(Get-ComputerRestorePoint -ErrorAction SilentlyContinue).Count
        "Criando o ponto (pode levar 1 ou 2 minutos)..."
        try {
            Checkpoint-Computer -Description ("TecBox - " + (Get-Date -Format 'dd/MM/yyyy HH:mm')) -RestorePointType MODIFY_SETTINGS -ErrorAction Stop
        } catch { "ERRO|Falha ao criar: $($_.Exception.Message)"; return }
        $depois = @(Get-ComputerRestorePoint -ErrorAction SilentlyContinue).Count
        if ($depois -gt $antes) { "OK|Ponto de restauração criado ($depois no total)." }
        else { "AVISO|O Windows não confirmou o ponto novo. Confira em 'Criar um ponto de restauração'." }
    }
}

# #############################################################################
# # V112: Verificar disco (chkdsk) e otimizar (TRIM / desfragmentar)
# #############################################################################
function Start-VerificarDisco {
    $op = Select-Opcao -Titulo "Verificar Disco (C:)" -Texto "Como verificar o sistema de arquivos da unidade C:?`n(Para testar o disco físico, setores e SMART use o 'Teste de Disco'.)" -Opcoes @(
        "Verificar agora, sem reiniciar (só procura erros)",
        "Corrigir no próximo reinício (chkdsk /f) - poucos minutos",
        "Verificação completa no reinício (chkdsk /r) - HORAS no HD")
    switch ($op) {
        0 {
            Start-TarefaFundo -Nome "Verificação de disco" -Script {
                "Verificando a unidade C: (pode levar alguns minutos)..."
                chkdsk C: /scan 2>&1 | Out-Null
                switch ($LASTEXITCODE) {
                    0 { "OK|Nenhum problema encontrado na unidade C:." }
                    1 { "OK|Erros encontrados e corrigidos na unidade C:." }
                    2 { "OK|Verificação concluída." }
                    3 { "AVISO|Encontrou problemas que precisam de correção no reinício. Use 'Corrigir no próximo reinício'." }
                    default { "AVISO|chkdsk terminou com código $LASTEXITCODE." }
                }
            }
        }
        { $_ -in 1, 2 } {
            $agendado = $false
            if ($op -eq 1) {
                # Marca a unidade para o Windows rodar a correção (autochk = chkdsk /f) no próximo boot
                fsutil dirty set C: 2>&1 | Out-Null
                $agendado = ($LASTEXITCODE -eq 0)
            } else {
                $sim = if ([System.Globalization.CultureInfo]::InstalledUICulture.TwoLetterISOLanguageName -eq 'pt') { 'S' } else { 'Y' }
                cmd /c "echo $sim| chkdsk C: /r" 2>&1 | Out-Null
                $boot = ((Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name BootExecute -ErrorAction SilentlyContinue).BootExecute) -join ' '
                $agendado = $boot -match '\\\?\?\\C:'
            }
            if (-not $agendado) { Add-Log "Não consegui agendar a verificação. Rode no CMD como administrador: chkdsk C: $(if ($op -eq 1) { '/f' } else { '/r' })" -Type "Error"; return }
            Add-Log "Verificação agendada para o próximo reinício (chkdsk $(if ($op -eq 1) { '/f' } else { '/r' }))." -Type "Success"
            if (Confirm-Acao "Verificação agendada. Ela roda antes do Windows abrir.`nNão desligue o PC durante a verificação.`n`nReiniciar agora?" "Verificar Disco") {
                Add-Log "REINICIANDO O COMPUTADOR..." -Type "Warning"
                Restart-Computer -Force
            }
        }
        default { Add-Log "Verificação de disco cancelada." -Type "Info" }
    }
}

function Start-OtimizarDisco {
    if (-not (Confirm-Acao "Vai otimizar todas as unidades internas:`n- SSD: TRIM (rápido)`n- HD: desfragmentação (pode demorar)`n`nContinuar?" "Otimizar Disco")) { return }
    Start-TarefaFundo -Nome "Otimização de disco" -Script {
        foreach ($v in @(Get-Volume | Where-Object { $_.DriveType -eq 'Fixed' -and $_.DriveLetter -and $_.FileSystem -eq 'NTFS' })) {
            $l = "$($v.DriveLetter)"
            $tipo = ''
            try { $n = (Get-Partition -DriveLetter $l -ErrorAction Stop | Get-Disk -ErrorAction Stop).Number; $tipo = "$((Get-PhysicalDisk | Where-Object { $_.DeviceId -eq "$n" }).MediaType)" } catch {}
            try {
                if ($tipo -eq 'SSD') { Optimize-Volume -DriveLetter $l -ReTrim -ErrorAction Stop; "OK|Unidade ${l}: SSD, TRIM feito." }
                else { "Unidade ${l}: otimizando ($tipo)..."; Optimize-Volume -DriveLetter $l -ErrorAction Stop; "OK|Unidade ${l}: otimizada." }
            } catch { "AVISO|Unidade ${l}: $($_.Exception.Message)" }
        }
    }
}

# #############################################################################
# # V112: Exportar / importar redes Wi-Fi salvas
# #############################################################################
function Start-ExportarWifi {
    $fb = New-Object System.Windows.Forms.FolderBrowserDialog
    $fb.Description = "Onde salvar as redes Wi-Fi? (de preferência um pendrive)"
    $fb.SelectedPath = [Environment]::GetFolderPath('Desktop')
    if ($fb.ShowDialog((Get-JanelaDona)) -ne [System.Windows.Forms.DialogResult]::OK) { Add-Log "Exportação de Wi-Fi cancelada." -Type "Info"; return }
    $destino = Join-Path $fb.SelectedPath ("WiFi_{0}_{1}" -f $env:COMPUTERNAME, (Get-Date -Format 'yyyy-MM-dd'))
    New-Item -ItemType Directory -Path $destino -Force | Out-Null
    netsh wlan export profile key=clear folder="$destino" 2>&1 | Out-Null
    $qtd = @(Get-ChildItem $destino -Filter *.xml -ErrorAction SilentlyContinue).Count
    if ($qtd -eq 0) {
        Remove-Item $destino -Recurse -Force -ErrorAction SilentlyContinue
        Add-Log "Nenhuma rede Wi-Fi salva neste PC (ou o serviço de Wi-Fi está desligado)." -Type "Warning"; return
    }
    Add-Log "$qtd redes Wi-Fi exportadas para $destino" -Type "Success"
    Add-Log "ATENÇÃO: os arquivos têm as senhas do Wi-Fi visíveis. Apague a pasta depois de importar." -Type "Warning"
}

function Start-ImportarWifi {
    $fb = New-Object System.Windows.Forms.FolderBrowserDialog
    $fb.Description = "Escolha a pasta com as redes Wi-Fi exportadas (WiFi_NOMEDOPC_data):"
    $fb.ShowNewFolderButton = $false
    if ($fb.ShowDialog((Get-JanelaDona)) -ne [System.Windows.Forms.DialogResult]::OK) { Add-Log "Importação de Wi-Fi cancelada." -Type "Info"; return }
    $arquivos = @(Get-ChildItem $fb.SelectedPath -Filter *.xml -Recurse -ErrorAction SilentlyContinue)
    if ($arquivos.Count -eq 0) { Add-Log "Nenhum arquivo de rede Wi-Fi (.xml) nessa pasta." -Type "Warning"; return }
    $ok = 0
    foreach ($a in $arquivos) {
        netsh wlan add profile filename="$($a.FullName)" user=all 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) { $ok++ }
    }
    if ($ok -eq $arquivos.Count) { Add-Log "$ok redes Wi-Fi importadas." -Type "Success" }
    elseif ($ok -gt 0) { Add-Log "$ok de $($arquivos.Count) redes Wi-Fi importadas." -Type "Warning" }
    else { Add-Log "Nenhuma rede importada. Este PC tem placa Wi-Fi e o serviço 'Configuração Automática de WLAN' está ligado?" -Type "Error" }
}

# #############################################################################
# # V112: Teste de tela (cores sólidas em tela cheia)
# #############################################################################
function Start-TesteTela {
    $cores = @(
        @('Branco', [System.Drawing.Color]::White), @('Preto', [System.Drawing.Color]::Black),
        @('Vermelho', [System.Drawing.Color]::FromArgb(255, 255, 0, 0)), @('Verde', [System.Drawing.Color]::FromArgb(255, 0, 255, 0)),
        @('Azul', [System.Drawing.Color]::FromArgb(255, 0, 0, 255)), @('Cinza', [System.Drawing.Color]::FromArgb(255, 128, 128, 128))
    )
    $t = New-Object System.Windows.Forms.Form
    $t.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $t.StartPosition = "Manual"
    $t.Bounds = [System.Windows.Forms.Screen]::FromControl($form).Bounds
    $t.TopMost = $true; $t.ShowInTaskbar = $false; $t.KeyPreview = $true
    $t.BackColor = [System.Drawing.Color]::Black
    $estado = @{ I = -1; CursorOculto = $false }

    $info = New-Object System.Windows.Forms.Label
    $info.Dock = [System.Windows.Forms.DockStyle]::Fill
    $info.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $info.ForeColor = [System.Drawing.Color]::White
    $info.Font = New-Object System.Drawing.Font($defaultFontFamily, 16)
    $info.Text = "TESTE DE TELA`n`nClique ou aperte Espaço / seta para a direita para trocar a cor.`nBotão direito ou seta para a esquerda volta.  Esc sai.`n`nProcure pontos que não mudam de cor (pixel morto ou aceso), manchas e listras."
    $t.Controls.Add($info)

    $trocar = {
        param([int]$passo)
        $estado.I += $passo
        if ($estado.I -lt 0) { $estado.I = $cores.Count - 1 }
        if ($estado.I -ge $cores.Count) { $estado.I = 0 }
        $info.Visible = $false
        $t.BackColor = $cores[$estado.I][1]
        if (-not $estado.CursorOculto) { [System.Windows.Forms.Cursor]::Hide(); $estado.CursorOculto = $true }
    }
    $clique = { param($s, $e) if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right) { & $trocar -1 } else { & $trocar 1 } }
    $t.Add_MouseClick($clique); $info.Add_MouseClick($clique)
    $t.Add_KeyDown({
        param($s, $e)
        switch ($e.KeyCode) {
            'Escape' { $s.Close() }
            'Left' { & $trocar -1 }
            'Back' { & $trocar -1 }
            default { & $trocar 1 }
        }
    })
    $t.Add_FormClosed({ if ($estado.CursorOculto) { [System.Windows.Forms.Cursor]::Show() } })
    Add-Log "Teste de tela aberto (Esc para sair)."
    [void]$t.ShowDialog((Get-JanelaDona))
    $t.Dispose()
    Add-Log "Teste de tela encerrado."
}

# #############################################################################
# # V112: Teste de teclado (layout ABNT2)
# #############################################################################
function Start-TesteTeclado {
    if (-not ('IdeiaInfo.FiltroTeclas' -as [type])) {
        # Lê o código da tecla direto da mensagem do Windows para separar
        # Shift/Ctrl/Alt da esquerda e da direita e o Enter do teclado numérico.
        Add-Type -ReferencedAssemblies System.Windows.Forms -TypeDefinition @'
namespace IdeiaInfo {
    public class FiltroTeclas : System.Windows.Forms.IMessageFilter {
        public int Vk; public int Scan; public bool Estendida;
        public bool PreFilterMessage(ref System.Windows.Forms.Message m) {
            if (m.Msg == 0x100 || m.Msg == 0x101 || m.Msg == 0x104 || m.Msg == 0x105) {
                long lp = m.LParam.ToInt64();
                Vk = m.WParam.ToInt32(); Scan = (int)((lp >> 16) & 0xFF); Estendida = ((lp >> 24) & 1) == 1;
            }
            return false;
        }
    }
}
'@
    }
    if (-not ('IdeiaInfo.BloqueioWin' -as [type])) {
        # Gancho de teclado: enquanto a janela do teste estiver na frente, a tecla Windows
        # não chega ao sistema (não abre o Iniciar); só acende no teste. Fechou, volta ao normal.
        try {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace IdeiaInfo {
    public static class BloqueioWin {
        delegate IntPtr Proc(int n, IntPtr w, IntPtr l);
        static Proc proc = Callback;
        static IntPtr hook = IntPtr.Zero;
        public static IntPtr Janela = IntPtr.Zero;
        public static int Pendente = 0; // 1 = Win esq. apertada, 2 = solta, 4 = Win dir. apertada, 8 = solta
        [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int id, Proc p, IntPtr mod, uint tid);
        [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr h);
        [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr h, int n, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("kernel32.dll")] static extern IntPtr GetModuleHandle(string n);
        public static bool Ligar(IntPtr janela) {
            Janela = janela; Pendente = 0;
            if (hook == IntPtr.Zero) { hook = SetWindowsHookEx(13, proc, GetModuleHandle(null), 0); }
            return hook != IntPtr.Zero;
        }
        public static void Desligar() {
            if (hook != IntPtr.Zero) { UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
            Janela = IntPtr.Zero;
        }
        static IntPtr Callback(int n, IntPtr w, IntPtr l) {
            if (n >= 0 && Janela != IntPtr.Zero && GetForegroundWindow() == Janela) {
                int vk = Marshal.ReadInt32(l);
                if (vk == 0x5B || vk == 0x5C) {
                    int msg = w.ToInt32();
                    bool solta = (msg == 0x101 || msg == 0x105);
                    Pendente |= (vk == 0x5B ? 1 : 4) * (solta ? 2 : 1);
                    return (IntPtr)1;
                }
            }
            return CallNextHookEx(hook, n, w, l);
        }
    }
}
'@ -ErrorAction Stop
        } catch { Add-Log "Teste de teclado: não foi possível bloquear a tecla Windows ($($_.Exception.Message))." -Type "Warning" }
    }
    $filtro = New-Object IdeiaInfo.FiltroTeclas
    $temBloqueio = [bool]('IdeiaInfo.BloqueioWin' -as [type])

    $u = 38; $margem = 20; $topo = 92
    # V113: cores do kit neon (só a aparência; a leitura das teclas não mudou)
    $c = Get-CoresTema
    $corFundo = $c.Fundo
    $corTecla = [IdeiaInfo.Neon.Paleta]::Misturar($c.Painel, $c.Linha, 0.85)
    $corTestada = $c.Verde
    $corApertada = [System.Drawing.ColorTranslator]::FromHtml('#ffe600')
    $corOpcao = $c.Painel
    $corOpcaoAtiva = [IdeiaInfo.Neon.Paleta]::Misturar($c.Painel, $c.Ciano, 0.35)
    $corLetra = $c.Texto; $corLetraMarcada = $c.Fundo

    # Monta a lista de segmentos do layout escolhido.
    # Cada segmento: posição (em unidades de tecla) e as teclas: texto, id, largura, altura
    $segmentosDe = {
        param([string]$Layout, [bool]$ComNumerico)
        $s = @(
            @{ X = 0; Y = 0; T = @(@('Esc', '27'), @('', $null), @('F1', '112'), @('F2', '113'), @('F3', '114'), @('F4', '115'), @('', $null, 0.5), @('F5', '116'), @('F6', '117'), @('F7', '118'), @('F8', '119'), @('', $null, 0.5), @('F9', '120'), @('F10', '121'), @('F11', '122'), @('F12', '123')) },
            @{ X = 15.5; Y = 0; T = @(@('PrtSc', '44'), @('ScrLk', '145'), @('Pause', '19')) },
            @{ X = 15.5; Y = 1.25; T = @(@('Ins', '45'), @('Home', '36'), @('PgUp', '33')) },
            @{ X = 15.5; Y = 2.25; T = @(@('Del', '46'), @('End', '35'), @('PgDn', '34')) },
            @{ X = 16.5; Y = 4.25; T = @(, @([string][char]0x2191, '38')) },
            @{ X = 15.5; Y = 5.25; T = @(@([string][char]0x2190, '37'), @([string][char]0x2193, '40'), @([string][char]0x2192, '39')) }
        )
        if ($Layout -eq 'US') {
            $s += @(
                @{ X = 0; Y = 1.25; T = @(@('`', '192'), @('1', '49'), @('2', '50'), @('3', '51'), @('4', '52'), @('5', '53'), @('6', '54'), @('7', '55'), @('8', '56'), @('9', '57'), @('0', '48'), @('-', '189'), @('=', '187'), @('Backspace', '8', 2)) },
                @{ X = 0; Y = 2.25; T = @(@('Tab', '9', 1.5), @('Q', '81'), @('W', '87'), @('E', '69'), @('R', '82'), @('T', '84'), @('Y', '89'), @('U', '85'), @('I', '73'), @('O', '79'), @('P', '80'), @('[', '219'), @(']', '221'), @('\', '220', 1.5)) },
                @{ X = 0; Y = 3.25; T = @(@('Caps', '20', 1.75), @('A', '65'), @('S', '83'), @('D', '68'), @('F', '70'), @('G', '71'), @('H', '72'), @('J', '74'), @('K', '75'), @('L', '76'), @(';', '186'), @("'", '222'), @('Enter', '13', 2.25)) },
                @{ X = 0; Y = 4.25; T = @(@('Shift', '160', 2.25), @('Z', '90'), @('X', '88'), @('C', '67'), @('V', '86'), @('B', '66'), @('N', '78'), @('M', '77'), @(',', '188'), @('.', '190'), @('/', '191'), @('Shift', '161', 2.75)) },
                @{ X = 0; Y = 5.25; T = @(@('Ctrl', '162', 1.25), @('Win', '91', 1.25), @('Alt', '164', 1.25), @('Espaço', '32', 6.25), @('Alt', '165', 1.25), @('Win', '92', 1.25), @('Menu', '93', 1.25), @('Ctrl', '163', 1.25)) }
            )
        } else {
            $s += @(
                @{ X = 0; Y = 1.25; T = @(@("'", '192'), @('1', '49'), @('2', '50'), @('3', '51'), @('4', '52'), @('5', '53'), @('6', '54'), @('7', '55'), @('8', '56'), @('9', '57'), @('0', '48'), @('-', '189'), @('=', '187'), @('Backspace', '8', 2)) },
                @{ X = 0; Y = 2.25; T = @(@('Tab', '9', 1.5), @('Q', '81'), @('W', '87'), @('E', '69'), @('R', '82'), @('T', '84'), @('Y', '89'), @('U', '85'), @('I', '73'), @('O', '79'), @('P', '80'), @('´', '219'), @('[', '221'), @('Enter', '13', 1.5, 2)) },
                @{ X = 0; Y = 3.25; T = @(@('Caps', '20', 1.5), @('A', '65'), @('S', '83'), @('D', '68'), @('F', '70'), @('G', '71'), @('H', '72'), @('J', '74'), @('K', '75'), @('L', '76'), @('Ç', '186'), @('~', '222'), @(']', '220')) },
                @{ X = 0; Y = 4.25; T = @(@('Shift', '160', 1.25), @('\', '226'), @('Z', '90'), @('X', '88'), @('C', '67'), @('V', '86'), @('B', '66'), @('N', '78'), @('M', '77'), @(',', '188'), @('.', '190'), @(';', '191'), @('/', '193'), @('Shift', '161', 1.75)) },
                @{ X = 0; Y = 5.25; T = @(@('Ctrl', '162', 1.5), @('Win', '91', 1.25), @('Alt', '164', 1.25), @('Espaço', '32', 6.25), @('AltGr', '165', 1.25), @('Menu', '93', 1.25), @('Ctrl', '163', 2.25)) }
            )
        }
        if ($ComNumerico) {
            $sep = if ($Layout -eq 'US') { '.' } else { ',' }
            $s += @(
                @{ X = 19; Y = 1.25; T = @(@('Num', '144'), @('/', '111'), @('*', '106'), @('-', '109')) },
                @{ X = 19; Y = 2.25; T = @(@('7', '103'), @('8', '104'), @('9', '105'), @('+', '107', 1, 2)) },
                @{ X = 19; Y = 3.25; T = @(@('4', '100'), @('5', '101'), @('6', '102')) },
                @{ X = 19; Y = 4.25; T = @(@('1', '97'), @('2', '98'), @('3', '99'), @('Enter', '13E', 1, 2)) },
                @{ X = 19; Y = 5.25; T = @(@('0', '96', 2), @($sep, '110')) }
            )
        }
        return , $s
    }

    $j = New-Object System.Windows.Forms.Form
    $j.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $j.MaximizeBox = $false; $j.MinimizeBox = $false; $j.ShowInTaskbar = $false
    $j.StartPosition = "CenterScreen"
    $j.BackColor = $corFundo; $j.ForeColor = $corLetra
    # barra de título escura (Windows 10 2004+ e 11); em Windows antigo só não faz nada
    if ($script:currentTheme -ne 'light') { $j.Add_HandleCreated({ param($s, $e) Set-TituloEscuro $s.Handle }) }
    $j.KeyPreview = $true

    $titulo = New-Object System.Windows.Forms.Label
    $titulo.Location = New-Object System.Drawing.Point($margem, 10)
    $titulo.Font = New-Object System.Drawing.Font($defaultFontFamily, 9.75); $titulo.ForeColor = $c.Apagado
    $j.Controls.Add($titulo)

    # Seletores (Labels, e não Buttons, para não roubar as setas, o Tab e o Enter)
    $novaOpcao = {
        param([string]$Texto, [int]$X, [int]$Largura)
        $o = New-Object System.Windows.Forms.Label
        $o.Location = New-Object System.Drawing.Point($X, 56); $o.Size = New-Object System.Drawing.Size($Largura, 26)
        $o.Text = $Texto; $o.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $o.Font = New-Object System.Drawing.Font($defaultFontFamily, 9, [System.Drawing.FontStyle]::Bold)
        $o.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle; $o.Cursor = [System.Windows.Forms.Cursors]::Hand
        $o.ForeColor = $corLetra; $o.BackColor = $corOpcao
        $j.Controls.Add($o)
        return $o
    }
    $optAbnt = & $novaOpcao 'ABNT2' $margem 90
    $optUs = & $novaOpcao 'Americano' ($margem + 96) 100
    $optNum = & $novaOpcao 'Com teclado numérico' ($margem + 214) 170
    $optSem = & $novaOpcao 'Sem teclado numérico' ($margem + 390) 170

    $fonteTecla = New-Object System.Drawing.Font($defaultFontFamily, 8.25, [System.Drawing.FontStyle]::Bold)
    $fontePequena = New-Object System.Drawing.Font($defaultFontFamily, 6.75, [System.Drawing.FontStyle]::Bold)
    $lblConta = New-Object System.Windows.Forms.Label
    $lblConta.Size = New-Object System.Drawing.Size(250, 24)
    $lblConta.Font = New-Object System.Drawing.Font($defaultFontFamily, 10, [System.Drawing.FontStyle]::Bold); $lblConta.ForeColor = $c.Ciano
    $lblUltima = New-Object System.Windows.Forms.Label
    $lblUltima.Font = New-Object System.Drawing.Font($defaultFontFamily, 10); $lblUltima.ForeColor = $c.Apagado
    $lblUltima.Text = "Última tecla: -"
    $lblReset = New-Object System.Windows.Forms.Label
    $lblReset.Size = New-Object System.Drawing.Size(120, 30)
    $lblReset.Text = "Recomeçar"; $lblReset.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblReset.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle; $lblReset.Cursor = [System.Windows.Forms.Cursors]::Hand
    $lblReset.ForeColor = $c.Ciano; $lblReset.BackColor = $c.Painel; $lblReset.Font = New-Object System.Drawing.Font($defaultFontFamily, 9, [System.Drawing.FontStyle]::Bold)
    $j.Controls.AddRange(@($lblConta, $lblUltima, $lblReset))

    $mapa = @{}
    $testadas = New-Object 'System.Collections.Generic.HashSet[string]'
    $estadoTec = @{ Layout = 'ABNT2'; Numerico = $true }
    $atualizarConta = { $lblConta.Text = "Testadas: $($testadas.Count) de $($mapa.Count)" }

    # (Re)desenha o teclado no layout escolhido
    $montar = {
        $j.SuspendLayout()
        foreach ($l in @($mapa.Values)) { $j.Controls.Remove($l); $l.Dispose() }
        $mapa.Clear(); $testadas.Clear()
        $segs = & $segmentosDe $estadoTec.Layout $estadoTec.Numerico
        foreach ($seg in $segs) {
            $x = [double]$seg.X
            foreach ($k in $seg.T) {
                $larg = if ($k.Count -ge 3) { [double]$k[2] } else { 1.0 }
                $alt = if ($k.Count -ge 4) { [double]$k[3] } else { 1.0 }
                if ($k[1]) {
                    $l = New-Object System.Windows.Forms.Label
                    $l.Location = New-Object System.Drawing.Point([int]($margem + $x * $u), [int]($topo + $seg.Y * $u))
                    $l.Size = New-Object System.Drawing.Size([int]($larg * $u - 4), [int]($alt * $u - 4))
                    $l.Text = $k[0]; $l.Font = if ($larg -le 1 -and $k[0].Length -ge 4) { $fontePequena } else { $fonteTecla }
                    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
                    $l.BackColor = $corTecla; $l.ForeColor = $corLetra
                    $j.Controls.Add($l)
                    $mapa[$k[1]] = $l
                }
                $x += $larg
            }
        }
        $unidades = if ($estadoTec.Numerico) { 23 } else { 18.5 }
        $largura = [int]($unidades * $u)
        $j.ClientSize = New-Object System.Drawing.Size(($largura + 2 * $margem), ($topo + [int](6.25 * $u) + 62))
        $nomeLayout = if ($estadoTec.Layout -eq 'US') { 'Americano' } else { 'ABNT2' }
        $j.Text = "Teste de Teclado ($nomeLayout" + $(if ($estadoTec.Numerico) { ')' } else { ', sem numérico)' })
        $titulo.Size = New-Object System.Drawing.Size($largura, 42)
        $avisoWin = if ($temBloqueio) { 'A tecla Windows fica bloqueada só nesta tela.' } else { '' }
        $avisoAltGr = if ($estadoTec.Layout -eq 'US') { '' } else { ' AltGr também acende o Ctrl esquerdo (normal).' }
        $titulo.Text = "Aperte cada tecla: amarelo = apertada agora, verde = já testada. $avisoWin`nFn e teclas de volume/brilho não aparecem aqui (só em 'Última tecla').$avisoAltGr"
        $yInfo = $topo + [int](6.25 * $u) + 14
        $lblConta.Location = New-Object System.Drawing.Point($margem, $yInfo)
        $lblUltima.Location = New-Object System.Drawing.Point(($margem + 255), $yInfo)
        $lblUltima.Size = New-Object System.Drawing.Size(($largura - 255 - 130), 24)
        $lblReset.Location = New-Object System.Drawing.Point(($margem + $largura - 120), ($yInfo - 4))
        $optAbnt.BackColor = if ($estadoTec.Layout -ne 'US') { $corOpcaoAtiva } else { $corOpcao }
        $optUs.BackColor = if ($estadoTec.Layout -eq 'US') { $corOpcaoAtiva } else { $corOpcao }
        $optNum.BackColor = if ($estadoTec.Numerico) { $corOpcaoAtiva } else { $corOpcao }
        $optSem.BackColor = if (-not $estadoTec.Numerico) { $corOpcaoAtiva } else { $corOpcao }
        $lblUltima.Text = "Última tecla: -"
        & $atualizarConta
        $j.ResumeLayout()
        if ($j.Visible) {
            # Recentraliza depois de mudar de tamanho
            $tela = [System.Windows.Forms.Screen]::FromControl($j).WorkingArea
            $j.Location = New-Object System.Drawing.Point(([int]($tela.Left + ($tela.Width - $j.Width) / 2)), $j.Top)
        }
    }
    & $montar

    $optAbnt.Add_Click({ if ($estadoTec.Layout -ne 'ABNT2') { $estadoTec.Layout = 'ABNT2'; & $montar } })
    $optUs.Add_Click({ if ($estadoTec.Layout -ne 'US') { $estadoTec.Layout = 'US'; & $montar } })
    $optNum.Add_Click({ if (-not $estadoTec.Numerico) { $estadoTec.Numerico = $true; & $montar } })
    $optSem.Add_Click({ if ($estadoTec.Numerico) { $estadoTec.Numerico = $false; & $montar } })
    $lblReset.Add_Click({ foreach ($l in $mapa.Values) { $l.BackColor = $corTecla; $l.ForeColor = $corLetra }; $testadas.Clear(); & $atualizarConta; $lblUltima.Text = "Última tecla: -" })

    $idTecla = {
        $vk = $filtro.Vk; $ext = $filtro.Estendida
        switch ($vk) {
            16 { if ($filtro.Scan -eq 0x36) { return '161' } else { return '160' } }
            17 { if ($ext) { return '163' } else { return '162' } }
            18 { if ($ext) { return '165' } else { return '164' } }
            13 { if ($ext) { return '13E' } else { return '13' } }
        }
        if (-not $ext) {
            # Teclado numérico com o Num Lock desligado manda códigos de navegação
            $num = @{ 45 = '96'; 46 = '110'; 36 = '103'; 35 = '97'; 33 = '105'; 34 = '99'; 38 = '104'; 40 = '98'; 37 = '100'; 39 = '102'; 12 = '101' }
            if ($num.ContainsKey($vk)) { return $num[$vk] }
        }
        return "$vk"
    }
    $marcar = {
        param([string]$Id, [bool]$Solta)
        if ($mapa.ContainsKey($Id)) {
            if ($Solta) { $mapa[$Id].BackColor = $corTestada } else { $mapa[$Id].BackColor = $corApertada }
            $mapa[$Id].ForeColor = $corLetraMarcada
            if ($testadas.Add($Id)) { & $atualizarConta }
        }
    }
    $j.Add_KeyDown({
        param($s, $e)
        $e.Handled = $true; $e.SuppressKeyPress = $true
        $lblUltima.Text = "Última tecla: $($e.KeyCode) (código $($filtro.Vk))"
        & $marcar (& $idTecla) $false
    })
    $j.Add_KeyUp({
        param($s, $e)
        $e.Handled = $true; $e.SuppressKeyPress = $true
        $id = & $idTecla
        if ($id -eq '44') { $lblUltima.Text = "Última tecla: PrintScreen (código 44)" }  # PrtSc só avisa quando solta
        & $marcar $id $true
    })

    # Tecla Windows: o gancho segura a tecla e avisa por aqui
    $timerWin = New-Object System.Windows.Forms.Timer
    $timerWin.Interval = 30
    $timerWin.Add_Tick({
        $p = [IdeiaInfo.BloqueioWin]::Pendente
        if ($p -ne 0) {
            [IdeiaInfo.BloqueioWin]::Pendente = 0
            foreach ($par in @(@(1, 2, '91', 'Windows esquerda'), @(4, 8, '92', 'Windows direita'))) {
                if ($p -band ($par[0] -bor $par[1])) {
                    $lblUltima.Text = "Última tecla: $($par[3]) (bloqueada)"
                    & $marcar $par[2] ([bool]($p -band $par[1]))
                }
            }
        }
    })
    $j.Add_Shown({
        if ($temBloqueio) {
            if ([IdeiaInfo.BloqueioWin]::Ligar($j.Handle)) { $timerWin.Start() }
            else { Add-Log "Teste de teclado: o Windows não deixou bloquear a tecla Windows." -Type "Warning" }
        }
    })

    [System.Windows.Forms.Application]::AddMessageFilter($filtro)
    Add-Log "Teste de teclado aberto."
    try { [void]$j.ShowDialog((Get-JanelaDona)) }
    finally {
        [System.Windows.Forms.Application]::RemoveMessageFilter($filtro)
        $timerWin.Stop(); $timerWin.Dispose()
        if ($temBloqueio) { [IdeiaInfo.BloqueioWin]::Desligar() }
    }
    $nomeLayout = if ($estadoTec.Layout -eq 'US') { 'americano' } else { 'ABNT2' }
    Add-Log "Teste de teclado ($nomeLayout): $($testadas.Count) de $($mapa.Count) teclas testadas." -Type "Info"
    $j.Dispose()
}

# #############################################################################
# # V112: TESTE DE DISCO (SMART detalhado + leitura da superfície)
# # Nativo, sem programa de terceiros. Só LÊ o disco, nunca grava.
# #############################################################################
function Get-ConexaoSata {
    # V113: velocidade da conexão SATA (como o "SATA/300 | SATA/600" do CrystalDiskInfo).
    # Lê o IDENTIFY DEVICE do disco: palavra 76 = velocidades que o disco suporta, 77 = velocidade negociada agora.
    param([int]$Numero)
    try {
        if (-not ('IdeiaInfo.LinkSata' -as [type])) {
            Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace IdeiaInfo {
public static class LinkSata {
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern SafeFileHandle CreateFile(string n, uint a, uint s, IntPtr sec, uint d, uint f, IntPtr t);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool DeviceIoControl(SafeFileHandle h, uint codigo, byte[] entrada, int tamEntrada, byte[] saida, int tamSaida, out int devolvidos, IntPtr ov);
    // Devolve as 256 palavras do IDENTIFY DEVICE (ATA) ou null
    public static ushort[] Identificar(int disco) {
        using (SafeFileHandle h = CreateFile(@"\\.\PhysicalDrive" + disco, 0xC0000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero)) {
            if (h.IsInvalid) return null;
            int ret;
            // 1) IOCTL_ATA_PASS_THROUGH (estrutura ATA_PASS_THROUGH_EX + 512 bytes de dados)
            int st = IntPtr.Size == 8 ? 48 : 40;
            int tarefa = IntPtr.Size == 8 ? 40 : 32;
            byte[] b = new byte[st + 512];
            BitConverter.GetBytes((ushort)st).CopyTo(b, 0);
            BitConverter.GetBytes((ushort)0x03).CopyTo(b, 2);   // DRDY_REQUIRED | DATA_IN
            BitConverter.GetBytes(512).CopyTo(b, 8);            // DataTransferLength
            BitConverter.GetBytes(3).CopyTo(b, 12);             // TimeOutValue (s)
            if (IntPtr.Size == 8) BitConverter.GetBytes((long)st).CopyTo(b, 24); else BitConverter.GetBytes(st).CopyTo(b, 20);
            b[tarefa + 6] = 0xEC;                               // IDENTIFY DEVICE
            if (DeviceIoControl(h, 0x0004D02C, b, b.Length, b, b.Length, out ret, IntPtr.Zero) && ret >= st + 512 && (b[tarefa + 6] & 0x01) == 0)
                return Palavras(b, st);
            // 2) SMART_RCV_DRIVE_DATA com IDENTIFY (drivers que não aceitam o pass-through)
            byte[] e = new byte[33];
            BitConverter.GetBytes(512).CopyTo(e, 0);
            e[5] = 1; e[6] = 1; e[9] = 0xA0; e[10] = 0xEC;
            byte[] s = new byte[16 + 512];
            if (DeviceIoControl(h, 0x0007C088, e, e.Length, s, s.Length, out ret, IntPtr.Zero) && ret >= 16 + 512)
                return Palavras(s, 16);
            return null;
        }
    }
    static ushort[] Palavras(byte[] b, int ini) {
        ushort[] w = new ushort[256];
        for (int i = 0; i < 256; i++) w[i] = BitConverter.ToUInt16(b, ini + i * 2);
        return w;
    }
}
}
'@
        }
        $w = [IdeiaInfo.LinkSata]::Identificar($Numero)
        if (-not $w) { return $null }
        $cap = [int]$w[76]; if ($cap -eq 0 -or $cap -eq 0xFFFF) { return $null }
        $max = if ($cap -band 8) { 3 } elseif ($cap -band 4) { 2 } elseif ($cap -band 2) { 1 } else { 0 }
        if ($max -eq 0) { return $null }
        $w77 = [int]$w[77]; $atual = if ($w77 -ne 0 -and $w77 -ne 0xFFFF) { ($w77 -shr 1) -band 7 } else { 0 }
        $nome = @{ 1 = '1,5 Gb/s (SATA I)'; 2 = '3 Gb/s (SATA II)'; 3 = '6 Gb/s (SATA III)' }
        $texto = if ($atual -ge 1 -and $atual -le 3) {
            "conectado em $($nome[$atual])" + $(if ($atual -lt $max) { ", mas o disco suporta $($nome[$max]): a placa, a porta ou o cabo SATA estão limitando a velocidade" } else { '' })
        } else { "o disco suporta $($nome[$max]) (velocidade atual não informada)" }
        return @{ Atual = $atual; Max = $max; Texto = $texto }
    } catch { return $null }
}

function Test-TabelaNvmeRaid {
    # A tabela SMART que o driver de RAID (Intel RST / VMD) monta para um NVMe tem sempre 5, 174 e 232, não tem 194
    # e o "Pior" do 5 e do 174 vem zerado (num SATA de verdade o Pior do 5 nunca é 0; o 190 e o 232 podem ter Pior preenchido).
    param([byte[]]$v)
    if (-not $v) { return $false }
    $pior = @{}
    for ($k = 2; $k + 12 -le [Math]::Min($v.Length, 362); $k += 12) {
        $id = [int]$v[$k]; if ($id -eq 0) { continue }
        $pior[$id] = [int]$v[$k + 4]
    }
    return ($pior.ContainsKey(5) -and $pior.ContainsKey(174) -and $pior.ContainsKey(232) -and -not $pior.ContainsKey(194) -and
            $pior[5] -eq 0 -and $pior[174] -eq 0)
}

function Get-SaudeNvme {
    # Lê o log de saúde (página 02h) direto do SSD NVMe, como o CrystalDiskInfo: vida, temperatura na hora, horas, etc.
    # Só funciona com o driver padrão do Windows (NVMe "direto"); atrás de RAID devolve $null.
    param([int]$Numero)
    try {
        if (-not ('IdeiaInfo.NvmeLog' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace IdeiaInfo {
    public static class NvmeLog {
        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern SafeFileHandle CreateFile(string nome, uint acesso, uint compart, IntPtr seg, uint disp, uint flags, IntPtr modelo);
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool DeviceIoControl(SafeFileHandle h, uint codigo, byte[] entrada, int tamEntrada, byte[] saida, int tamSaida, out int devolvido, IntPtr ov);
        public static byte[] Saude(int disco) {
            using (SafeFileHandle h = CreateFile("\\\\.\\PhysicalDrive" + disco, 0xC0000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero)) {
                if (h.IsInvalid) return null;
                const int tam = 8 + 40 + 512;
                byte[] b = new byte[tam];
                BitConverter.GetBytes(50).CopyTo(b, 0);   // StorageDeviceProtocolSpecificProperty
                BitConverter.GetBytes(0).CopyTo(b, 4);    // PropertyStandardQuery
                BitConverter.GetBytes(3).CopyTo(b, 8);    // ProtocolTypeNvme
                BitConverter.GetBytes(2).CopyTo(b, 12);   // NVMeDataTypeLogPage
                BitConverter.GetBytes(2).CopyTo(b, 16);   // log 02h: SMART / Health
                BitConverter.GetBytes(40).CopyTo(b, 24);  // dados logo depois da estrutura
                BitConverter.GetBytes(512).CopyTo(b, 28);
                int dev;
                if (!DeviceIoControl(h, 0x2D1400, b, tam, b, tam, out dev, IntPtr.Zero)) return null;
                int off = BitConverter.ToInt32(b, 8 + 16), len = BitConverter.ToInt32(b, 8 + 20);
                if (off < 40 || len < 512 || 8 + off + 512 > tam) return null;
                byte[] r = new byte[512];
                Array.Copy(b, 8 + off, r, 0, 512);
                return r;
            }
        }
    }
}
'@
        }
        $h = [IdeiaInfo.NvmeLog]::Saude($Numero)
        if (-not $h) { return $null }
        $n = { param($o) [double][BitConverter]::ToUInt64($h, $o) }
        $kelvin = [int]$h[1] + 256 * [int]$h[2]
        if ($kelvin -eq 0 -and $h[3] -eq 0 -and $h[5] -eq 0 -and (& $n 128) -eq 0) { return $null }   # veio tudo zerado: não confia
        return @{
            Alerta = [int]$h[0]; Temp = $(if ($kelvin -gt 273 -and $kelvin -lt 400) { $kelvin - 273 } else { $null })
            Reserva = [int]$h[3]; ReservaLimite = [int]$h[4]; Usado = [int]$h[5]
            LidoUnid = (& $n 32); GravadoUnid = (& $n 48); Ciclos = (& $n 112); Horas = (& $n 128)
            Inesperados = (& $n 144); ErrosMidia = (& $n 160); ErrosLog = (& $n 176)
        }
    } catch { return $null }
}

function Get-TempAoVivo {
    # Temperatura lida na hora (o contador do Windows guarda um valor antigo e pode ficar minutos atrasado).
    param([int]$Numero, [string]$Bus, [string]$Pnp)
    if ($Bus -eq 'NVMe') { $nv = Get-SaudeNvme -Numero $Numero; if ($nv -and $nv.Temp) { return $nv.Temp } }
    if (-not $Pnp) { return $null }
    try {
        $dados = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction Stop |
            Where-Object { "$($_.InstanceName)".StartsWith($Pnp, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
        if (-not $dados -or -not $dados.VendorSpecific) { return $null }
        $v = $dados.VendorSpecific; $achou = @{}
        for ($k = 2; $k + 12 -le [Math]::Min($v.Length, 362); $k += 12) {
            $id = [int]$v[$k]; $t = [int]$v[$k + 5]
            if ($id -in 194, 190 -and $t -gt 0 -and $t -lt 120) { $achou[$id] = $t }
        }
        if ($achou.ContainsKey(194)) { return $achou[194] }
        if ($achou.ContainsKey(190)) { return $achou[190] }
    } catch {}
    return $null
}

function Get-VidaDosBytes {
    # Calcula a vida restante do SSD a partir da tabela SMART crua (VendorSpecific), conforme a família da controladora.
    # Cada fabricante grava a vida de um jeito; as regras abaixo seguem as do CrystalDiskInfo.
    # Quando duas leituras independentes discordam (mais de 15 pontos), devolve também um Aviso para o técnico conferir.
    param([byte[]]$v, [string]$Modelo = '')
    $norm = @{}; $raw = @{}
    for ($k = 2; $k + 12 -le [Math]::Min($v.Length, 362); $k += 12) {
        $id = [int]$v[$k]; if ($id -eq 0) { continue }
        $norm[$id] = [int]$v[$k + 3]
        $r = [long]0; for ($b = 5; $b -ge 0; $b--) { $r = $r * 256 + [long]$v[$k + 5 + $b] }
        $raw[$id] = $r
    }
    $ok = { param($x) $x -ge 1 -and $x -le 100 }
    $principal = $null; $outras = @()

    if (Test-TabelaNvmeRaid $v) {
        # 0) NVMe atrás de RAID (Intel RST / VMD): o driver traduz o log do NVMe para uma tabela "estilo SATA".
        #    O atributo 5 vem com Atual = 100 - "Percentage Used" do NVMe (ex.: 5% usado -> 95), que é a vida do CrystalDiskInfo.
        if ($norm[5] -ge 0 -and $norm[5] -le 100) { return @{ Vida = [int]$norm[5]; Atributo = '5 (NVMe em RAID)'; Aviso = '' } }
        return $null
    }
    if ((@(164, 165, 166, 167, 168) | Where-Object { $raw.ContainsKey($_) }).Count -eq 5) {
        # 1) Silicon Motion / Maxio e SSDs genéricos (MACROVIP, etc.): 167 = média de ciclos feitos, 168 = ciclos garantidos,
        #    169 = vida restante (%). Nesses o 177 fica travado em 100 e não serve. Vale o mais pessimista.
        $opcoes = @()
        $media = $raw[167] -band 0xFFFF; $ciclos = $raw[168] -band 0xFFFF
        if ($ciclos -ge 100) {
            $opcoes += @{ Vida = [int][Math]::Max(0, [Math]::Min(100, [Math]::Floor(100 - 100.0 * $media / $ciclos))); Atributo = "167/168: média de $media de $ciclos ciclos" }
        }
        if ($raw.ContainsKey(169) -and (& $ok $raw[169])) { $opcoes += @{ Vida = [int]$raw[169]; Atributo = '169' } }
        if ($opcoes.Count) {
            $ordem = @($opcoes | Sort-Object { $_.Vida })
            $principal = $ordem[0]; $outras = @($ordem | Select-Object -Skip 1)
        }
    } elseif ($raw.ContainsKey(231) -and $raw.ContainsKey(244) -and $raw.ContainsKey(245)) {
        # 2) Controladora Phison (Kingston A400/KC600 e outras marcas: têm 244/245 = média/máximo de apagamentos):
        #    a vida é o valor BRUTO do 231; o normalizado pode vir invertido (ex.: bruto 80 e normalizado 20).
        $bruto = [int]($raw[231] -band 0xFF)
        if (& $ok $bruto) { $principal = @{ Vida = $bruto; Atributo = '231 (bruto, Phison)' } }
        elseif (& $ok $norm[231]) { $principal = @{ Vida = $norm[231]; Atributo = '231' } }
    } else {
        # 3) Valor normalizado (100 = novo): 231 = SSD Life Left, 202 = Crucial/Micron, 233 = Intel/SanDisk, 230 = WD
        foreach ($id in 231, 202, 233, 230) {
            if ($norm.ContainsKey($id) -and (& $ok $norm[$id])) {
                $item = @{ Vida = $norm[$id]; Atributo = "$id" }
                if ($principal) { $outras += $item } else { $principal = $item }
            }
        }
        # 4) 177 = Wear Leveling: confiável na Samsung; em outras marcas só se já saiu do 100
        if ($norm.ContainsKey(177) -and $norm[177] -ge 1 -and ($norm[177] -lt 100 -or $Modelo -match 'Samsung')) {
            $item = @{ Vida = $norm[177]; Atributo = '177' }
            if ($Modelo -match 'Samsung' -or -not $principal) { if ($principal) { $outras += $principal }; $principal = $item } else { $outras += $item }
        }
        if ($principal -and $raw.ContainsKey(169) -and (& $ok $raw[169])) { $outras += @{ Vida = [int]$raw[169]; Atributo = '169' } }
        # 231 com bruto e normalizado somando 100: pode estar invertido (mesmo caso do Phison)
        if ($principal -and $principal.Atributo -eq '231') {
            $b231 = [int]($raw[231] -band 0xFF)
            if ((& $ok $b231) -and $b231 -ne $norm[231] -and ($b231 + $norm[231]) -eq 100) { $outras += @{ Vida = $b231; Atributo = '231 (bruto)' } }
        }
    }
    if (-not $principal) { return $null }
    $res = @{ Vida = [int]$principal.Vida; Atributo = $principal.Atributo; Aviso = '' }
    $diverge = @($outras | Where-Object { [Math]::Abs([int]$_.Vida - $res.Vida) -gt 15 }) | Select-Object -First 1
    if ($diverge) {
        $res.Aviso = "o SSD informa a vida de dois jeitos ($($res.Vida)% pelo $($res.Atributo) e $($diverge.Vida)% pelo $($diverge.Atributo)): confira no CrystalDiskInfo"
    }
    return $res
}

function Get-VidaSmart {
    # Vida restante do SSD lida direto do SMART (o "Wear" do Windows vem 0 em quase todo SSD SATA).
    param([int]$Numero)
    try {
        $dd = Get-CimInstance Win32_DiskDrive -ErrorAction Stop | Where-Object { $_.Index -eq $Numero } | Select-Object -First 1
        if ($dd -and $dd.PNPDeviceID) {
            $pnp = "$($dd.PNPDeviceID)"
            $dados = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction SilentlyContinue |
                Where-Object { "$($_.InstanceName)".StartsWith($pnp, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
            if ($dados -and $dados.VendorSpecific) { return (Get-VidaDosBytes -v ([byte[]]$dados.VendorSpecific) -Modelo "$($dd.Model)") }
        }
    } catch {}
    # NVMe direto (sem tabela SMART no Windows): lê o log de saúde do próprio SSD
    $nv = Get-SaudeNvme -Numero $Numero
    if ($nv -and $nv.Usado -le 255) { return @{ Vida = [int][Math]::Max(0, 100 - $nv.Usado); Atributo = 'NVMe (Percentage Used)'; Aviso = '' } }
    return $null
}

function Invoke-AutoTesteSmart {
    # Manda o comando SMART "EXECUTE OFF-LINE IMMEDIATE" direto para o disco (ATA pass-through, igual ao CrystalDiskInfo/HDD Scan).
    # Sub: 1 = curto, 2 = estendido, 0x7F = parar. O disco testa sozinho por dentro, sem apagar nada, e o PC continua usável.
    # Devolve 0 se o disco aceitou; outro número = não aceitou (NVMe, USB ou controladora que não repassa o comando).
    param([int]$Numero, [int]$Sub)
    try {
        if (-not ('IdeiaInfo.AtaComando' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace IdeiaInfo {
    public static class AtaComando {
        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern SafeFileHandle CreateFile(string nome, uint acesso, uint compart, IntPtr seg, uint disp, uint flags, IntPtr modelo);
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool DeviceIoControl(SafeFileHandle h, uint codigo, byte[] entrada, int tamEntrada, byte[] saida, int tamSaida, out int devolvido, IntPtr ov);
        public static int SmartOffline(int disco, byte sub) {
            using (SafeFileHandle h = CreateFile("\\\\.\\PhysicalDrive" + disco, 0xC0000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero)) {
                if (h.IsInvalid) return Marshal.GetLastWin32Error();
                // ATA_PASS_THROUGH_EX: 48 bytes no Windows 64 bits (40 no 32); CurrentTaskFile no fim da estrutura
                int tam = IntPtr.Size == 8 ? 48 : 40, tf = tam - 8;
                byte[] b = new byte[tam];
                BitConverter.GetBytes((ushort)tam).CopyTo(b, 0);
                BitConverter.GetBytes((ushort)1).CopyTo(b, 2);     // ATA_FLAGS_DRDY_REQUIRED, sem dados
                BitConverter.GetBytes(30).CopyTo(b, 12);           // timeout (s)
                b[tf + 0] = 0xD4;  // feature: SMART EXECUTE OFF-LINE IMMEDIATE
                b[tf + 2] = sub;   // LBA low: tipo do teste
                b[tf + 3] = 0x4F; b[tf + 4] = 0xC2;               // assinatura SMART
                b[tf + 5] = 0xA0;
                b[tf + 6] = 0xB0;  // comando SMART
                int dev;
                if (!DeviceIoControl(h, 0x4D02C, b, tam, b, tam, out dev, IntPtr.Zero)) return Marshal.GetLastWin32Error();
                if ((b[tf + 6] & 0x01) != 0) return -1;   // registrador de status com ERR: o disco recusou
                return 0;
            }
        }
    }
}
'@
        }
        return [IdeiaInfo.AtaComando]::SmartOffline($Numero, [byte]$Sub)
    } catch { return -2 }
}

function Get-StatusAutoTeste {
    # Lê da tabela SMART (byte 363) como está o autoteste: código (15 = rodando), quanto falta e os tempos previstos
    param([string]$Pnp)
    if (-not $Pnp) { return $null }
    try {
        $d = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction Stop |
            Where-Object { "$($_.InstanceName)".StartsWith($Pnp, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
        $v = $d.VendorSpecific
        if (-not $v -or $v.Length -lt 377 -or (Test-TabelaNvmeRaid ([byte[]]$v))) { return $null }   # NVMe em RAID: tabela montada pelo driver, sem autoteste
        $longo = if ($v[373] -eq 0xFF) { [int]$v[375] + 256 * [int]$v[376] } else { [int]$v[373] }
        return @{ Codigo = ([int]$v[363] -shr 4); Restante = 10 * ([int]$v[363] -band 0x0F); Curto = [int]$v[372]; Longo = $longo }
    } catch { return $null }
}

function Get-NotaSaudeHD {
    # Nota de saúde do HD em % (no estilo do Hard Disk Sentinel; a conta é nossa e fica escrita no motivo).
    # Começa em 100 e desconta por defeito. Setor pendente/incorrigível pesa mais que realocado: é dado que não lê agora.
    param($Atributos, [string]$SaudeWin = '')
    $bruto = @{}; $abaixo = @()
    foreach ($a in $Atributos) {
        $bruto[[int]$a.Id] = [double]$a.Bruto
        if ($a.Limite -ne '' -and [int]$a.Limite -gt 0 -and [int]$a.Atual -le [int]$a.Limite) { $abaixo += $a.Nome }
    }
    $regras = @(
        @{ Id = 5;   Peso = 1;   Max = 45; Nome = 'setores realocados' }
        @{ Id = 197; Peso = 4;   Max = 60; Nome = 'setores pendentes' }
        @{ Id = 198; Peso = 4;   Max = 60; Nome = 'setores incorrigíveis' }
        @{ Id = 187; Peso = 2;   Max = 30; Nome = 'erros não corrigidos' }
        @{ Id = 10;  Peso = 10;  Max = 30; Nome = 'falhas ao girar' }
        @{ Id = 184; Peso = 5;   Max = 25; Nome = 'erros ponta a ponta' }
        @{ Id = 196; Peso = 0.5; Max = 15; Nome = 'eventos de realocação' }
    )
    $nota = 100.0; $motivos = @()
    foreach ($r in $regras) {
        $v = $bruto[$r.Id]
        if ($v -gt 0) {
            # valor bruto absurdo (contador de fabricante, não quantidade) não pode zerar a nota sozinho
            $desconto = [Math]::Min($r.Max, $r.Peso * [Math]::Min($v, 100000))
            $nota -= $desconto; $motivos += ("{0:N0} {1} (-{2:N0})" -f $v, $r.Nome, $desconto)
        }
    }
    if ($abaixo.Count) { $nota = [Math]::Min($nota, 10); $motivos += "abaixo do limite do fabricante: $($abaixo -join ', ')" }
    if ($SaudeWin -eq 'Unhealthy') { $nota = [Math]::Min($nota, 10); $motivos += 'Windows marcou com defeito' }
    elseif ($SaudeWin -eq 'Warning') { $nota = [Math]::Min($nota, 60); $motivos += 'Windows marcou com aviso' }
    $nota = [int][Math]::Max(1, [Math]::Round($nota))
    return @{ Nota = $nota; Motivo = $(if ($motivos.Count) { $motivos -join '; ' } else { 'nenhum defeito no SMART' }) }
}

function Get-SmartDisco {
    param([int]$Numero)
    $sb = New-Object System.Text.StringBuilder
    function L([string]$t = "") { [void]$sb.AppendLine($t) }
    $status = 'SEM DADOS'; $motivos = @()
    # V113: além do texto, devolve os dados separados para a tela em cartões
    $info = @{ Modelo = ''; Serial = ''; Tipo = ''; Bus = ''; TamanhoGB = 0; SaudeWin = ''; Temp = $null; Horas = $null; VezesLigado = $null; Vida = $null; VidaFonte = ''; Conexao = $null }
    $atribs = New-Object System.Collections.ArrayList

    $pd = Get-PhysicalDisk -ErrorAction SilentlyContinue | Where-Object { $_.DeviceId -eq "$Numero" } | Select-Object -First 1
    if ($pd) {
        L ("Modelo: {0}    Serial: {1}" -f $pd.FriendlyName, "$($pd.SerialNumber)".Trim())
        L ("Tipo: {0}  |  Conexão: {1}  |  Tamanho: {2:N0} GB  |  Saúde pelo Windows: {3}" -f $pd.MediaType, $pd.BusType, ($pd.Size / 1GB), $pd.HealthStatus)
        $info.Modelo = "$($pd.FriendlyName)"; $info.Serial = "$($pd.SerialNumber)".Trim(); $info.Tipo = "$($pd.MediaType)"; $info.Bus = "$($pd.BusType)"
        $info.TamanhoGB = [math]::Round($pd.Size / 1GB); $info.SaudeWin = "$($pd.HealthStatus)"
        if ("$($pd.BusType)" -notin 'NVMe', 'USB') { $cx = Get-ConexaoSata -Numero $Numero; $info.Conexao = $cx; if ($cx) { L ("Conexão SATA: " + $cx.Texto) } }
        switch ("$($pd.HealthStatus)") { 'Healthy' { $status = 'BOM' } 'Warning' { $status = 'ATENÇÃO'; $motivos += 'o Windows marcou o disco com aviso' } 'Unhealthy' { $status = 'RUIM'; $motivos += 'o Windows marcou o disco como com defeito' } }
        try {
            $r = $pd | Get-StorageReliabilityCounter -ErrorAction Stop
            $extra = @()
            if ($r.Temperature) { $extra += "Temperatura $($r.Temperature)°C"; $info.Temp = [int]$r.Temperature }
            if ($r.PowerOnHours) { $extra += "Ligado $($r.PowerOnHours) h"; $info.Horas = [long]$r.PowerOnHours }
            $vidaRestante = $null
            if ("$($pd.MediaType)" -ne 'HDD') {
                $vs = Get-VidaSmart -Numero $Numero
                if ($vs) { $vidaRestante = $vs.Vida; $info.VidaFonte = "SMART $($vs.Atributo)"; $extra += "Desgaste $(100 - $vs.Vida)% (vida restante $($vs.Vida)%, SMART $($vs.Atributo))"; if ($vs.Aviso) { $motivos += $vs.Aviso; if ($status -eq 'BOM') { $status = 'ATENÇÃO' } } }
                elseif ($r.Wear -ne $null -and ($r.Wear -gt 0 -or "$($pd.BusType)" -eq 'NVMe')) { $vidaRestante = 100 - [int]$r.Wear; $info.VidaFonte = 'Windows'; $extra += "Desgaste $($r.Wear)%" }
                else { $extra += "Desgaste: este SSD não informa" }
            }
            if ($r.ReadErrorsUncorrected) { $extra += "Erros de leitura não corrigidos $($r.ReadErrorsUncorrected)" }
            if ($r.WriteErrorsUncorrected) { $extra += "Erros de gravação não corrigidos $($r.WriteErrorsUncorrected)" }
            if ($extra.Count) { L ($extra -join '  |  ') }
            $info.Vida = $vidaRestante
            if ($vidaRestante -ne $null -and $vidaRestante -le 10) { $motivos += "SSD com só $vidaRestante% de vida restante (troque logo)"; $status = 'RUIM' }
            elseif ($vidaRestante -ne $null -and $vidaRestante -le 30) { $motivos += "SSD com $vidaRestante% de vida restante"; if ($status -eq 'BOM') { $status = 'ATENÇÃO' } }
            if ($r.ReadErrorsUncorrected -gt 0) { $motivos += 'erros de leitura não corrigidos'; if ($status -eq 'BOM') { $status = 'ATENÇÃO' } }
        } catch {}
        L
    }

    # NVMe direto: o Windows não monta tabela SMART, então lê o log de saúde do próprio SSD (igual ao CrystalDiskInfo)
    $nv = $null
    if ($info.Bus -eq 'NVMe') { $nv = Get-SaudeNvme -Numero $Numero }
    if ($nv) {
        if ($status -eq 'SEM DADOS') { $status = 'BOM' }
        $info.Vida = [int][Math]::Max(0, 100 - $nv.Usado); $info.VidaFonte = 'NVMe (Percentage Used)'
        if ($nv.Temp) { $info.Temp = $nv.Temp }
        $info.Horas = [long]$nv.Horas; $info.VezesLigado = [long]$nv.Ciclos
        $tb = { param($u) '{0:N0} GB' -f ($u * 512000 / 1e9) }
        L ("NVMe: vida restante {0}%  |  reserva {1}% (mínimo {2}%)  |  lido {3}  |  gravado {4}  |  desligamentos inesperados {5:N0}  |  erros de mídia {6:N0}" -f $info.Vida, $nv.Reserva, $nv.ReservaLimite, (& $tb $nv.LidoUnid), (& $tb $nv.GravadoUnid), $nv.Inesperados, $nv.ErrosMidia)
        $linhas = @(
            @{ Id = 1; Nome = 'Alerta crítico'; Atual = ''; Limite = ''; Bruto = $nv.Alerta; Critico = $true; Situacao = $(if ($nv.Alerta -band 0x1D) { 'RUIM' } elseif ($nv.Alerta) { 'ATENÇÃO' } else { '' }) }
            @{ Id = 2; Nome = 'Temperatura (°C)'; Atual = ''; Limite = ''; Bruto = $(if ($nv.Temp) { $nv.Temp } else { 0 }); Critico = $false; Situacao = '' }
            @{ Id = 3; Nome = 'Reserva disponível (%)'; Atual = $nv.Reserva; Limite = $nv.ReservaLimite; Bruto = $nv.Reserva; Critico = $true; Situacao = $(if ($nv.ReservaLimite -gt 0 -and $nv.Reserva -lt $nv.ReservaLimite) { 'RUIM' } else { '' }) }
            @{ Id = 5; Nome = 'Vida usada (%)'; Atual = $info.Vida; Limite = ''; Bruto = $nv.Usado; Critico = $true; Situacao = '' }
            @{ Id = 6; Nome = 'Total lido (x 512 KB)'; Atual = ''; Limite = ''; Bruto = $nv.LidoUnid; Critico = $false; Situacao = '' }
            @{ Id = 7; Nome = 'Total gravado (x 512 KB)'; Atual = ''; Limite = ''; Bruto = $nv.GravadoUnid; Critico = $false; Situacao = '' }
            @{ Id = 11; Nome = 'Vezes ligado'; Atual = ''; Limite = ''; Bruto = $nv.Ciclos; Critico = $false; Situacao = '' }
            @{ Id = 12; Nome = 'Horas ligado'; Atual = ''; Limite = ''; Bruto = $nv.Horas; Critico = $false; Situacao = '' }
            @{ Id = 13; Nome = 'Desligamentos inesperados'; Atual = ''; Limite = ''; Bruto = $nv.Inesperados; Critico = $false; Situacao = '' }
            @{ Id = 14; Nome = 'Erros de mídia'; Atual = ''; Limite = ''; Bruto = $nv.ErrosMidia; Critico = $true; Situacao = $(if ($nv.ErrosMidia -gt 0) { 'ATENÇÃO' } else { '' }) }
            @{ Id = 15; Nome = 'Registros de erro'; Atual = ''; Limite = ''; Bruto = $nv.ErrosLog; Critico = $false; Situacao = '' }
        )
        foreach ($l in $linhas) { $l.Pior = ''; [void]$atribs.Add($l) }
        if ($nv.Alerta -band 0x01) { $status = 'RUIM'; $motivos += 'reserva de blocos abaixo do mínimo' }
        if ($nv.Alerta -band 0x04) { $status = 'RUIM'; $motivos += 'o SSD avisa que a confiabilidade caiu' }
        if ($nv.Alerta -band 0x08) { $status = 'RUIM'; $motivos += 'o SSD entrou em modo somente leitura' }
        if ($nv.Alerta -band 0x02) { if ($status -ne 'RUIM') { $status = 'ATENÇÃO' }; $motivos += 'o SSD avisa temperatura alta' }
        if ($nv.ErrosMidia -gt 0) { if ($status -ne 'RUIM') { $status = 'ATENÇÃO' }; $motivos += "$($nv.ErrosMidia) erros de mídia" }
        if ($info.Vida -le 10) { $motivos += "SSD com só $($info.Vida)% de vida restante (troque logo)"; $status = 'RUIM' }
        elseif ($info.Vida -le 30) { $motivos += "SSD com $($info.Vida)% de vida restante"; if ($status -eq 'BOM') { $status = 'ATENÇÃO' } }
        return @{ Texto = $sb.ToString(); Status = $status; Motivos = @($motivos | Select-Object -Unique); Info = $info; Atributos = $atribs }
    }

    $dados = $null; $limites = $null
    $dd = Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue | Where-Object { $_.Index -eq $Numero } | Select-Object -First 1
    if ($dd -and $dd.PNPDeviceID) {
        $info.Pnp = "$($dd.PNPDeviceID)"
        $pnp = "$($dd.PNPDeviceID)"
        $dados = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictData -ErrorAction SilentlyContinue |
            Where-Object { "$($_.InstanceName)".StartsWith($pnp, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
        $limites = Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictThresholds -ErrorAction SilentlyContinue |
            Where-Object { "$($_.InstanceName)".StartsWith($pnp, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
    }

    if ($dados -and $dados.VendorSpecific) {
        $nomes = @{ 1 = 'Taxa de erro de leitura'; 3 = 'Tempo para girar'; 4 = 'Partidas / paradas'; 5 = 'Setores realocados'; 7 = 'Taxa de erro de busca'
                    9 = 'Horas ligado'; 10 = 'Falhas ao girar'; 12 = 'Vezes ligado'; 177 = 'Desgaste (SSD)'; 183 = 'Erros SATA (downshift)'; 184 = 'Erros ponta a ponta'
                    187 = 'Erros não corrigidos'; 188 = 'Timeout de comando'; 190 = 'Temperatura do ar'; 192 = 'Desligamentos bruscos'; 193 = 'Ciclos da cabeça'
                    194 = 'Temperatura'; 195 = 'ECC corrigidos'; 196 = 'Eventos de realocação'; 197 = 'Setores pendentes'; 198 = 'Setores incorrigíveis'
                    199 = 'Erros CRC (cabo SATA)'; 202 = 'Vida restante (SSD)'; 231 = 'Vida restante (SSD)'; 232 = 'Reserva disponível'; 233 = 'Desgaste da mídia'
                    241 = 'Total gravado'; 242 = 'Total lido' }
        # Família Silicon Motion / Maxio (tem 164 a 168): nomes próprios para 160-169
        $idsPresentes = @(); for ($k = 2; $k + 12 -le [Math]::Min($dados.VendorSpecific.Length, 362); $k += 12) { $idsPresentes += [int]$dados.VendorSpecific[$k] }
        if ((@(164, 165, 166, 167, 168) | Where-Object { $_ -in $idsPresentes }).Count -eq 5) {
            $nomes[160] = 'Setores incorrigíveis'; $nomes[161] = 'Blocos reserva válidos'; $nomes[163] = 'Blocos ruins de fábrica'
            $nomes[164] = 'Total de apagamentos'; $nomes[165] = 'Máximo de apagamentos'; $nomes[166] = 'Mínimo de apagamentos'
            $nomes[167] = 'Média de apagamentos'; $nomes[168] = 'Ciclos garantidos'; $nomes[169] = 'Vida restante (%)'
            $nomes[177] = 'Wear leveling (não usado)'
        }
        # NVMe atrás de RAID (Intel RST/VMD): tabela traduzida pelo driver, o 5 é a vida (100 - % usado), não setores
        $nvmeRaid = Test-TabelaNvmeRaid ([byte[]]$dados.VendorSpecific)
        $nomes[174] = 'Desligamentos inesperados'
        if ($nvmeRaid) {
            $nomes[5] = 'Vida restante NVMe (%)'; $nomes[190] = 'Temperatura'
            L "NVMe atrás de RAID: tabela montada pelo driver da controladora (o atributo 5 é a vida restante)."
        }
        $tempSmart = 0
        $criticos = @(5, 10, 184, 187, 196, 197, 198)
        $lim = @{}
        if ($limites -and $limites.VendorSpecific) {
            $t = $limites.VendorSpecific
            for ($k = 2; $k + 12 -le [Math]::Min($t.Length, 362); $k += 12) { if ($t[$k]) { $lim[[int]$t[$k]] = [int]$t[$k + 1] } }
        }
        L "ATRIBUTOS SMART           (* = importante para a saúde do disco)"
        L ("  {0,3}  {1,-26} {2,5} {3,5} {4,6}  {5}" -f 'ID', 'Atributo', 'Atual', 'Pior', 'Limite', 'Valor bruto')
        if ($status -eq 'SEM DADOS') { $status = 'BOM' }
        $v = $dados.VendorSpecific
        for ($k = 2; $k + 12 -le [Math]::Min($v.Length, 362); $k += 12) {
            $id = [int]$v[$k]; if ($id -eq 0) { continue }
            $atual = [int]$v[$k + 3]; $pior = [int]$v[$k + 4]
            $raw = [long]0; for ($b = 5; $b -ge 0; $b--) { $raw = $raw * 256 + [long]$v[$k + 5 + $b] }
            if ($id -in 190, 194) { $raw = $raw -band 0xFF }
            if ($id -eq 9) { $raw = $raw -band 0xFFFFFFFF }
            $limite = if ($lim.ContainsKey($id)) { $lim[$id] } else { '' }
            $nome = if ($nomes.ContainsKey($id)) { $nomes[$id] } else { "Atributo $id" }
            $marca = if ($id -in $criticos) { '*' } else { ' ' }
            L ("{0} {1,3}  {2,-26} {3,5} {4,5} {5,6}  {6}" -f $marca, $id, $nome, $atual, $pior, $limite, $raw)
            if ($limite -ne '' -and [int]$limite -gt 0 -and $atual -le [int]$limite) { $status = 'RUIM'; $motivos += "$nome abaixo do limite do fabricante" }
            if ($id -in 197, 198 -and $raw -gt 0) { $status = 'RUIM'; $motivos += "$raw $($nome.ToLower())" }
            elseif ($id -in 5, 196, 187, 10, 184 -and $raw -gt 0 -and -not ($nvmeRaid -and $id -eq 5)) { if ($status -ne 'RUIM') { $status = 'ATENÇÃO' }; $motivos += "$raw $($nome.ToLower())" }
            if ($id -eq 199 -and $raw -gt 0) { $motivos += "$raw erros CRC (troque o cabo SATA)" }
            # situação desta linha para a tabela colorida
            $sit = ''
            if (($limite -ne '' -and [int]$limite -gt 0 -and $atual -le [int]$limite) -or ($id -in 197, 198 -and $raw -gt 0)) { $sit = 'RUIM' }
            elseif (($id -in 5, 196, 187, 10, 184 -and $raw -gt 0 -and -not ($nvmeRaid -and $id -eq 5)) -or ($id -eq 199 -and $raw -gt 0)) { $sit = 'ATENÇÃO' }
            [void]$atribs.Add(@{ Id = $id; Nome = $nome; Atual = $atual; Pior = $pior; Limite = $limite; Bruto = $raw; Critico = ($id -in $criticos); Situacao = $sit })
            if ($id -eq 12) { $info.VezesLigado = $raw }
            if ($id -eq 9 -and $info.Horas -eq $null) { $info.Horas = $raw }
            # temperatura do SMART é lida na hora: vale mais que a do contador do Windows (que fica atrasada)
            if ($id -eq 194 -and $raw -gt 0 -and $raw -lt 120) { $info.Temp = [int]$raw; $tempSmart = 194 }
            if ($id -eq 190 -and $tempSmart -ne 194 -and $raw -gt 0 -and $raw -lt 120) { $info.Temp = [int]$raw; $tempSmart = 190 }
        }
        if ($tempSmart) { L ("Temperatura agora (SMART {0}): {1} °C" -f $tempSmart, $info.Temp) }
        if ($info.Tipo -eq 'HDD') {
            $nh = Get-NotaSaudeHD -Atributos $atribs -SaudeWin $info.SaudeWin
            $info.Nota = $nh.Nota; $info.NotaMotivo = $nh.Motivo
            L ("Saúde estimada do HD: {0}%  ({1})" -f $nh.Nota, $nh.Motivo)
        }
    } else {
        L "SMART detalhado não disponível para este disco (comum em NVMe e em HD por USB)."
        L "A saúde acima vem do próprio Windows."
    }
    return @{ Texto = $sb.ToString(); Status = $status; Motivos = @($motivos | Select-Object -Unique); Info = $info; Atributos = $atribs }
}

function Show-TesteDisco {
    $discos = @(Get-Disk -ErrorAction SilentlyContinue | Sort-Object Number)
    if ($discos.Count -eq 0) { Add-Log "Nenhum disco encontrado." -Type "Error"; return }
    $fisicos = @{}
    foreach ($p in @(Get-PhysicalDisk -ErrorAction SilentlyContinue)) { $fisicos["$($p.DeviceId)"] = $p }

    $c = Get-CoresTema
    $mistura = { param($a, $b, $t) [IdeiaInfo.Neon.Paleta]::Misturar($a, $b, $t) }
    # Grade da superfície: 480 blocos (30 x 16)
    $celulas = 480; $colunasGrade = 30; $tamCelula = 14
    # Cores bem diferentes entre si: azul claro (rápido), azul forte, verde, amarelo, laranja, vermelho e bad block
    $hex = { param($h) [System.Drawing.ColorTranslator]::FromHtml($h) }
    $claro = $script:currentTheme -eq 'light'
    $corFaixa = @(
        (& $hex $(if ($claro) { '#7cc8ff' } else { '#a8e4ff' })),   # < 5 ms: azul bem clarinho
        (& $hex '#1f5fff'),                                        # < 20 ms: azul forte
        (& $hex $(if ($claro) { '#12b35a' } else { '#22d46a' })),   # < 50 ms: verde
        (& $hex $(if ($claro) { '#e6c200' } else { '#ffe100' })),   # < 150 ms: amarelo
        (& $hex '#ff7a00'),                                        # < 500 ms: laranja
        (& $hex '#e8102a'),                                        # > 500 ms: vermelho
        (& $hex '#c026ff'))                                        # bad block: roxo
    $nomesFaixa = @('< 5 ms', '< 20 ms', '< 50 ms', '< 150 ms', '< 500 ms', '> 500 ms', 'Bad block')

    $w = New-JanelaAuxiliar -Titulo "Teste de Disco  ·  SMART e superfície" -Largura 1000 -Altura 614
    $w.StartPosition = "CenterScreen"

    $lblDisco = New-RotuloNeon -Texto "DISCO" -X 16 -Y 10 -Tamanho 8 -Negrito -Mono -Apagado
    $cmb = New-Object System.Windows.Forms.ComboBox
    $cmb.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmb.Location = New-Object System.Drawing.Point(16, 28); $cmb.Size = New-Object System.Drawing.Size(690, 24)
    $btnDiag = New-BotaoJanela -Texto "Diagnóstico completo (todos os testes)" -X 716 -Y 23 -Largura 268 -Altura 34 -Destaque
    foreach ($d in $discos) {
        $p = $fisicos["$($d.Number)"]
        $tipo = if ($p) { "$($p.MediaType)" -replace 'Unspecified', '?' } else { '?' }
        $bus = if ($p) { "$($p.BusType)" } else { "$($d.BusType)" }
        $sis = if ($d.IsSystem -or $d.IsBoot) { '  [Windows]' } else { '' }
        [void]$cmb.Items.Add(("Disco {0}: {1}  ({2:N0} GB, {3}, {4}){5}" -f $d.Number, $d.FriendlyName, ($d.Size / 1GB), $tipo, $bus, $sis))
    }

    # ---------- Coluna da esquerda: cabeçalho, cartõezinhos e tabela SMART ----------
    $fonteChip = New-Object System.Drawing.Font($defaultFontFamily, 10.5, [System.Drawing.FontStyle]::Bold)
    $fonteValor = New-Object System.Drawing.Font($defaultFontFamily, 15, [System.Drawing.FontStyle]::Bold)
    $cabecalho = New-Cartao -X 16 -Y 64 -Largura 480 -Altura 86
    $lblModelo = New-RotuloNeon -Texto "" -X 14 -Y 12 -Largura 330 -Altura 26 -Tamanho 13 -Negrito
    $lblDetalhe = New-RotuloNeon -Texto "" -X 14 -Y 40 -Largura 452 -Altura 18 -Tamanho 8.5 -Apagado
    $lblMotivos = New-RotuloNeon -Texto "" -X 14 -Y 58 -Largura 452 -Altura 20 -Tamanho 9
    $chipSaude = New-Object IdeiaInfo.Neon.Etiqueta
    $chipSaude.Height = 30; $chipSaude.Font = $fonteChip; $chipSaude.Location = New-Object System.Drawing.Point(380, 12)
    $cabecalho.Controls.AddRange(@($lblModelo, $lblDetalhe, $lblMotivos, $chipSaude)); $chipSaude.BringToFront()

    # Cartõezinhos: título pequeno + valor grande (o primeiro tem barra de vida)
    $titulosInfo = @('Vida restante', 'Temperatura', 'Horas ligado', 'Vezes ligado', 'Conexão', 'Saúde pelo Windows')
    $valoresInfo = @(); $cartoesInfo = @()
    for ($i = 0; $i -lt 6; $i++) {
        $k = New-Cartao -X (16 + ($i % 3) * 163) -Y (160 + [math]::Floor($i / 3) * 76) -Largura 154 -Altura 66 -Titulo $titulosInfo[$i]
        $v = New-RotuloNeon -Texto "—" -X 12 -Y 26 -Largura 134 -Altura 28
        $v.Font = $fonteValor
        $k.Controls.Add($v); $valoresInfo += $v; $cartoesInfo += $k
    }
    $barraVida = New-Object IdeiaInfo.Neon.Barra
    $barraVida.Location = New-Object System.Drawing.Point(14, 54); $barraVida.Size = New-Object System.Drawing.Size(126, 5); $barraVida.Maximo = 100
    $cartoesInfo[0].Controls.Add($barraVida)

    $cartaoAtrib = New-Cartao -X 16 -Y 312 -Largura 480 -Altura 244 -Titulo 'Atributos SMART'
    $legAtrib = @(
        (New-RotuloNeon -Texto "● importante" -X 262 -Y 8 -Largura 80 -Altura 16 -Tamanho 8 -Cor $c.Verde),
        (New-RotuloNeon -Texto "● atenção" -X 346 -Y 8 -Largura 64 -Altura 16 -Tamanho 8 -Cor $c.Ambar),
        (New-RotuloNeon -Texto "● ruim" -X 416 -Y 8 -Largura 50 -Altura 16 -Tamanho 8 -Cor $c.Vermelho))
    $grade = New-Object System.Windows.Forms.DataGridView
    $grade.Location = New-Object System.Drawing.Point(10, 30); $grade.Size = New-Object System.Drawing.Size(460, 204)
    $grade.BackgroundColor = $c.Painel; $grade.BorderStyle = 'None'; $grade.GridColor = $c.Linha
    $grade.RowHeadersVisible = $false; $grade.AllowUserToAddRows = $false; $grade.AllowUserToDeleteRows = $false
    $grade.AllowUserToResizeRows = $false; $grade.AllowUserToResizeColumns = $false; $grade.ReadOnly = $true
    $grade.SelectionMode = 'FullRowSelect'; $grade.MultiSelect = $false; $grade.TabStop = $false
    $grade.CellBorderStyle = 'SingleHorizontal'; $grade.ColumnHeadersBorderStyle = 'None'
    $grade.EnableHeadersVisualStyles = $false; $grade.ColumnHeadersHeightSizeMode = 'DisableResizing'; $grade.ColumnHeadersHeight = 26
    $grade.RowTemplate.Height = 22
    $grade.DefaultCellStyle.BackColor = $c.Painel; $grade.DefaultCellStyle.ForeColor = $c.Texto
    $grade.DefaultCellStyle.SelectionBackColor = (& $mistura $c.Painel $c.Ciano 0.16); $grade.DefaultCellStyle.SelectionForeColor = $c.Texto
    $grade.DefaultCellStyle.Font = New-Object System.Drawing.Font($defaultFontFamily, 9)
    $grade.ColumnHeadersDefaultCellStyle.BackColor = $c.Painel2; $grade.ColumnHeadersDefaultCellStyle.ForeColor = $c.Apagado
    $grade.ColumnHeadersDefaultCellStyle.SelectionBackColor = $c.Painel2
    $grade.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font($c.Mono, 8, [System.Drawing.FontStyle]::Bold)
    foreach ($col in @(@('', 18), @('ID', 38), @('Atributo', 0), @('Atual', 46), @('Pior', 42), @('Limite', 50), @('Valor bruto', 92))) {
        $i = $grade.Columns.Add("c$($grade.Columns.Count)", $col[0])
        $gc = $grade.Columns[$i]; $gc.SortMode = 'NotSortable'
        if ($col[1] -gt 0) { $gc.Width = $col[1] } else { $gc.AutoSizeMode = 'Fill' }
        if ($i -ge 3) { $gc.DefaultCellStyle.Alignment = 'MiddleRight'; $gc.HeaderCell.Style.Alignment = 'MiddleRight' }
    }
    # barra de rolagem neon (a do Windows fica branca e destoa no tema escuro)
    $grade.Width = 450
    $rolagemAtrib = New-Object IdeiaInfo.Neon.Rolagem
    $rolagemAtrib.Location = New-Object System.Drawing.Point(462, 58); $rolagemAtrib.Size = New-Object System.Drawing.Size(8, 174)
    $rolagemAtrib.Grade = $grade
    $cartaoAtrib.Controls.AddRange($legAtrib + @($grade, $rolagemAtrib))

    # ---------- Coluna da direita: teste de superfície ----------
    $cartaoSup = New-Cartao -X 508 -Y 64 -Largura 476 -Altura 492 -Titulo 'Teste de superfície (só leitura)'
    $btnRapido = New-BotaoJanela -Texto "Leitura completa" -X 14 -Y 30 -Largura 180 -Altura 34
    $btnCompleto = New-BotaoJanela -Texto "Verificação completa" -X 200 -Y 30 -Largura 202 -Altura 34
    $ToolTip.SetToolTip($btnRapido, "O Windows lê o disco inteiro, bloco por bloco, e cronometra cada um (testa disco + cabo + porta).")
    $ToolTip.SetToolTip($btnCompleto, "O próprio disco confere cada setor por dentro, sem mandar os dados pelo cabo. Em SSD é bem mais lenta que a leitura.")
    # Tempo estimado de cada teste para o disco escolhido, em minutos.
    # Velocidades medidas: HD ~100 MB/s nos dois testes; SSD SATA lê ~350 MB/s; na verificação o SSD confere
    # a parte ocupada a ~30 MB/s e a parte vazia a ~300 MB/s (não tem o que conferir). Por isso conta o espaço usado.
    $usadoCache = @{}
    $estimarMin = {
        param($d, [string]$modo)
        $ssd = "$($fisicos["$($d.Number)"].MediaType)" -eq 'SSD'; $bus = "$($d.BusType)"
        if ($modo -eq 'verificação') {
            if (-not $ssd) { return $d.Size / 100MB / 60 }
            $k = "$($d.Number)"
            if (-not $usadoCache.ContainsKey($k)) {
                $u = [double]0
                foreach ($p in @(Get-Partition -DiskNumber $d.Number -ErrorAction SilentlyContinue)) {
                    $v = $p | Get-Volume -ErrorAction SilentlyContinue
                    if ($v -and $v.Size) { $u += $v.Size - $v.SizeRemaining } else { $u += $p.Size }
                }
                $usadoCache[$k] = [math]::Min($u, [double]$d.Size)
            }
            $u = $usadoCache[$k]
            return ($u / 30MB + ($d.Size - $u) / 300MB) / 60
        }
        $mbs = if ($bus -eq 'NVMe') { 1500 } elseif ($ssd) { $(if ($bus -eq 'USB') { 250 } else { 350 }) } else { $(if ($bus -eq 'USB') { 90 } else { 100 }) }
        return $d.Size / ($mbs * 1MB) / 60
    }
    $textoTempo = { param($m) if ($m -ge 60) { $h = [math]::Floor($m / 60); $r = [math]::Round(($m - $h * 60) / 10) * 10; if ($r -ge 60) { $h++; $r = 0 }; "{0}h{1:00}" -f $h, $r } else { "{0} min" -f [math]::Max(1, [math]::Ceiling($m)) } }
    $mostrarEstimativas = {
        $d = $discos[$cmb.SelectedIndex]; if (-not $d) { return }
        $btnRapido.Text = "Leitura completa (~$(& $textoTempo (& $estimarMin $d 'leitura')))"
        $btnCompleto.Text = if ("$($d.BusType)" -in 'NVMe', 'USB', 'RAID') { "Verificação completa" } else { "Verificação completa (~$(& $textoTempo (& $estimarMin $d 'verificação')))" }
    }
    $btnParar = New-BotaoJanela -Texto "Parar" -X 408 -Y 30 -Largura 54 -Altura 34
    $btnParar.Enabled = $false
    $barra = New-Object IdeiaInfo.Neon.Barra
    $barra.Location = New-Object System.Drawing.Point(14, 76); $barra.Size = New-Object System.Drawing.Size(448, 8); $barra.Maximo = $celulas
    $barra.Cor = $c.Ciano; $barra.Cor2 = $c.Violeta
    $lblStatus = New-RotuloNeon -Texto "Nenhum teste grava no disco. O tempo nos botões é a estimativa para este disco." -X 14 -Y 88 -Largura 448 -Altura 20 -Tamanho 8.5 -Apagado
    $pic = New-Object System.Windows.Forms.PictureBox
    $pic.Location = New-Object System.Drawing.Point(28, 114)
    $pic.Size = New-Object System.Drawing.Size(($colunasGrade * $tamCelula), ([math]::Ceiling($celulas / $colunasGrade) * $tamCelula))
    $bmp = New-Object System.Drawing.Bitmap($pic.Width, $pic.Height)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $pic.Image = $bmp
    $cartaoSup.Controls.AddRange(@($btnRapido, $btnCompleto, $btnParar, $barra, $lblStatus, $pic))
    # Legenda: quadradinho colorido + faixa + quantidade de blocos
    $legendas = @()
    for ($f = 0; $f -lt 7; $f++) {
        $lx = 14 + ($f % 4) * 112; $ly = 348 + [math]::Floor($f / 4) * 26
        $amostra = New-Object System.Windows.Forms.Label
        $amostra.Location = New-Object System.Drawing.Point($lx, ($ly + 5)); $amostra.Size = New-Object System.Drawing.Size(10, 10); $amostra.BackColor = $corFaixa[$f]
        $nome = New-RotuloNeon -Texto $nomesFaixa[$f] -X ($lx + 16) -Y $ly -Largura 58 -Altura 20 -Tamanho 8.5 -Apagado
        $qtd = New-RotuloNeon -Texto "0" -X ($lx + 72) -Y $ly -Largura 40 -Altura 20 -Tamanho 9 -Negrito
        $cartaoSup.Controls.AddRange(@($amostra, $nome, $qtd)); $legendas += $qtd
    }
    $chipSup = New-Object IdeiaInfo.Neon.Etiqueta
    $chipSup.Location = New-Object System.Drawing.Point(14, 408); $chipSup.Height = 26; $chipSup.Font = (New-Object System.Drawing.Font($defaultFontFamily, 9, [System.Drawing.FontStyle]::Bold))
    $chipSup.Visible = $false
    $lblVeredito = New-RotuloNeon -Texto "" -X 14 -Y 438 -Largura 448 -Altura 52 -Tamanho 9
    $cartaoSup.Controls.AddRange(@($chipSup, $lblVeredito))

    $btnCopiar = New-BotaoJanela -Texto "Copiar resultado" -X 16 -Y 568 -Largura 150 -Altura 34
    $btnFechar = New-BotaoJanela -Texto "Fechar" -X 886 -Y 568 -Largura 98 -Altura 34 -Fantasma
    $btnFechar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    # Autoteste do próprio disco (SMART curto / estendido)
    $btnAutoLongo = New-BotaoJanela -Texto "Autodiagnóstico do disco" -X 176 -Y 568 -Largura 190 -Altura 34
    $btnAutoParar = New-BotaoJanela -Texto "Parar" -X 372 -Y 568 -Largura 70 -Altura 34 -Fantasma
    $btnAutoParar.Visible = $false
    $lblAuto = New-RotuloNeon -Texto "" -X 450 -Y 568 -Largura 430 -Altura 36 -Tamanho 8.5 -Apagado
    $ToolTip.SetToolTip($btnAutoLongo, "A controladora do disco se testa por dentro, inteira (o tempo vem do fabricante). Não apaga nada.")
    $w.Controls.AddRange(@($lblDisco, $cmb, $btnDiag, $cabecalho) + $cartoesInfo + @($cartaoAtrib, $cartaoSup, $btnCopiar, $btnAutoLongo, $btnAutoParar, $lblAuto, $btnFechar))

    $estado = @{ Job = $null; Cont = (New-Object 'long[]' 7); Feitas = 0; Bytes = [double]0; Inicio = $null; Modo = ''; Disco = $null; Erro = ''; Smart = $null
                 Celulas = @{}; Marcados = (New-Object System.Collections.ArrayList); AutoTeste = $null; Diag = $null; SemVerify = $null }
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 400
    $corStatus = { param([string]$st) switch ($st) { 'BOM' { $c.Verde } 'OK' { $c.Verde } 'ATENÇÃO' { $c.Ambar } 'RUIM' { $c.Vermelho } default { $c.Apagado } } }

    $pintarCelula = {
        param([int]$i, [System.Drawing.Color]$cor)
        $x = ($i % $colunasGrade) * $tamCelula; $y = [math]::Floor($i / $colunasGrade) * $tamCelula
        $pincel = New-Object System.Drawing.SolidBrush($cor)
        $caminho = [IdeiaInfo.Neon.Paleta]::Arredondado((New-Object System.Drawing.RectangleF($x, $y, ($tamCelula - 3), ($tamCelula - 3))), 2.5)
        $g.FillPath($pincel, $caminho)
        $caminho.Dispose(); $pincel.Dispose()
    }
    $limparGrade = {
        $g.Clear($c.Painel)
        for ($i = 0; $i -lt $celulas; $i++) { & $pintarCelula $i $c.Linha }
        $pic.Invalidate()
    }
    $mostrarTemp = {
        param($t)
        if ($t -ne $null) {
            $valoresInfo[1].Text = "$t °C"
            $valoresInfo[1].ForeColor = if ($t -gt 60) { $c.Vermelho } elseif ($t -gt 50) { $c.Ambar } else { $c.Texto }
        } else { $valoresInfo[1].Text = "—"; $valoresInfo[1].ForeColor = $c.Apagado }
    }
    # ----- Autoteste SMART -----
    $resultadoAuto = @{ 0 = @('BOM', 'PASSOU: o disco não encontrou nenhum erro.'); 1 = @('', 'Interrompido pelo computador.'); 2 = @('ATENÇÃO', 'Interrompido (reinício ou desligamento do disco).')
                        3 = @('RUIM', 'FALHOU: o disco não conseguiu terminar o teste (erro grave).'); 4 = @('RUIM', 'FALHOU: erro elétrico.')
                        5 = @('RUIM', 'FALHOU: erro mecânico (cabeça / motor).'); 6 = @('RUIM', 'FALHOU: erro de leitura na superfície.'); 7 = @('RUIM', 'FALHOU: dano físico (queda ou pancada).') }
    $atualizarAuto = {
        # Chamado a cada 3 s enquanto o autoteste roda (e uma vez ao escolher o disco)
        $sm = $estado.Smart; if (-not $sm) { return }
        $st = Get-StatusAutoTeste -Pnp $sm.Info.Pnp
        $temSmart = ($st -ne $null) -and ($sm.Info.Bus -notin 'NVMe', 'USB')
        $btnAutoLongo.Enabled = $temSmart -and -not $estado.Diag -and -not $estado.Job
        if (-not $st) { $lblAuto.Text = $(if ($sm.Info.Bus -in 'NVMe', 'USB') { "Autodiagnóstico: disponível só para HD/SSD SATA." } else { "" }); $lblAuto.ForeColor = $c.Apagado; return }
        $a = $estado.AutoTeste
        if ($st.Codigo -eq 15) {
            if (-not $a) { $estado.AutoTeste = @{ Inicio = Get-Date; Disco = $sm.Info.Modelo }; $a = $estado.AutoTeste }
            $lblAuto.Text = "Autodiagnóstico rodando dentro do disco: falta cerca de $($st.Restante)%."; $lblAuto.ForeColor = $c.Ciano
            $btnAutoParar.Visible = $true; $btnAutoLongo.Enabled = $false
            return
        }
        if ($a -and ((Get-Date) - $a.Inicio).TotalSeconds -lt 10) { $lblAuto.Text = "Autodiagnóstico iniciando..."; $lblAuto.ForeColor = $c.Ciano; return }
        $btnAutoParar.Visible = $false
        $r = $resultadoAuto[[int]$st.Codigo]; if (-not $r) { $r = @('RUIM', "FALHOU (código $($st.Codigo)).") }
        # sem teste nosso agora: código 0 também quer dizer "nunca rodou", então não dá para dizer "passou"
        $lblAuto.Text = $(if ($a) { "Autodiagnóstico terminou: $($r[1])" } elseif ($st.Codigo -eq 0) { "Último autodiagnóstico do disco: sem erro (ou nunca rodou)." } else { "Último autodiagnóstico do disco: $($r[1])" })
        if (-not $a -and $st.Codigo -eq 0) { $r = @('', '') }
        $lblAuto.ForeColor = $(if ($r[0]) { & $corStatus $r[0] } else { $c.Apagado })
        $btnAutoLongo.Text = "Autodiagnóstico (~$($st.Longo) min)"
        $ToolTip.SetToolTip($btnAutoLongo, "A controladora do disco se testa por dentro, inteira: cerca de $($st.Longo) min (tempo do fabricante). Não apaga nada.")
        if ($a) {
            Add-Log "Autodiagnóstico do disco ($($a.Disco)): $($r[1])" -Type $(switch ($r[0]) { 'BOM' { 'Success' } 'RUIM' { 'Error' } default { 'Warning' } })
            $estado.AutoTeste = $null
            if ($estado.Diag -and $estado.Diag.Atual -eq 'auto') { & $etapaFeita 'auto' $(if ($r[0]) { $r[0] } else { 'ATENÇÃO' }) $r[1] }
        }
    }
    $iniciarAuto = {
        param([int]$sub, [bool]$direto = $false)
        $sm = $estado.Smart; $d = $discos[$cmb.SelectedIndex]
        $st = Get-StatusAutoTeste -Pnp $sm.Info.Pnp
        if (-not $direto -and $st) {
            if (-not (Confirm-Acao "No autodiagnóstico, a controladora do disco testa o disco inteiro por dentro.`nTempo previsto pelo fabricante: cerca de $($st.Longo) min.`n`nNão apaga nada e o PC continua usável (fica um pouco mais lento).`nSe fechar a janela, o disco continua e o resultado aparece quando abrir de novo.`n`nComeçar?" "Autodiagnóstico do disco")) { return $false }
        }
        $cod = if ($st) { Invoke-AutoTesteSmart -Numero $d.Number -Sub $sub } else { -3 }
        if ($cod -ne 0) { $lblAuto.Text = "Este disco/controladora não aceitou o autodiagnóstico (código $cod)."; $lblAuto.ForeColor = $c.Ambar; return $false }
        $estado.AutoTeste = @{ Inicio = Get-Date; Disco = $sm.Info.Modelo }
        $btnAutoLongo.Enabled = $false; $btnAutoParar.Visible = $true
        $lblAuto.Text = "Autodiagnóstico iniciando..."; $lblAuto.ForeColor = $c.Ciano
        Add-Log "Autodiagnóstico do disco iniciado (Disco $($d.Number), cerca de $($st.Longo) min)."
        return $true
    }
    $btnAutoLongo.Add_Click({ [void](& $iniciarAuto 2) })
    $btnAutoParar.Add_Click({
        [void](Invoke-AutoTesteSmart -Numero $discos[$cmb.SelectedIndex].Number -Sub 0x7F)
        $estado.AutoTeste = @{ Inicio = (Get-Date).AddSeconds(-20); Disco = $estado.Smart.Info.Modelo }
        if ($estado.Diag) { $estado.Diag.Cancelado = $true }
        Add-Log "Autodiagnóstico do disco parado." -Type "Warning"
    })

    # Temperatura ao vivo: relê a cada 3 segundos (SMART ou log do NVMe), sem esperar o contador do Windows
    $timerTemp = New-Object System.Windows.Forms.Timer
    $timerTemp.Interval = 3000
    $timerTemp.Add_Tick({
        try { if ($estado.AutoTeste) { & $atualizarAuto } } catch {}
        try {
            $sm = $estado.Smart; if (-not $sm -or $cmb.SelectedIndex -lt 0) { return }
            $t = Get-TempAoVivo -Numero $discos[$cmb.SelectedIndex].Number -Bus $sm.Info.Bus -Pnp $sm.Info.Pnp
            if ($t -ne $null) { $sm.Info.Temp = $t; & $mostrarTemp $t; $ToolTip.SetToolTip($valoresInfo[1], "Atualiza sozinha a cada 3 segundos") }
        } catch {}
    })
    $mostrarSmart = {
        $d = $discos[$cmb.SelectedIndex]
        $w.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try { $estado.Smart = Get-SmartDisco -Numero $d.Number } finally { $w.Cursor = [System.Windows.Forms.Cursors]::Default }
        $sm = $estado.Smart; $inf = $sm.Info
        # cabeçalho
        $lblModelo.Text = $(if ($inf.Modelo) { $inf.Modelo } else { "$($d.FriendlyName)" })
        $lblDetalhe.Text = (@($inf.Tipo, $inf.Bus, "$($inf.TamanhoGB) GB", $(if ($inf.Serial) { "Serial $($inf.Serial)" })) | Where-Object { $_ -and $_ -ne 'Unspecified' }) -join '  ·  '
        $chipSaude.Text = $sm.Status; $chipSaude.Cor = & $corStatus $sm.Status
        $chipSaude.Left = 466 - $chipSaude.Width
        $lblModelo.Width = $chipSaude.Left - 22; $lblDetalhe.Width = $chipSaude.Left - 22
        if ($sm.Motivos.Count) { $lblMotivos.Text = ($sm.Motivos -join ', '); $lblMotivos.ForeColor = & $corStatus $(if ($sm.Status -eq 'BOM') { 'ATENÇÃO' } else { $sm.Status }) }
        else { $lblMotivos.Text = "Nenhum problema encontrado no SMART."; $lblMotivos.ForeColor = $c.Apagado }
        # cartõezinhos
        $hd = $inf.Tipo -eq 'HDD'
        $cartoesInfo[0].Titulo = $(if ($hd) { 'Saúde do HD' } else { 'Vida restante' })
        if ($hd -and $inf.Nota -ne $null) {
            $ruins = [long]0; foreach ($a in $sm.Atributos) { if ($a.Id -in 5, 197, 198) { $ruins += $a.Bruto } }
            $cv = if ($inf.Nota -lt 60) { $c.Vermelho } elseif ($inf.Nota -lt 90) { $c.Ambar } else { $c.Verde }
            $valoresInfo[0].Text = "$($inf.Nota)%"; $valoresInfo[0].ForeColor = $cv
            $barraVida.Visible = $true; $barraVida.Valor = $inf.Nota; $barraVida.Cor = $cv; $barraVida.Cor2 = $cv
            $ToolTip.SetToolTip($valoresInfo[0], "$ruins setores com defeito. Motivo da nota: $($inf.NotaMotivo)")
        } elseif ($hd) {
            $valoresInfo[0].Text = "—"; $valoresInfo[0].ForeColor = $c.Apagado; $barraVida.Visible = $false
        } elseif ($inf.Vida -ne $null) {
            $valoresInfo[0].Text = "$($inf.Vida)%"
            $cv = if ($inf.Vida -le 10) { $c.Vermelho } elseif ($inf.Vida -le 30) { $c.Ambar } else { $c.Verde }
            $valoresInfo[0].ForeColor = $cv; $barraVida.Visible = $true; $barraVida.Valor = $inf.Vida; $barraVida.Cor = $cv; $barraVida.Cor2 = $cv
            $ToolTip.SetToolTip($valoresInfo[0], "Desgaste $(100 - $inf.Vida)% ($($inf.VidaFonte))")
        } else { $valoresInfo[0].Text = "não informa"; $valoresInfo[0].ForeColor = $c.Apagado; $barraVida.Visible = $false }
        & $mostrarTemp $inf.Temp
        if ($inf.Horas -ne $null) { $valoresInfo[2].Text = ("{0:N0} h" -f $inf.Horas); $valoresInfo[2].ForeColor = $c.Texto; $ToolTip.SetToolTip($valoresInfo[2], ("cerca de {0:N0} dias ligado" -f ($inf.Horas / 24))) }
        else { $valoresInfo[2].Text = "—"; $valoresInfo[2].ForeColor = $c.Apagado }
        if ($inf.VezesLigado -ne $null) { $valoresInfo[3].Text = ("{0:N0}" -f $inf.VezesLigado); $valoresInfo[3].ForeColor = $c.Texto } else { $valoresInfo[3].Text = "—"; $valoresInfo[3].ForeColor = $c.Apagado }
        $cx = $inf.Conexao
        if ($cx -and $cx.Atual -ge 1 -and $cx.Atual -le 3) {
            $valoresInfo[4].Text = @{ 1 = 'SATA I'; 2 = 'SATA II'; 3 = 'SATA III' }[$cx.Atual]
            $valoresInfo[4].ForeColor = if ($cx.Atual -lt $cx.Max) { $c.Ambar } else { $c.Verde }
            $ToolTip.SetToolTip($valoresInfo[4], $cx.Texto)
        } else { $valoresInfo[4].Text = $(if ($inf.Bus) { $inf.Bus } else { '—' }); $valoresInfo[4].ForeColor = $c.Texto }
        $valoresInfo[5].Text = switch ($inf.SaudeWin) { 'Healthy' { 'Saudável' } 'Warning' { 'Aviso' } 'Unhealthy' { 'Com defeito' } default { '—' } }
        $valoresInfo[5].ForeColor = switch ($inf.SaudeWin) { 'Healthy' { $c.Verde } 'Warning' { $c.Ambar } 'Unhealthy' { $c.Vermelho } default { $c.Apagado } }
        # tabela de atributos
        $grade.Rows.Clear()
        $suave = & $mistura $c.Texto $c.Apagado 0.55
        foreach ($a in $sm.Atributos) {
            $n = $grade.Rows.Add(@('●', $a.Id, $a.Nome, $a.Atual, $a.Pior, $a.Limite, ('{0:N0}' -f $a.Bruto)))
            $row = $grade.Rows[$n]
            $corBola = if ($a.Situacao -eq 'RUIM') { $c.Vermelho } elseif ($a.Situacao -eq 'ATENÇÃO') { $c.Ambar } elseif ($a.Critico) { $c.Verde } else { $c.Painel }
            $row.Cells[0].Style.ForeColor = $corBola; $row.Cells[0].Style.SelectionForeColor = $corBola
            if ($a.Situacao) { $row.DefaultCellStyle.ForeColor = & $corStatus $a.Situacao; $row.DefaultCellStyle.SelectionForeColor = & $corStatus $a.Situacao }
            elseif (-not $a.Critico) { $row.DefaultCellStyle.ForeColor = $suave; $row.DefaultCellStyle.SelectionForeColor = $suave }
        }
        if ($sm.Atributos.Count -eq 0) {
            [void]$grade.Rows.Add(@('', '', 'SMART detalhado não disponível (comum em NVMe e HD por USB)', '', '', '', ''))
        }
        $grade.ClearSelection()
    }
    $piorDaCelula = { param($cc) if ($cc[6] -gt 0) { return 6 }; $m = 0; for ($f = 0; $f -lt 6; $f++) { if ($cc[$f] -gt 0) { $m = $f } }; return $m }
    $resumoSuperficie = {
        $erros = $estado.Cont[6]; $lentos = $estado.Cont[5]; $medios = $estado.Cont[4]
        $fracos = @($estado.Marcados | Where-Object { $_.Faixa -ne 1 -and $_.Tent -gt 1 }).Count
        $moment = @($estado.Marcados | Where-Object { $_.Momentaneo }).Count
        $extra = ''
        if ($fracos) { $extra += " $fracos setor(es) fraco(s) (só leram relendo)." }
        if ($moment) { $extra += " $moment travada(s) momentânea(s) descartada(s) na releitura." }
        if ($estado.Marcados.Count) { $extra += ' Lista (LBA) no Copiar resultado.' }
        if ($erros -gt 0) { return @("RUIM", "$erros bad block(s): não leram nem relendo 3 vezes. Faça backup e troque o disco.$extra") }
        if ($fracos -gt 0) { return @("ATENÇÃO", "Setores fracos encontrados: o disco está começando a falhar. Faça backup.$extra") }
        if ($lentos -gt 5) { return @("ATENÇÃO", "$lentos blocos muito lentos (> 500 ms), confirmados na releitura. Sinal de setores fracos.$extra") }
        if ($lentos -gt 0 -or $medios -gt 10) { return @("OK", "Sem erros. Alguns blocos lentos ($lentos > 500 ms, $medios < 500 ms).$extra") }
        return @("BOM", "Nenhum erro de leitura e nenhum bloco lento.$extra")
    }
    $finalizar = {
        param([string]$motivo)
        $timer.Stop()
        if ($estado.Job) { Stop-Job $estado.Job -ErrorAction SilentlyContinue; Remove-Job $estado.Job -Force -ErrorAction SilentlyContinue; $estado.Job = $null }
        $btnParar.Enabled = $false
        if (-not $estado.Diag) { & $travar $false }
        $chipSup.Visible = $true
        $nomeModo = $nomesEtapa[$estado.Modo]
        if ($estado.SemVerify) {
            $chipSup.Text = 'Verificação: indisponível'; $chipSup.Cor = $c.Apagado
            $lblVeredito.Text = "Este disco/controladora não aceita a verificação (comum em NVMe, USB e RAID; código $($estado.SemVerify)). Use a Leitura completa."; $lblVeredito.ForeColor = $c.Texto
            if ($estado.Diag) { & $etapaFeita $estado.Modo '' 'não disponível neste disco' }
            return
        }
        if ($estado.Erro) {
            $chipSup.Text = 'ERRO'; $chipSup.Cor = $c.Vermelho
            $lblVeredito.Text = "Não foi possível testar: $($estado.Erro)"; $lblVeredito.ForeColor = $c.Texto
            Add-Log "Teste de disco: $($estado.Erro)" -Type "Error"
            if ($estado.Diag) { & $etapaFeita $estado.Modo 'ATENÇÃO' "não terminou ($($estado.Erro))" }
            return
        }
        $r = & $resumoSuperficie
        $pref = if ($motivo -eq 'parado') { "Teste interrompido ($([math]::Floor($estado.Feitas * 100 / $celulas))%). " } else { "" }
        $chipSup.Text = "$($nomeModo): $($r[0])"; $chipSup.Cor = & $corStatus $r[0]
        $lblVeredito.Text = "$pref$($r[1])"; $lblVeredito.ForeColor = $c.Texto
        $tipoLog = switch ($r[0]) { 'RUIM' { 'Error' } 'ATENÇÃO' { 'Warning' } default { 'Success' } }
        Add-Log "$nomeModo completa (Disco $($estado.Disco)): $($r[0]), bad blocks $($estado.Cont[6]), lentos $($estado.Cont[5]). SMART: $($estado.Smart.Status)." -Type $tipoLog
        if ($estado.Diag) {
            if ($motivo -eq 'parado') { $estado.Diag.Cancelado = $true }
            & $etapaFeita $estado.Modo $r[0] "$pref$($r[1])"
        }
    }
    # ----- Diagnóstico completo: SMART + verificação + leitura + autodiagnóstico, um depois do outro -----
    $nomesEtapa = @{ 'leitura' = 'Leitura'; 'verificação' = 'Verificação'; 'auto' = 'Autodiagnóstico' }
    $travar = {
        param([bool]$t)
        $btnRapido.Enabled = -not $t; $btnCompleto.Enabled = -not $t; $btnDiag.Enabled = -not $t; $cmb.Enabled = -not $t
        if ($t) { $btnAutoLongo.Enabled = $false }
        elseif ($lblAuto.Text -like "Autodiagnóstico terminou*") { $btnAutoLongo.Enabled = $true }   # não apaga o resultado que acabou de sair
        else { try { & $atualizarAuto } catch {} }
    }
    $etapaFeita = {
        param([string]$etapa, [string]$st, [string]$texto)
        $dg = $estado.Diag; if (-not $dg) { return }
        $dg.Resultados[$etapa] = @{ Status = $st; Texto = $texto; Cont = $(if ($etapa -ne 'auto') { $estado.Cont.Clone() } else { $null })
                                     Marcados = $(if ($etapa -ne 'auto') { @($estado.Marcados | Where-Object { -not $_.Momentaneo }) } else { @() }) }
        if ($dg.Cancelado) { & $concluirDiag; return }
        & $proximaEtapa
    }
    $proximaEtapa = {
        $dg = $estado.Diag
        while ($dg.Fila.Count) {
            $e = $dg.Fila[0]; $dg.Fila.RemoveAt(0); $dg.Atual = $e
            $dg.Numero++
            $lblDiagEtapa = "Diagnóstico completo: etapa $($dg.Numero) de $($dg.Total) ($($nomesEtapa[$e]))"
            Add-Log $lblDiagEtapa
            if ($e -eq 'auto') {
                $lblStatus.Text = "$($lblDiagEtapa): rodando dentro do disco..."
                if (& $iniciarAuto 2 $true) { return }
                $dg.Resultados['auto'] = @{ Status = ''; Texto = 'não disponível neste disco'; Cont = $null; Marcados = @() }
                continue
            }
            & $iniciar $e $true
            return
        }
        & $concluirDiag
    }
    $concluirDiag = {
        $dg = $estado.Diag; $estado.Diag = $null
        if (-not $dg) { return }
        $peso = @{ 'RUIM' = 3; 'ATENÇÃO' = 2; 'OK' = 1; 'BOM' = 0 }
        $geral = 'BOM'
        $lista = @()
        $sm = $estado.Smart; $inf = $sm.Info
        $todos = @($sm.Status)
        $lista += "SMART: $($sm.Status)"
        if ($inf.Nota -ne $null) { $lista += "Saúde do HD: $($inf.Nota)%"; $todos += $(if ($inf.Nota -lt 60) { 'RUIM' } elseif ($inf.Nota -lt 90) { 'ATENÇÃO' } else { 'BOM' }) }
        elseif ($inf.Vida -ne $null) { $lista += "Vida: $($inf.Vida)%" }
        foreach ($e in 'verificação', 'leitura', 'auto') {
            $r = $dg.Resultados[$e]; if (-not $r) { continue }
            $lista += "$($nomesEtapa[$e]): $(if ($r.Status) { $r.Status } else { $r.Texto })"
            $todos += $r.Status
        }
        foreach ($x in $todos) { if ($x -and $peso.ContainsKey($x) -and $peso[$x] -gt $peso[$geral]) { $geral = $x } }
        if ($geral -eq 'OK') { $geral = 'BOM' }
        $dur = (Get-Date) - $dg.Inicio
        $dg.Geral = $geral; $dg.Lista = $lista; $dg.Duracao = $(if ($dur.TotalHours -ge 1) { "{0}h{1:00}min" -f [math]::Floor($dur.TotalHours), $dur.Minutes } else { "{0} min" -f [math]::Max(1, [math]::Round($dur.TotalMinutes)) })
        $estado.UltimoDiag = $dg
        $chipSup.Visible = $true; $chipSup.Text = "Diagnóstico: $geral"; $chipSup.Cor = & $corStatus $geral
        $lblVeredito.Text = $(if ($dg.Cancelado) { 'Interrompido. ' } else { '' }) + ($lista -join '  ·  ') + "  ·  Detalhes no Copiar resultado."
        $lblVeredito.ForeColor = $c.Texto
        $lblStatus.Text = "Diagnóstico completo $(if ($dg.Cancelado) { 'interrompido' } else { 'concluído' }) em $($dg.Duracao)."
        & $travar $false
        Add-Log "Diagnóstico completo (Disco $($estado.Disco)): $geral - $($lista -join ', ')" -Type $(switch ($geral) { 'RUIM' { 'Error' } 'ATENÇÃO' { 'Warning' } default { 'Success' } })
    }
    $btnDiag.Add_Click({
        $d = $discos[$cmb.SelectedIndex]; $sm = $estado.Smart
        $st = Get-StatusAutoTeste -Pnp $sm.Info.Pnp
        $sata = $st -and $sm.Info.Bus -notin 'NVMe', 'USB'
        $ssd = "$($fisicos["$($d.Number)"].MediaType)" -eq 'SSD'
        # Em SSD a verificação é até 10x mais lenta que a leitura (o controlador confere setor por setor sem acelerar)
        # e a leitura já passa pela mesma memória: fica de fora do diagnóstico.
        $verif = $sata -and -not $ssd
        $fila = @(); if ($verif) { $fila += 'verificação' }; $fila += 'leitura'; if ($sata) { $fila += 'auto' }
        $minTotal = (& $estimarMin $d 'leitura') + $(if ($verif) { & $estimarMin $d 'verificação' } else { 0 }) + $(if ($sata) { $st.Longo } else { 0 })
        $tempo = "cerca de $(& $textoTempo $minTotal)"
        $passos = @('1. Análise do SMART e nota de saúde (na hora)')
        $n = 2
        if ($verif) { $passos += "$n. Verificação completa: o disco confere cada setor por dentro"; $n++ }
        $passos += "$n. Leitura completa: o Windows lê o disco inteiro (testa também cabo e porta)"; $n++
        if ($sata) { $passos += "$n. Autodiagnóstico: a controladora do disco se testa (~$($st.Longo) min)" }
        else { $passos += '(Verificação e autodiagnóstico não estão disponíveis neste disco: NVMe/USB/RAID.)' }
        if ($sata -and $ssd) { $passos += '(Verificação fica de fora em SSD: a leitura já cobre a mesma memória e é até 10x mais rápida.)' }
        if (-not (Confirm-Acao "DIAGNÓSTICO COMPLETO do Disco $($d.Number) ($('{0:N0}' -f ($d.Size / 1GB)) GB)`n`nFaz todos os testes disponíveis, um depois do outro:`n$($passos -join "`n")`n`nTempo estimado: $tempo (depende do disco e da conexão).`nNenhum teste grava no disco. No fim sai um veredito único para o laudo.`n`nComeçar?" "Diagnóstico completo")) { return }
        $estado.Diag = @{ Fila = (New-Object System.Collections.ArrayList); Resultados = @{}; Atual = ''; Cancelado = $false; Inicio = (Get-Date); Numero = 0; Total = $fila.Count }
        foreach ($e in $fila) { [void]$estado.Diag.Fila.Add($e) }
        $estado.UltimoDiag = $null
        & $travar $true
        Add-Log "Diagnóstico completo iniciado (Disco $($d.Number))."
        & $proximaEtapa
    })

    $timer.Add_Tick({
        if (-not $estado.Job) { return }
        foreach ($item in @(Receive-Job -Job $estado.Job -ErrorAction SilentlyContinue 2>&1)) {
            if ($item -is [System.Management.Automation.ErrorRecord]) { $estado.Erro = $item.Exception.Message; continue }
            $s = "$item"
            if ($s.StartsWith('C|')) {
                $p = $s.Split('|')
                $i = [int]$p[1]
                $vals = @($p[2..($p.Count - 1)] | ForEach-Object { [double]::Parse($_, [System.Globalization.CultureInfo]::InvariantCulture) })
                # vals: 0 maior tempo, 1 erros, 2..7 faixas de tempo, 8 blocos lidos, 9 bytes lidos
                for ($f = 0; $f -lt 6; $f++) { $estado.Cont[$f] += [long]$vals[2 + $f] }
                $estado.Cont[6] += [long]$vals[1]
                $estado.Bytes += $vals[9]
                $cc = New-Object 'long[]' 7
                for ($f = 0; $f -lt 6; $f++) { $cc[$f] = [long]$vals[2 + $f] }; $cc[6] = [long]$vals[1]
                $estado.Celulas[$i] = $cc
                & $pintarCelula $i $corFaixa[(& $piorDaCelula $cc)]
                $estado.Feitas++
            } elseif ($s.StartsWith('M|')) {
                # bloco marcado: célula, posição (bytes), faixa (1 = bad block, 6/7 = lento), ms, tentativas
                $p = $s.Split('|'); $inv = [System.Globalization.CultureInfo]::InvariantCulture
                [void]$estado.Marcados.Add(@{ Celula = [int]$p[1]; Pos = [long][double]::Parse($p[2], $inv); Faixa = [int]$p[3]; Ms = [double]::Parse($p[4], $inv); Tent = [int]$p[5]; Momentaneo = $false })
            } elseif ($s.StartsWith('P|')) {
                $lblStatus.Text = "Conferindo de novo $($s.Substring(2)) bloco(s) lento(s) para separar travada momentânea de setor fraco..."
            } elseif ($s.StartsWith('A|')) {
                # releitura saiu rápida: era travada momentânea. Tira da faixa lenta e põe na faixa certa.
                $p = $s.Split('|'); $i = [int]$p[1]; $fv = [int]$p[2] - 2; $pos = [long]$p[3]
                $ms2 = [double]::Parse($p[4], [System.Globalization.CultureInfo]::InvariantCulture)
                $fn = if ($ms2 -lt 5) { 0 } elseif ($ms2 -lt 20) { 1 } elseif ($ms2 -lt 50) { 2 } else { 3 }
                $estado.Cont[$fv]--; $estado.Cont[$fn]++
                $cc = $estado.Celulas[$i]; if ($cc) { $cc[$fv]--; $cc[$fn]++; & $pintarCelula $i $corFaixa[(& $piorDaCelula $cc)] }
                foreach ($m in $estado.Marcados) { if ($m.Pos -eq $pos) { $m.Momentaneo = $true } }
            } elseif ($s.StartsWith('SEMVERIFY|')) { $estado.SemVerify = $s.Substring(10)
            } elseif ($s.StartsWith('ERRO|')) { $estado.Erro = $s.Substring(5) }
        }
        $pic.Invalidate()
        $barra.Valor = [math]::Min($celulas, $estado.Feitas)
        for ($f = 0; $f -lt 7; $f++) { $n = $estado.Cont[$f]; $legendas[$f].Text = $(if ($n -ge 1000000) { "{0:N1} mi" -f ($n / 1e6) } elseif ($n -ge 10000) { "{0:N0} mil" -f [math]::Floor($n / 1000) } else { "$n" }) }
        $seg = ((Get-Date) - $estado.Inicio).TotalSeconds
        if ($estado.Feitas -gt 0 -and $seg -gt 0) {
            $resta = [TimeSpan]::FromSeconds($seg * ($celulas - $estado.Feitas) / $estado.Feitas)
            $lblStatus.Text = "{0}%  ·  {1:N0} MB/s  ·  falta cerca de {2}" -f [math]::Floor($estado.Feitas * 100 / $celulas), ($estado.Bytes / 1MB / $seg), $(if ($resta.TotalHours -ge 1) { "{0}h{1:00}min" -f [math]::Floor($resta.TotalHours), $resta.Minutes } else { "{0} min {1:00} s" -f $resta.Minutes, $resta.Seconds })
        }
        if ($estado.Erro -or ($estado.Job.State -in @('Completed', 'Failed', 'Stopped') -and -not $estado.Job.HasMoreData)) {
            if ($estado.Feitas -ge $celulas) { $lblStatus.Text = "Concluído em {0}  ·  média {1:N0} MB/s" -f $(if ($seg -ge 60) { "{0:N0} min" -f ($seg / 60) } else { "{0:N0} s" -f $seg }), ($estado.Bytes / 1MB / [math]::Max(1, $seg)) }
            & $finalizar $(if ($estado.Feitas -ge $celulas) { 'fim' } else { 'parado' })
        }
    })

    $leitura = {
        param($numero, $tamanho, $modo, $celulas, $setor)
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
public static class LeitorDisco {
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern SafeFileHandle CreateFile(string nome, uint acesso, uint compart, IntPtr seg, uint disp, uint flags, IntPtr modelo);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFilePointerEx(SafeFileHandle h, long dist, out long novo, uint metodo);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool ReadFile(SafeFileHandle h, IntPtr buf, int n, out int lidos, IntPtr ov);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr VirtualAlloc(IntPtr end, UIntPtr tam, uint tipo, uint prot);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool DeviceIoControl(SafeFileHandle h, uint codigo, byte[] entrada, int tamEntrada, byte[] saida, int tamSaida, out int devolvido, IntPtr ov);
    static IntPtr buffer = IntPtr.Zero;
    static byte[] apt;
    // Para a verificação (comando ATA direto no disco) o Windows exige abrir com leitura e gravação; nada é gravado.
    public static SafeFileHandle AbrirComando(int disco) {
        SafeFileHandle h = CreateFile(@"\\.\PhysicalDrive" + disco, 0xC0000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero);
        UltimoErro = Marshal.GetLastWin32Error();
        return h;
    }
    // READ VERIFY SECTORS EXT (0x42): o disco confere os setores por dentro, sem mandar os dados pelo cabo.
    // Devolve ms; -1 = o disco acusou erro nesses setores; -2 = o comando não passou (NVMe, USB, controladora).
    public static double Verificar(SafeFileHandle h, long lba, int setores) {
        int tam = IntPtr.Size == 8 ? 48 : 40, tf = tam - 8, pf = tam - 16;
        if (apt == null) apt = new byte[tam];
        Array.Clear(apt, 0, tam);
        BitConverter.GetBytes((ushort)tam).CopyTo(apt, 0);
        BitConverter.GetBytes((ushort)(0x01 | 0x08)).CopyTo(apt, 2);   // DRDY + comando de 48 bits, sem dados
        BitConverter.GetBytes(30).CopyTo(apt, 12);
        apt[pf + 1] = (byte)(setores >> 8); apt[pf + 2] = (byte)(lba >> 24); apt[pf + 3] = (byte)(lba >> 32); apt[pf + 4] = (byte)(lba >> 40);
        apt[tf + 1] = (byte)setores; apt[tf + 2] = (byte)lba; apt[tf + 3] = (byte)(lba >> 8); apt[tf + 4] = (byte)(lba >> 16);
        apt[tf + 5] = 0x40; apt[tf + 6] = 0x42;
        var sw = System.Diagnostics.Stopwatch.StartNew();
        int dev;
        if (!DeviceIoControl(h, 0x4D02C, apt, tam, apt, tam, out dev, IntPtr.Zero)) { UltimoErro = Marshal.GetLastWin32Error(); return -2; }
        double ms = sw.Elapsed.TotalMilliseconds;
        if ((apt[tf + 6] & 0x01) != 0) return -1;
        return ms;
    }
    public static double Medir(SafeFileHandle h, long pos, int bloco, int setor, bool verificar) {
        if (!verificar) return Ler(h, pos, bloco);
        double ms = Verificar(h, pos / setor, bloco / setor);
        return ms == -2 ? -1 : ms;
    }
    public static int UltimoErro;
    public static SafeFileHandle Abrir(int disco, int bloco) {
        if (buffer == IntPtr.Zero) buffer = VirtualAlloc(IntPtr.Zero, (UIntPtr)(uint)bloco, 0x3000, 0x04);
        // Somente leitura, sem cache do Windows (FILE_FLAG_NO_BUFFERING)
        SafeFileHandle h = CreateFile(@"\\.\PhysicalDrive" + disco, 0x80000000, 3, IntPtr.Zero, 3, 0x20000000, IntPtr.Zero);
        UltimoErro = Marshal.GetLastWin32Error();
        return h;
    }
    public static double Ler(SafeFileHandle h, long pos, int n) {
        var sw = System.Diagnostics.Stopwatch.StartNew();
        long novo; int lidos;
        if (!SetFilePointerEx(h, pos, out novo, 0)) return -1;
        if (!ReadFile(h, buffer, n, out lidos, IntPtr.Zero) || lidos != n) return -1;
        return sw.Elapsed.TotalMilliseconds;
    }
    // Blocos marcados nesta faixa (lentos >= 150 ms, fracos e bad blocks): posição em bytes, faixa (6/7 = lento, 1 = erro), ms, tentativas
    public static System.Collections.Generic.List<double[]> Marcados = new System.Collections.Generic.List<double[]>();
    // Lê uma faixa do disco. amostras = 0 lê tudo; > 0 lê só alguns blocos espalhados.
    // Devolve: 0 maior tempo, 1 erros, 2..7 faixas (<5, <20, <50, <150, <500, >=500 ms), 8 blocos, 9 bytes
    public static double[] LerFaixa(SafeFileHandle h, long inicio, long fim, int bloco, int amostras) { return MedirFaixa(h, inicio, fim, bloco, amostras, 512, false); }
    public static double[] MedirFaixa(SafeFileHandle h, long inicio, long fim, int bloco, int amostras, int setor, bool verificar) {
        double[] r = new double[10];
        Marcados.Clear();
        long total = (fim - inicio) / bloco; if (total < 1) total = 1;
        long passos = amostras > 0 ? Math.Min((long)amostras, total) : total;
        for (long i = 0; i < passos; i++) {
            long idx = amostras > 0 ? (i * total / passos) : i;
            long pos = inicio + idx * bloco;
            double ms = Medir(h, pos, bloco, setor, verificar);
            int tentativas = 1;
            // erro de leitura: tenta mais 2 vezes (o cache do disco não tem esse dado, então a releitura é de verdade).
            // Se ler numa das tentativas, é setor FRACO (conta como bloco > 500 ms), não bad block.
            while (ms < 0 && tentativas < 3) { tentativas++; ms = Medir(h, pos, bloco, setor, verificar); }
            if (ms < 0) { r[1]++; Marcados.Add(new double[] { pos, 1, -1, tentativas }); continue; }
            if (tentativas > 1) ms = Math.Max(ms, 500);
            if (ms > r[0]) r[0] = ms;
            int f = ms < 5 ? 2 : ms < 20 ? 3 : ms < 50 ? 4 : ms < 150 ? 5 : ms < 500 ? 6 : 7;
            r[f]++; r[8]++; r[9] += bloco;
            if (f >= 6) Marcados.Add(new double[] { pos, f, ms, tentativas });
        }
        return r;
    }
}
'@
        $bloco = 131072   # 128 KB (256 setores), como os programas de teste de superfície
        if (-not $setor -or $setor -lt 512) { $setor = 512 }
        $verificar = ($modo -eq 'verificação')
        $h = if ($verificar) { [LeitorDisco]::AbrirComando($numero) } else { [LeitorDisco]::Abrir($numero, $bloco) }
        if ($h.IsInvalid) { "ERRO|não consegui abrir o disco $numero (código $([LeitorDisco]::UltimoErro))."; return }
        if ($verificar -and [LeitorDisco]::Verificar($h, 0, [int]($bloco / $setor)) -eq -2) { "SEMVERIFY|$([LeitorDisco]::UltimoErro)"; $h.Close(); return }
        try {
            $porCelula = [long]([math]::Floor($tamanho / $celulas / $bloco)) * $bloco
            $ultimo = [long]([math]::Floor($tamanho / $bloco)) * $bloco
            $amostras = 0
            $lentos = New-Object System.Collections.ArrayList
            for ($i = 0; $i -lt $celulas; $i++) {
                $ini = $i * $porCelula
                $fim = if ($i -eq $celulas - 1) { $ultimo } else { $ini + $porCelula }
                $r = [LeitorDisco]::MedirFaixa($h, $ini, $fim, $bloco, $amostras, $setor, $verificar)
                "C|$i|" + ($r -join '|')
                foreach ($m in [LeitorDisco]::Marcados) {
                    "M|$i|" + (($m | ForEach-Object { $_.ToString([System.Globalization.CultureInfo]::InvariantCulture) }) -join '|')
                    if ($m[1] -ge 6 -and $m[3] -eq 1) { [void]$lentos.Add(@($i, [long]$m[0], [int]$m[1])) }
                }
            }
            # Segunda passada: relê os blocos lentos no fim. A essa altura o cache do próprio disco já foi trocado
            # por outras leituras, então a releitura é de verdade. Se agora sair rápido, foi travada momentânea (Windows/uso).
            # Os últimos 512 MB lidos ficam de fora (ainda podem estar no cache do disco).
            if ($lentos.Count) {
                "P|$($lentos.Count)"
                $limite = $ultimo - 512MB
                foreach ($x in @($lentos | Select-Object -First 3000)) {
                    if ($x[1] -ge $limite) { continue }
                    $ms2 = [LeitorDisco]::Medir($h, $x[1], $bloco, $setor, $verificar)
                    if ($ms2 -ge 0 -and $ms2 -lt 150) { "A|$($x[0])|$($x[2])|$($x[1])|" + $ms2.ToString([System.Globalization.CultureInfo]::InvariantCulture) }
                }
            }
        } finally { $h.Close() }
    }

    $iniciar = {
        param([string]$modo, [bool]$direto = $false)
        $d = $discos[$cmb.SelectedIndex]
        if (-not $direto) {
            $tipo = "$($fisicos["$($d.Number)"].MediaType)"
            $est = "cerca de $(& $textoTempo (& $estimarMin $d $modo))"
            $como = if ($modo -eq 'verificação') { "A verificação completa faz o próprio disco conferir cada setor por dentro ($('{0:N0}' -f ($d.Size / 1GB)) GB), sem mandar os dados pelo cabo." } else { "A leitura completa lê o disco inteiro pelo Windows ($('{0:N0}' -f ($d.Size / 1GB)) GB), bloco por bloco." }
            if ($modo -eq 'verificação' -and $tipo -eq 'SSD') { $como += "`n`nATENÇÃO: em SSD a verificação é até 10x mais lenta que a leitura (o SSD confere setor por setor sem acelerar). Para SSD, a Leitura completa acha os mesmos problemas bem mais rápido." }
            if (-not (Confirm-Acao "$como`nEstimativa: $est (depende do disco e da conexão).`nNão grava nada no disco.`n`nComeçar?" "$($nomesEtapa[$modo]) completa")) { return }
        }
        $estado.SemVerify = $null; $estado.UltimoDiag = $(if ($estado.Diag) { $null } else { $estado.UltimoDiag })
        $estado.Cont = New-Object 'long[]' 7; $estado.Feitas = 0; $estado.Bytes = [double]0; $estado.Erro = ''
        $estado.Celulas = @{}; $estado.Marcados = New-Object System.Collections.ArrayList
        $estado.Modo = $modo; $estado.Disco = $d.Number; $estado.Inicio = Get-Date
        & $limparGrade
        $barra.Valor = 0; $lblVeredito.Text = ""; $chipSup.Visible = $false
        $lblStatus.Text = $(if ($estado.Diag) { "Diagnóstico completo: etapa $($estado.Diag.Numero) de $($estado.Diag.Total) ($($nomesEtapa[$modo]))..." } else { "Iniciando a $($nomesEtapa[$modo].ToLower()) completa do Disco $($d.Number)..." })
        for ($f = 0; $f -lt 7; $f++) { $legendas[$f].Text = "0" }
        & $travar $true; $btnParar.Enabled = $true
        $setor = [int]$d.LogicalSectorSize; if ($setor -lt 512) { $setor = 512 }
        $estado.Job = Start-Job -ScriptBlock $leitura -ArgumentList $d.Number, ([long]$d.Size), $modo, $celulas, $setor
        Add-Log "$($nomesEtapa[$modo]) completa iniciada (Disco $($d.Number))."
        $timer.Start()
    }

    $btnRapido.Add_Click({ & $iniciar 'leitura' })
    $btnCompleto.Add_Click({ & $iniciar 'verificação' })
    $btnParar.Add_Click({ if ($estado.Diag) { $estado.Diag.Cancelado = $true }; if ($estado.Job) { Stop-Job $estado.Job -ErrorAction SilentlyContinue } })
    $btnCopiar.Add_Click({
        $sm = $estado.Smart
        $t = "TESTE DE DISCO - $env:COMPUTERNAME - $(Get-Date -Format 'dd/MM/yyyy HH:mm')`r`n$($cmb.Text)`r`nSaúde (SMART): $($sm.Status)" + $(if ($sm.Motivos.Count) { " - " + ($sm.Motivos -join ', ') } else { '' }) + "`r`n`r`n$($sm.Texto)`r`n" + $(if ($lblAuto.Text) { "$($lblAuto.Text)`r`n" } else { '' })
        $dg = $estado.UltimoDiag
        if ($dg) {
            $t += "`r`nDIAGNÓSTICO COMPLETO: $($dg.Geral)$(if ($dg.Cancelado) { ' (interrompido)' })  -  duração $($dg.Duracao)`r`n"
            foreach ($e in 'verificação', 'leitura', 'auto') {
                $r = $dg.Resultados[$e]; if (-not $r) { continue }
                $t += "`r`n[$($nomesEtapa[$e])] $(if ($r.Status) { "$($r.Status) - " })$($r.Texto)`r`n"
                if ($r.Cont) { $t += ((0..6 | ForEach-Object { "$($nomesFaixa[$_]): $($r.Cont[$_])" }) -join '  |  ') + "`r`n" }
                foreach ($m in @($r.Marcados | Select-Object -First 150)) {
                    $tipo = if ($m.Faixa -eq 1) { 'BAD BLOCK' } elseif ($m.Tent -gt 1) { "FRACO (tentativa $($m.Tent))" } else { "LENTO ({0:N0} ms)" -f $m.Ms }
                    $t += ("  LBA {0,14:N0}  -  {1}`r`n" -f [long]($m.Pos / 512), $tipo)
                }
            }
        } elseif ($chipSup.Visible) {
            $t += "`r`n$($chipSup.Text) - $($lblVeredito.Text)`r`n" + ((0..6 | ForEach-Object { "$($nomesFaixa[$_]): $($estado.Cont[$_])" }) -join '  |  ') + "`r`n"
            $lista = @($estado.Marcados | Where-Object { -not $_.Momentaneo })
            if ($lista.Count) {
                $t += "`r`nBLOCOS COM PROBLEMA (LBA = setor de 512 bytes; cada bloco tem 256 setores)`r`n"
                foreach ($m in @($lista | Select-Object -First 300)) {
                    $tipo = if ($m.Faixa -eq 1) { 'BAD BLOCK (não leu em 3 tentativas)' } elseif ($m.Tent -gt 1) { "FRACO (leu na tentativa $($m.Tent))" } else { "LENTO ({0:N0} ms)" -f $m.Ms }
                    $t += ("  LBA {0,14:N0}  -  {1}`r`n" -f [long]($m.Pos / 512), $tipo)
                }
                if ($lista.Count -gt 300) { $t += "  ... e mais $($lista.Count - 300)`r`n" }
            }
        }
        [System.Windows.Forms.Clipboard]::SetText($t); Add-Log "Resultado do teste de disco copiado." -Type "Success"
    })
    $cmb.Add_SelectedIndexChanged({ $estado.AutoTeste = $null; $btnAutoParar.Visible = $false; & $mostrarEstimativas; & $mostrarSmart; try { & $atualizarAuto } catch {}; & $limparGrade; $lblVeredito.Text = ""; $chipSup.Visible = $false; $barra.Valor = 0; for ($f = 0; $f -lt 7; $f++) { $legendas[$f].Text = "0" } })
    $w.Add_FormClosing({
        param($s, $e)
        if ($estado.Job) {
            if (-not (Confirm-Acao "O teste ainda está rodando. Parar e fechar?" "Teste de Disco")) { $e.Cancel = $true; return }
            $timer.Stop(); Stop-Job $estado.Job -ErrorAction SilentlyContinue; Remove-Job $estado.Job -Force -ErrorAction SilentlyContinue; $estado.Job = $null
        }
    })

    $sistema = 0; for ($k = 0; $k -lt $discos.Count; $k++) { if ($discos[$k].IsSystem -or $discos[$k].IsBoot) { $sistema = $k; break } }
    $cmb.SelectedIndex = $sistema   # dispara o SMART e limpa a grade
    Add-Log "Teste de disco aberto."
    $timerTemp.Start()
    [void]$w.ShowDialog((Get-JanelaDona))
    $timerTemp.Stop(); $timerTemp.Dispose(); $timer.Dispose(); $g.Dispose(); $bmp.Dispose(); $fonteChip.Dispose(); $fonteValor.Dispose(); $w.Dispose()
}

# #############################################################################
# # V113: VELOCIDADE DO DISCO (nativo, no estilo do CrystalDiskMark)
# #############################################################################
# Mesmos 4 testes do CrystalDiskMark, em leitura e gravação, num arquivo temporário sem cache do Windows.
# MB/s = 1.000.000 bytes por segundo (igual ao Crystal), para dar para comparar os números.
function Show-VelocidadeDisco {
    $volumes = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and "$($_.DriveType)" -in 'Fixed', 'Removable' -and $_.Size -gt 0 } | Sort-Object DriveLetter)
    if ($volumes.Count -eq 0) { Add-Log "Nenhuma unidade encontrada para testar." -Type "Error"; return }
    $fisicos = @{}
    foreach ($p in @(Get-PhysicalDisk -ErrorAction SilentlyContinue)) { $fisicos["$($p.DeviceId)"] = $p }
    $letraSistema = "$env:SystemDrive".TrimEnd(':')
    $unidades = @()
    foreach ($v in $volumes) {
        $num = $null
        try { $num = (Get-Partition -DriveLetter $v.DriveLetter -ErrorAction Stop | Select-Object -First 1).DiskNumber } catch {}
        $pd = if ($num -ne $null) { $fisicos["$num"] } else { $null }
        $unidades += @{ Letra = "$($v.DriveLetter)"; Livre = [long]$v.SizeRemaining; Total = [long]$v.Size; Disco = $num
                        Nome = $(if ($pd) { "$($pd.FriendlyName)" } else { '?' }); Bus = $(if ($pd) { "$($pd.BusType)" } else { '' }); Tipo = $(if ($pd) { "$($pd.MediaType)" -replace 'Unspecified', '?' } else { '?' }) }
    }

    $c = Get-CoresTema
    $w = New-JanelaAuxiliar -Titulo "Velocidade do Disco" -Largura 640 -Altura 636
    $w.StartPosition = "CenterScreen"

    # --- Escolha da unidade e do tamanho do arquivo ---
    $lblUni = New-RotuloNeon -Texto "UNIDADE" -X 16 -Y 10 -Tamanho 8 -Negrito -Mono -Apagado
    $cmb = New-Object System.Windows.Forms.ComboBox
    $cmb.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmb.Location = New-Object System.Drawing.Point(16, 28); $cmb.Size = New-Object System.Drawing.Size(440, 24)
    foreach ($u in $unidades) {
        $sis = if ($u.Letra -eq $letraSistema) { '  [Windows]' } else { '' }
        [void]$cmb.Items.Add(("{0}:  {1}  ({2}, {3})  {4:N0} GB livres{5}" -f $u.Letra, $u.Nome, $u.Tipo, $u.Bus, ($u.Livre / 1GB), $sis))
    }
    $cmb.DropDownWidth = 480
    $lblTam = New-RotuloNeon -Texto "ARQUIVO DE TESTE" -X 470 -Y 10 -Tamanho 8 -Negrito -Mono -Apagado
    $cmbTam = New-Object System.Windows.Forms.ComboBox
    $cmbTam.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbTam.Location = New-Object System.Drawing.Point(470, 28); $cmbTam.Size = New-Object System.Drawing.Size(154, 24)
    $tamanhos = @(256MB, 1GB, 4GB)
    [void]$cmbTam.Items.AddRange(@('256 MB', '1 GB', '4 GB')); $cmbTam.SelectedIndex = 1

    # --- Conexão (etiqueta colorida + explicação) ---
    $fonteChip = New-Object System.Drawing.Font($defaultFontFamily, 9, [System.Drawing.FontStyle]::Bold)
    $chipConexao = New-Object IdeiaInfo.Neon.Etiqueta
    $chipConexao.Location = New-Object System.Drawing.Point(16, 64); $chipConexao.Height = 26; $chipConexao.Font = $fonteChip
    $lblConexao = New-RotuloNeon -Texto "" -X 140 -Y 59 -Largura 480 -Altura 38 -Apagado
    $lblConexao.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft

    # --- Um cartão por teste: leitura (ciano) e gravação (magenta) ---
    # Índices 0-3 = leitura, 4-7 = gravação (mesma ordem do motor de teste)
    $nomesTeste = @('SEQ1M Q8T1', 'SEQ1M Q1T1', 'RND4K Q32T1', 'RND4K Q1T1')
    $titulos = @('Sequencial · fila 8', 'Sequencial · fila 1', 'Aleatório 4K · fila 32', 'Aleatório 4K · fila 1')
    $descricoes = @('arquivos grandes: copiar, instalar', 'um arquivo grande por vez', 'muitos arquivos pequenos ao mesmo tempo', 'abrir o Windows e programas (o que mais se sente)')
    $barras = @($null) * 8; $valores = @($null) * 8
    $fonteValor = New-Object System.Drawing.Font($defaultFontFamily, 12, [System.Drawing.FontStyle]::Bold)
    $cartoes = @()
    for ($t = 0; $t -lt 4; $t++) {
        $k = New-Cartao -X 16 -Y (102 + $t * 86) -Largura 608 -Altura 78 -Titulo $titulos[$t]
        $desc = New-RotuloNeon -Texto "$($descricoes[$t])  ·  $($nomesTeste[$t])" -X 230 -Y 7 -Largura 364 -Altura 16 -Tamanho 8 -Apagado
        $desc.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
        $k.Controls.Add($desc)
        foreach ($lado in 0, 1) {
            $idx = $t + 4 * $lado; $yy = 30 + 22 * $lado
            $rot = New-RotuloNeon -Texto $(if ($lado -eq 0) { 'Leitura' } else { 'Gravação' }) -X 14 -Y $yy -Largura 74 -Altura 20 -Apagado
            $rot.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
            $b = New-Object IdeiaInfo.Neon.Barra
            $b.Location = New-Object System.Drawing.Point(90, ($yy + 6)); $b.Size = New-Object System.Drawing.Size(360, 8)
            if ($lado -eq 0) { $b.Cor = $c.Ciano; $b.Cor2 = $c.Violeta } else { $b.Cor = $c.Magenta; $b.Cor2 = $c.Violeta }
            $val = New-RotuloNeon -Texto "—" -X 460 -Y ($yy - 2) -Largura 134 -Altura 24 -Apagado
            $val.Font = $fonteValor; $val.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
            $k.Controls.AddRange(@($rot, $b, $val))
            $barras[$idx] = $b; $valores[$idx] = $val
        }
        $cartoes += $k
    }

    # --- Resultado: etiqueta de status + andamento + veredito ---
    $cartaoRes = New-Cartao -X 16 -Y 446 -Largura 608 -Altura 130 -Titulo 'Resultado'
    $chipStatus = New-Object IdeiaInfo.Neon.Etiqueta
    $chipStatus.Location = New-Object System.Drawing.Point(14, 30); $chipStatus.Height = 24; $chipStatus.Font = $fonteChip
    $lblStatus = New-RotuloNeon -Texto "" -X 120 -Y 31 -Largura 474 -Altura 22 -Apagado
    $lblStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblVeredito = New-RotuloNeon -Texto "" -X 14 -Y 60 -Largura 584 -Altura 66
    $cartaoRes.Controls.AddRange(@($chipStatus, $lblStatus, $lblVeredito))
    $definirStatus = {
        param([string]$Texto, $Cor, [string]$Andamento)
        $chipStatus.Text = $Texto; $chipStatus.Cor = $Cor
        $lblStatus.Left = $chipStatus.Right + 10; $lblStatus.Width = 594 - $lblStatus.Left
        $lblStatus.Text = $Andamento
    }

    $btnIniciar = New-BotaoJanela -Texto "Iniciar teste  (~2 min)" -X 16 -Y 588 -Largura 190 -Altura 34 -Destaque
    $btnParar = New-BotaoJanela -Texto "Parar" -X 212 -Y 588 -Largura 100 -Altura 34
    $btnParar.Enabled = $false
    $btnCopiar = New-BotaoJanela -Texto "Copiar resultado" -X 384 -Y 588 -Largura 136 -Altura 34
    $btnFechar = New-BotaoJanela -Texto "Fechar" -X 526 -Y 588 -Largura 98 -Altura 34 -Fantasma
    $btnFechar.Add_Click({ param($s, $e) $s.FindForm().Close() })
    $w.Controls.AddRange(@($lblUni, $cmb, $lblTam, $cmbTam, $chipConexao, $lblConexao) + $cartoes + @($cartaoRes, $btnIniciar, $btnParar, $btnCopiar, $btnFechar))

    $estado = @{ Job = $null; Res = (New-Object 'double[]' 8); Atual = -1; Erro = ''; Fim = $false; Caminho = ''; Unidade = $null; Conexao = $null; Tamanho = 0 }
    for ($i = 0; $i -lt 8; $i++) { $estado.Res[$i] = -1 }
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 300
    $nomesSata = @{ 1 = 'SATA I (1,5 Gb/s)'; 2 = 'SATA II (3 Gb/s)'; 3 = 'SATA III (6 Gb/s)' }
    $tetoSata = @{ 1 = 140; 2 = 280; 3 = 560 }   # MB/s que dá para tirar na prática em cada versão do SATA

    # Atualiza barras e números a partir de $estado.Res (-1 = ainda não medido)
    $desenhar = {
        $maior = ($estado.Res | Measure-Object -Maximum).Maximum
        if ($maior -gt $barras[0].Maximo * 0.97) { foreach ($b in $barras) { $b.Maximo = $maior * 1.1 } }
        for ($i = 0; $i -lt 8; $i++) {
            $v = $estado.Res[$i]
            $barras[$i].Valor = [math]::Max(0, $v)
            if ($v -ge 0) { $valores[$i].Text = ("{0:N1} MB/s" -f $v); $valores[$i].ForeColor = $(if ($estado.Atual -eq $i) { $c.Ciano } else { $c.Texto }) }
            elseif ($estado.Atual -eq $i) { $valores[$i].Text = "testando..."; $valores[$i].ForeColor = $c.Ciano }
            else { $valores[$i].Text = "—"; $valores[$i].ForeColor = $c.Apagado }
        }
    }

    $mostrarConexao = {
        $u = $unidades[$cmb.SelectedIndex]
        $estado.Conexao = $null
        # escala das barras conforme o tipo de disco/conexão e marca do teto da conexão
        $max = if ($u.Bus -eq 'NVMe') { 3500 } elseif ($u.Bus -eq 'USB') { 450 } elseif ($u.Tipo -eq 'HDD') { 250 } else { 600 }
        $marca = -1
        if ($u.Bus -eq 'NVMe') { $chipConexao.Text = 'NVMe · PCIe'; $chipConexao.Cor = $c.Ciano; $lblConexao.Text = 'SSD ligado direto no PCIe' }
        elseif ($u.Bus -eq 'USB') { $chipConexao.Text = 'USB'; $chipConexao.Cor = $c.Ciano; $lblConexao.Text = 'a velocidade depende da porta e do cabo USB' }
        else {
            $cx = if ($u.Disco -ne $null) { Get-ConexaoSata -Numero $u.Disco } else { $null }
            $estado.Conexao = $cx
            if ($cx -and $cx.Atual -ge 1 -and $cx.Atual -le 3) {
                $chipConexao.Text = $nomesSata[$cx.Atual]
                if ($u.Tipo -ne 'HDD') { $marca = $tetoSata[$cx.Atual] }
                if ($cx.Atual -lt $cx.Max) { $chipConexao.Cor = $c.Ambar; $lblConexao.Text = "o disco suporta $($nomesSata[$cx.Max]): a placa, a porta ou o cabo SATA estão limitando a velocidade" }
                else { $chipConexao.Cor = $c.Verde; $lblConexao.Text = 'conexão na velocidade máxima do disco' }
            } else { $chipConexao.Text = $(if ($u.Bus) { $u.Bus } else { '?' }); $chipConexao.Cor = $c.Apagado; $lblConexao.Text = 'velocidade da conexão não informada pelo disco' }
        }
        $lblConexao.Left = $chipConexao.Right + 10; $lblConexao.Width = 624 - $lblConexao.Left
        for ($i = 0; $i -lt 8; $i++) { $barras[$i].Maximo = $max; $barras[$i].Marca = $(if ($i % 4 -lt 2) { $marca } else { -1 }) }
    }

    $avaliar = {
        # Veredito a partir do sequencial (fila 8, leitura), do aleatório 4K fila 1 e da conexão
        $u = $estado.Unidade; $seq = $estado.Res[0]; $rnd = $estado.Res[3]; $cx = $estado.Conexao
        $frases = @(); $nivel = 'BOM'
        $limitado = $cx -and $cx.Atual -ge 1 -and $cx.Atual -lt $cx.Max
        if ($limitado) {
            $nivel = 'ATENÇÃO'; $teto = $tetoSata[$cx.Atual]
            $frases += "Ligado em $($nomesSata[$cx.Atual]) (até uns $teto MB/s), mas o disco suporta $($nomesSata[$cx.Max])."
            if ($u.Tipo -eq 'SSD' -and $seq -ge 0.8 * $teto) { $frases += "O SSD está no teto da conexão: a lentidão no sequencial é da conexão, não do SSD." }
            $frases += "Teste outro cabo SATA e, se a placa tiver portas SATA III (de outra cor ou marcadas 6 Gb/s), troque de porta; se só tiver SATA II (ex.: chipsets H61 e G41), esse é o máximo dela."
        }
        if ($u.Tipo -eq 'SSD' -and $u.Bus -eq 'NVMe') {
            if ($seq -lt 1000) { $frases += "Leitura sequencial baixa para NVMe (o comum é acima de 1.500 MB/s)."; $nivel = 'ATENÇÃO' }
            else { $frases += "Velocidade normal para SSD NVMe." }
        } elseif ($u.Tipo -eq 'SSD' -and $u.Bus -ne 'USB') {
            if ($limitado) {
                if ($seq -lt 0.6 * $tetoSata[$cx.Atual]) { $frases += "Mesmo para essa conexão a leitura está baixa: o SSD também está lento." }
            } elseif ($seq -lt 400) {
                $frases += "Leitura sequencial abaixo do esperado para SSD SATA III (o normal é 450 a 560 MB/s). Pode ser SSD de linha barata ou sem cache DRAM, disco quase cheio ou desgaste."
                $nivel = 'ATENÇÃO'
            } else { $frases += "Leitura sequencial normal para SSD SATA." }
            if ($rnd -ge 0 -and $rnd -lt 15) { $frases += "Aleatório 4K fila 1 baixo ($('{0:N1}' -f $rnd) MB/s): é o que mais pesa na lentidão do Windows."; $nivel = 'ATENÇÃO' }
        } elseif ($u.Tipo -eq 'HDD') {
            if ($seq -lt 60) { $frases += "HD lento (o normal é 80 a 200 MB/s no sequencial)."; $nivel = 'ATENÇÃO' }
            else { $frases += "Velocidade normal para HD. Para o Windows ficar rápido, só trocando por SSD." }
        } else { $frases += "Compare com a velocidade anunciada pelo fabricante do disco." }
        return @($nivel, ($frases -join ' '))
    }

    $finalizar = {
        param([string]$motivo)
        $timer.Stop()
        if ($estado.Job) { Stop-Job $estado.Job -ErrorAction SilentlyContinue; Remove-Job $estado.Job -Force -ErrorAction SilentlyContinue; $estado.Job = $null }
        # O arquivo se apaga sozinho ao fechar (DELETE_ON_CLOSE); isto é só garantia
        if ($estado.Caminho -and (Test-Path -LiteralPath $estado.Caminho)) { Remove-Item -LiteralPath $estado.Caminho -Force -ErrorAction SilentlyContinue }
        $estado.Atual = -1; & $desenhar
        $btnIniciar.Enabled = $true; $cmb.Enabled = $true; $cmbTam.Enabled = $true; $btnParar.Enabled = $false
        if ($estado.Erro) {
            & $definirStatus 'ERRO' $c.Vermelho 'Não foi possível testar.'
            $lblVeredito.Text = $estado.Erro
            Add-Log "Velocidade do disco: $($estado.Erro)" -Type "Error"; return
        }
        if ($motivo -ne 'fim') { & $definirStatus 'PARADO' $c.Apagado 'Teste interrompido.'; Add-Log "Teste de velocidade interrompido." -Type "Warning"; return }
        $r = & $avaliar
        & $definirStatus $r[0] $(if ($r[0] -eq 'BOM') { $c.Verde } else { $c.Ambar }) 'Concluído.'
        $lblVeredito.Text = $r[1]
        $resumo = (0..3 | ForEach-Object { "{0} {1:N0}/{2:N0}" -f $nomesTeste[$_], $estado.Res[$_], $estado.Res[$_ + 4] }) -join ' | '
        Add-Log "Velocidade $($estado.Unidade.Letra): (leitura/gravação MB/s) $resumo" -Type $(if ($r[0] -eq 'BOM') { 'Success' } else { 'Warning' })
    }

    & $definirStatus 'PRONTO' $c.Apagado ''
    $lblVeredito.Text = "Grava um arquivo temporário na unidade e apaga no fim. Feche os programas e não use o PC durante o teste."

    $timer.Add_Tick({
        if (-not $estado.Job) { return }
        foreach ($item in @(Receive-Job -Job $estado.Job -ErrorAction SilentlyContinue 2>&1)) {
            if ($item -is [System.Management.Automation.ErrorRecord]) { $estado.Erro = $item.Exception.Message; continue }
            $s = "$item"
            if ($s.StartsWith('P|')) { $p = $s.Split('|', 3); $estado.Atual = [int]$p[1]; $lblStatus.Text = $p[2] }
            elseif ($s.StartsWith('R|')) { $p = $s.Split('|'); $estado.Res[[int]$p[1]] = [double]::Parse($p[2], [System.Globalization.CultureInfo]::InvariantCulture) }
            elseif ($s.StartsWith('ERRO|')) { $estado.Erro = $s.Substring(5) }
            elseif ($s -eq 'F') { $estado.Fim = $true }
        }
        & $desenhar
        if ($estado.Erro -or $estado.Fim -or ($estado.Job.State -in @('Completed', 'Failed', 'Stopped') -and -not $estado.Job.HasMoreData)) {
            & $finalizar $(if ($estado.Fim -and -not $estado.Erro) { 'fim' } else { 'parado' })
        }
    })

    $bancada = {
        param($caminho, $tamanho, $passadas, $segundos)
        Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32.SafeHandles;
public static class BancoVelocidade {
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern SafeFileHandle CreateFile(string n, uint a, uint s, IntPtr sec, uint d, uint f, IntPtr t);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool ReadFile(SafeFileHandle h, IntPtr b, int n, IntPtr lidos, IntPtr ov);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool WriteFile(SafeFileHandle h, IntPtr b, int n, IntPtr escritos, IntPtr ov);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetOverlappedResult(SafeFileHandle h, IntPtr ov, out int n, bool esperar);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool CancelIoEx(SafeFileHandle h, IntPtr ov);
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr CreateEvent(IntPtr a, bool manual, bool inicial, string nome);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool ResetEvent(IntPtr h);
    [DllImport("kernel32.dll", SetLastError = true)] static extern uint WaitForMultipleObjects(uint n, IntPtr[] h, bool todos, uint ms);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool CloseHandle(IntPtr h);
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr VirtualAlloc(IntPtr e, UIntPtr t, uint tipo, uint prot);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool VirtualFree(IntPtr e, UIntPtr t, uint tipo);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool SetFilePointerEx(SafeFileHandle h, long d, out long n, uint m);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool SetEndOfFile(SafeFileHandle h);

    static SafeFileHandle arq;
    static long tamanho;
    public static int UltimoErro;

    public static bool Abrir(string caminho, long tam) {
        // Leitura+gravação, exclusivo, CREATE_ALWAYS. Sem cache do Windows (NO_BUFFERING + WRITE_THROUGH),
        // com fila (OVERLAPPED) e apagado sozinho quando o arquivo fecha, até se o teste for interrompido (DELETE_ON_CLOSE).
        arq = CreateFile(caminho, 0xC0000000, 0, IntPtr.Zero, 2, 0xE4000000, IntPtr.Zero);
        if (arq.IsInvalid) { UltimoErro = Marshal.GetLastWin32Error(); return false; }
        long novo;
        if (!SetFilePointerEx(arq, tam, out novo, 0) || !SetEndOfFile(arq)) { UltimoErro = Marshal.GetLastWin32Error(); arq.Close(); return false; }
        tamanho = tam;
        return true;
    }
    public static void Fechar() { if (arq != null && !arq.IsClosed) arq.Close(); }

    // Um teste: grava ou lê, sequencial ou aleatório, com 'fila' pedidos ao mesmo tempo, por 'segundos'
    // (segundos = 0: uma passada inteira no arquivo, usada para preparar). Devolve MB/s (1 MB = 1.000.000 bytes).
    public static double Rodar(bool escrita, bool aleatorio, int bloco, int fila, double segundos) {
        IntPtr[] buf = new IntPtr[fila];
        IntPtr[] ev = new IntPtr[fila];
        int tamOv = Marshal.SizeOf(typeof(NativeOverlapped));
        IntPtr ovs = Marshal.AllocHGlobal(tamOv * fila);
        Random rnd = new Random();
        long blocos = tamanho / bloco;
        long prox = 0, emitidos = 0, total = 0;
        int ativos = 0;
        bool[] ativo = new bool[fila];
        try {
            for (int i = 0; i < fila; i++) {
                buf[i] = VirtualAlloc(IntPtr.Zero, (UIntPtr)(uint)bloco, 0x3000, 0x04);
                ev[i] = CreateEvent(IntPtr.Zero, true, false, null);
                if (escrita) { byte[] dados = new byte[bloco]; rnd.NextBytes(dados); Marshal.Copy(dados, 0, buf[i], bloco); }
            }
            Stopwatch sw = Stopwatch.StartNew();
            for (int i = 0; i < fila; i++) {
                if (Emitir(escrita, aleatorio, bloco, i, buf, ev, ovs, tamOv, rnd, blocos, ref prox, ref emitidos, segundos)) { ativo[i] = true; ativos++; }
            }
            while (ativos > 0) {
                uint r = WaitForMultipleObjects((uint)fila, ev, false, 15000);
                if (r >= (uint)fila) throw new Exception("o disco parou de responder durante o teste");
                int k = (int)r; int n;
                if (!GetOverlappedResult(arq, IntPtr.Add(ovs, k * tamOv), out n, false)) {
                    ativo[k] = false; ativos--;
                    throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                }
                total += n;
                bool continuar = segundos <= 0 || sw.Elapsed.TotalSeconds < segundos;
                if (!(continuar && Emitir(escrita, aleatorio, bloco, k, buf, ev, ovs, tamOv, rnd, blocos, ref prox, ref emitidos, segundos))) {
                    ResetEvent(ev[k]); ativo[k] = false; ativos--;
                }
            }
            return total / 1000000.0 / sw.Elapsed.TotalSeconds;
        } finally {
            // Se deu erro com pedidos ainda na fila, cancela e espera antes de liberar a memória
            if (ativos > 0) {
                CancelIoEx(arq, IntPtr.Zero);
                for (int i = 0; i < fila; i++) { int n; if (ativo[i]) GetOverlappedResult(arq, IntPtr.Add(ovs, i * tamOv), out n, true); }
            }
            for (int i = 0; i < fila; i++) {
                if (buf[i] != IntPtr.Zero) VirtualFree(buf[i], UIntPtr.Zero, 0x8000);
                if (ev[i] != IntPtr.Zero) CloseHandle(ev[i]);
            }
            Marshal.FreeHGlobal(ovs);
        }
    }

    static bool Emitir(bool escrita, bool aleatorio, int bloco, int i, IntPtr[] buf, IntPtr[] ev, IntPtr ovs, int tamOv,
                       Random rnd, long blocos, ref long prox, ref long emitidos, double segundos) {
        long idx;
        if (aleatorio) { idx = (long)(rnd.NextDouble() * blocos); if (idx >= blocos) idx = blocos - 1; }
        else {
            if (segundos <= 0 && emitidos >= blocos) return false;   // passada única terminou
            idx = prox % blocos; prox++;
        }
        long pos = idx * bloco;
        NativeOverlapped o = new NativeOverlapped();
        o.OffsetLow = (int)(pos & 0xFFFFFFFF); o.OffsetHigh = (int)(pos >> 32); o.EventHandle = ev[i];
        IntPtr p = IntPtr.Add(ovs, i * tamOv);
        Marshal.StructureToPtr(o, p, false);
        bool ok = escrita ? WriteFile(arq, buf[i], bloco, IntPtr.Zero, p) : ReadFile(arq, buf[i], bloco, IntPtr.Zero, p);
        if (!ok) { int e = Marshal.GetLastWin32Error(); if (e != 997) throw new System.ComponentModel.Win32Exception(e); }
        emitidos++;
        return true;
    }
}
'@
        if (-not [BancoVelocidade]::Abrir($caminho, $tamanho)) { "ERRO|não consegui criar o arquivo de teste (código $([BancoVelocidade]::UltimoErro))."; return }
        try {
            "P|-1|Preparando o arquivo de teste (gravando $([math]::Round($tamanho / 1MB)) MB)..."
            [void][BancoVelocidade]::Rodar($true, $false, 1048576, 8, 0)
            # Pausa como o "intervalo" do Crystal: logo depois de gravar, o SSD ainda está arrumando os dados e a leitura sai baixa
            "P|-1|Aguardando o disco terminar a gravação..."
            Start-Sleep -Seconds 3
            $testes = @(
                @{ N = 'SEQ1M Q8T1'; A = $false; B = 1048576; Q = 8 }, @{ N = 'SEQ1M Q1T1'; A = $false; B = 1048576; Q = 1 },
                @{ N = 'RND4K Q32T1'; A = $true; B = 4096; Q = 32 }, @{ N = 'RND4K Q1T1'; A = $true; B = 4096; Q = 1 })
            foreach ($escrita in $false, $true) {
                for ($t = 0; $t -lt 4; $t++) {
                    $idx = $t + $(if ($escrita) { 4 } else { 0 })
                    $melhor = -1
                    for ($p = 1; $p -le $passadas; $p++) {
                        "P|$idx|$($testes[$t].N) $(if ($escrita) { 'gravação' } else { 'leitura' }) (passada $p de $passadas)..."
                        $v = [BancoVelocidade]::Rodar($escrita, $testes[$t].A, $testes[$t].B, $testes[$t].Q, $segundos)
                        if ($v -gt $melhor) { $melhor = $v; "R|$idx|" + $v.ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture) }
                        Start-Sleep -Milliseconds 500
                    }
                    Start-Sleep -Seconds 2   # intervalo entre um teste e outro
                }
            }
            "F"
        } catch { "ERRO|o teste falhou: $($_.Exception.Message)" }
        finally { [BancoVelocidade]::Fechar() }
    }

    $btnIniciar.Add_Click({
        $u = $unidades[$cmb.SelectedIndex]
        $tam = [long]$tamanhos[$cmbTam.SelectedIndex]
        if ($u.Livre -lt ($tam + 512MB)) {
            [void][IdeiaInfo.Neon.Caixa]::Show("A unidade $($u.Letra): tem só $('{0:N1}' -f ($u.Livre / 1GB)) GB livres. Escolha um arquivo menor ou libere espaço.", "Velocidade do Disco", 'OK', 'Warning'); return
        }
        if (-not (Confirm-Acao "Vai gravar um arquivo temporário de $($cmbTam.Text) na unidade $($u.Letra): e apagar no fim.`nLeva cerca de 2 minutos. Feche os programas e não use o PC durante o teste.`n`nComeçar?" "Velocidade do Disco")) { return }
        for ($i = 0; $i -lt 8; $i++) { $estado.Res[$i] = -1 }
        $estado.Erro = ''; $estado.Fim = $false; $estado.Atual = -1; $estado.Unidade = $u; $estado.Tamanho = $tam
        $estado.Caminho = "$($u.Letra):\IdeiaInfo_velocidade.tmp"
        $lblVeredito.Text = ""; & $definirStatus 'TESTANDO' $c.Ciano 'Iniciando...'
        & $desenhar
        $btnIniciar.Enabled = $false; $cmb.Enabled = $false; $cmbTam.Enabled = $false; $btnParar.Enabled = $true
        $estado.Job = Start-Job -ScriptBlock $bancada -ArgumentList $estado.Caminho, $tam, 3, 4.0
        Add-Log "Teste de velocidade iniciado na unidade $($u.Letra): ($($cmbTam.Text))."
        $timer.Start()
    })
    $btnParar.Add_Click({ if ($estado.Job) { Stop-Job $estado.Job -ErrorAction SilentlyContinue } })
    $btnCopiar.Add_Click({
        $t = "VELOCIDADE DO DISCO - $env:COMPUTERNAME - $(Get-Date -Format 'dd/MM/yyyy HH:mm')`r`n$($cmb.Text)`r`nConexão: $($chipConexao.Text) - $($lblConexao.Text)`r`nArquivo de teste: $($cmbTam.Text)`r`n`r`n"
        $t += "{0,-12} {1,14} {2,14}`r`n" -f 'Teste', 'Leitura MB/s', 'Gravação MB/s'
        for ($i = 0; $i -lt 4; $i++) {
            $l = if ($estado.Res[$i] -ge 0) { '{0:N2}' -f $estado.Res[$i] } else { '-' }
            $e = if ($estado.Res[$i + 4] -ge 0) { '{0:N2}' -f $estado.Res[$i + 4] } else { '-' }
            $t += "{0,-12} {1,14} {2,14}`r`n" -f $nomesTeste[$i], $l, $e
        }
        if ($chipStatus.Text -notin 'PRONTO', 'TESTANDO') { $t += "`r`n$($chipStatus.Text): $($lblVeredito.Text)`r`n" }
        [System.Windows.Forms.Clipboard]::SetText($t); Add-Log "Resultado do teste de velocidade copiado." -Type "Success"
    })
    $cmb.Add_SelectedIndexChanged({
        for ($i = 0; $i -lt 8; $i++) { $estado.Res[$i] = -1 }
        & $definirStatus 'PRONTO' $c.Apagado ''; & $mostrarConexao; & $desenhar
    })
    $w.Add_FormClosing({
        param($s, $e)
        if ($estado.Job) {
            if (-not (Confirm-Acao "O teste ainda está rodando. Parar e fechar?" "Velocidade do Disco")) { $e.Cancel = $true; return }
            & $finalizar 'parado'
        }
    })

    $sistema = 0; for ($k = 0; $k -lt $unidades.Count; $k++) { if ($unidades[$k].Letra -eq $letraSistema) { $sistema = $k; break } }
    $cmb.SelectedIndex = $sistema
    Add-Log "Teste de velocidade do disco aberto."
    [void]$w.ShowDialog((Get-JanelaDona))
    $timer.Dispose(); $fonteChip.Dispose(); $fonteValor.Dispose(); $w.Dispose()
}

# #############################################################################
# # (EASTER EGG - Titulo Shift+Click) ACAO: Mostrar Uptime (V90)
# #############################################################################
function Show-Uptime {
    try {
        Add-Log "Calculando Uptime do sistema..."
        [System.Windows.Forms.Application]::DoEvents() # V110
        
        $osInfo = Get-CimInstance Win32_OperatingSystem
        $lastBootUpTime = $osInfo.LastBootUpTime
        $uptime = New-TimeSpan -Start $lastBootUpTime -End (Get-Date)

        # Formatar a string
        $uptimeString = "{0:00} Dias, {1:00} Horas, {2:00} Minutos, {3:00} Segundos" -f `
                            $uptime.Days, `
                            $uptime.Hours, `
                            $uptime.Minutes, `
                            $uptime.Seconds
        
        Add-Log "Uptime: $uptimeString" -Type "Info"
        [IdeiaInfo.Neon.Caixa]::Show(
            ("Tempo de atividade do sistema:`n" + $uptimeString),
            "Uptime",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    } catch {
        Add-Log "Erro ao obter uptime: $($_.Exception.Message)" -Type "Warning"
        [IdeiaInfo.Neon.Caixa]::Show(
            "Não foi possível obter o tempo de atividade do sistema.",
            "Erro Uptime",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
    }
}

# #############################################################################
# # (EASTER EGG - Título Duplo Clique) ACAO: Tremer Janela (V93)
# #############################################################################
function Shake-Window {
    param( [System.Windows.Forms.Form]$targetForm )

    if ($targetForm -eq $null) { Add-Log "Shake-Window: targetForm is null" -Type "Warning"; return }
    Add-Log "Easter Egg: Tremer Janela!" -Type "Info"
    try {
        $originalLocation = $targetForm.Location
        $originalX = $originalLocation.X
        $originalY = $originalLocation.Y

        $shakeAmount = 7
        $shakeDurationMs = 35
        $shakeCount = 5

        [System.Windows.Forms.Application]::DoEvents()

        for ($i = 0; $i -lt $shakeCount; $i++) {
            $targetForm.Invoke([Action]{
                $targetForm.Location = New-Object System.Drawing.Point($originalX - $shakeAmount, $originalY)
                $targetForm.Refresh()
            })
            Start-Sleep -Milliseconds $shakeDurationMs

            $targetForm.Invoke([Action]{
                $targetForm.Location = New-Object System.Drawing.Point($originalX + $shakeAmount, $originalY)
                $targetForm.Refresh()
            })
            Start-Sleep -Milliseconds $shakeDurationMs
        }

        $targetForm.Invoke([Action]{
            $targetForm.Location = $originalLocation
            $targetForm.Refresh()
        })

    } catch {
        Add-Log "Erro ao tremer janela: $($_.Exception.Message)" -Type "Warning"
        try {
            if ($originalLocation -ne $null) {
                $targetForm.Invoke([Action]{
                    $targetForm.Location = $originalLocation
                    $targetForm.Refresh()
                })
            }
        } catch {}
    }
}


# --- ### FUNCAO ANIMACAO DE FECHO (V103: Som de fecho removido) ### ---
function Play-ClosingAnimationAndClose {
    # V103: Parametro $playDefaultSound removido

    if ($script:isClosing -eq $true) { return }

    # V111: Avisa se ainda tem tarefa rodando em segundo plano
    if ($script:tarefasAtivas -ne $null -and $script:tarefasAtivas.Count -gt 0) {
        $nomes = ($script:tarefasAtivas | ForEach-Object { $_.Nome }) -join ", "
        $r = [IdeiaInfo.Neon.Caixa]::Show("Ainda está em andamento: $nomes.`nSe fechar agora, a tarefa é interrompida.`n`nFechar mesmo assim?", "Tarefas em andamento", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($r -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        foreach ($t in @($script:tarefasAtivas)) { Stop-Job -Job $t.Job -ErrorAction SilentlyContinue; Remove-Job -Job $t.Job -Force -ErrorAction SilentlyContinue }
        $script:tarefasAtivas.Clear()
    }
    $script:isClosing = $true
    Add-Log "Fechando a aplicação..." -Type "Info"

    # V103: Parar a musica de fundo IMEDIATAMENTE
    if ($backgroundMusicPlayer -ne $null) {
        try { $backgroundMusicPlayer.Stop() } catch {}
    }

    [System.Collections.Generic.List[System.Windows.Forms.Control]]$controlsToHide = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new($ControlsToAnimate)
    $controlsToHide.Reverse()

    if ($labelCredit.Visible) {
        $labelCredit.Visible = $false; $form.Refresh(); Start-Sleep -Milliseconds 60
    }
    
    # V109: Esconder o LogBox primeiro
    if ($script:logBox -ne $null -and $script:logBox.Visible) {
        $script:logBox.Visible = $false; $form.Refresh(); Start-Sleep -Milliseconds 40
    }
    if ($labelLog -ne $null -and $labelLog.Visible) {
        $labelLog.Visible = $false; $form.Refresh(); Start-Sleep -Milliseconds 40
    }

    foreach ($control in $controlsToHide) {
        if ($control.Visible) {
            $control.Visible = $false
            $form.Refresh()
            Start-Sleep -Milliseconds 40
        }
    }

    Start-Sleep -Milliseconds 150

    # V103: Bloco 'if ($playDefaultSound)' e $closingSoundPlayer.PlaySync() removidos
    
    $form.Dispose()
}


# #############################################################################
# # CONSTRUCAO DA JANELA GRAFICA (GUI)
# #############################################################################

# --- Definicao das Cores do Tema Escuro ---
$darkBackColor = [System.Drawing.Color]::FromArgb(255, 28, 30, 36)
$darkForeColor = [System.Drawing.Color]::FromArgb(255, 235, 238, 243)
$darkButtonBackColor = [System.Drawing.Color]::FromArgb(255, 44, 48, 58)
$darkButtonForeColor = $darkForeColor
$darkButtonBorderColor = [System.Drawing.Color]::FromArgb(255, 64, 70, 84)
$darkButtonMouseOverColor = [System.Drawing.Color]::FromArgb(255, 0, 92, 158)
$darkButtonMouseDownColor = [System.Drawing.Color]::FromArgb(255, 0, 70, 125)
# V109: Cores do Log Escuro
$darkLogBackColor = [System.Drawing.Color]::FromArgb(255, 18, 20, 24)
$darkLogForeColor = [System.Drawing.Color]::FromArgb(255, 210, 214, 220)

# --- Definicao das Cores do Tema Claro (V90) ---
$lightBackColor = [System.Drawing.Color]::FromArgb(255, 243, 245, 248)
$lightForeColor = [System.Drawing.Color]::FromArgb(255, 25, 28, 34)
$lightButtonBackColor = [System.Drawing.Color]::FromArgb(255, 255, 255, 255)
$lightButtonForeColor = $lightForeColor
$lightButtonBorderColor = [System.Drawing.Color]::FromArgb(255, 200, 206, 214)
$lightButtonMouseOverColor = [System.Drawing.Color]::FromArgb(255, 210, 230, 248)
$lightButtonMouseDownColor = [System.Drawing.Color]::FromArgb(255, 180, 212, 240)
# V109: Cores do Log Claro
$lightLogBackColor = [System.Drawing.Color]::FromArgb(255, 255, 255, 255)
$lightLogForeColor = [System.Drawing.Color]::FromArgb(255, 10, 10, 10)

# --- V111: Cor de destaque (cabeçalho e títulos das seções) ---
$accentColor = [System.Drawing.Color]::FromArgb(255, 0, 120, 212)
$accentTextDark = [System.Drawing.Color]::FromArgb(255, 90, 170, 255)   # títulos no tema escuro
$accentTextLight = [System.Drawing.Color]::FromArgb(255, 0, 95, 170)    # títulos no tema claro
$warnTextDark = [System.Drawing.Color]::FromArgb(255, 255, 170, 80)     # botões de risco (escuro)
$warnTextLight = [System.Drawing.Color]::FromArgb(255, 190, 90, 0)      # botões de risco (claro)

# --- Configuracao Base do Formulario ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "TecBox - V113"
$form.ClientSize = New-Object System.Drawing.Size(940, 700) # V111: Janela larga com log na lateral (altura ajustada no layout)
$form.StartPosition = "CenterScreen"
$form.TopMost = $false
$form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedSingle
$form.MaximizeBox = $false
$form.MinimizeBox = $false
$form.BackColor = $darkBackColor # Começa escuro
$form.ForeColor = $darkForeColor # Começa escuro
$form.BackgroundImageLayout = [System.Windows.Forms.ImageLayout]::None

# --- Fonte Padrao ---
$defaultFontFamily = "Segoe UI"; if (-not ([System.Drawing.FontFamily]::Families | Where-Object {$_.Name -eq $defaultFontFamily})) { $defaultFontFamily = "Arial" }
$defaultFont = New-Object System.Drawing.Font($defaultFontFamily, 9)
$buttonFont = New-Object System.Drawing.Font($defaultFontFamily, 9.5, [System.Drawing.FontStyle]::Bold)
$headerTitleFont = New-Object System.Drawing.Font($defaultFontFamily, 15, [System.Drawing.FontStyle]::Bold) # V111
$headerInfoFont = New-Object System.Drawing.Font($defaultFontFamily, 9) # V111
$sectionFont = New-Object System.Drawing.Font($defaultFontFamily, 9, [System.Drawing.FontStyle]::Bold) # V111
$titleFont = New-Object System.Drawing.Font($defaultFontFamily, 10, [System.Drawing.FontStyle]::Bold)
$creditFont = New-Object System.Drawing.Font($defaultFontFamily, 8, [System.Drawing.FontStyle]::Italic)
$logFont = New-Object System.Drawing.Font("Consolas", 8) # V109: Fonte para o Log

# --- ToolTip Object ---
$ToolTip = New-Object System.Windows.Forms.ToolTip

# --- Lista para guardar controlos para animacao/esconder ---
$ControlsToAnimate = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new()

# --- ### V111: CABEÇALHO COM DADOS DO PC ### ---
function Get-PcResumo {
    $linha1 = @("PC: $env:COMPUTERNAME"); $linha2 = @()
    try {
        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $modelo = ("$($cs.Manufacturer) $($cs.Model)" -replace '\s+', ' ').Trim()
        # PC montado: o fabricante vem genérico, então mostra a placa-mãe
        if ($modelo -match 'System manufacturer|System Product Name|To be filled|Default string') {
            $placa = Get-CimInstance Win32_BaseBoard -ErrorAction SilentlyContinue
            $modelo = if ($placa) { ("Placa $($placa.Manufacturer) $($placa.Product)" -replace '\s+', ' ').Trim() } else { "" }
        }
        if ($modelo) { $linha1 += $modelo }
        $ramGB = [math]::Round($cs.TotalPhysicalMemory / 1GB)
    } catch {}
    try {
        $serial = (Get-CimInstance Win32_BIOS -ErrorAction Stop).SerialNumber
        if ($serial -and $serial.Trim() -notmatch '^(Default string|To be filled.*|System Serial Number|0+)?$') { $linha1 += "S/N $($serial.Trim())" }
    } catch {}
    try {
        $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
        $versao = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue).DisplayVersion
        $linha2 += (($os.Caption -replace '^Microsoft ', '') + " $versao").Trim()
    } catch {}
    try {
        $ip = Get-CimInstance Win32_NetworkAdapterConfiguration -Filter "IPEnabled=true" -ErrorAction Stop |
            Where-Object { $_.DefaultIPGateway } | ForEach-Object { $_.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' } } | Select-Object -First 1
        $linha2 += $(if ($ip) { "IP $ip" } else { "Sem rede" })
    } catch {}
    if ($ramGB) { $linha2 += "RAM $ramGB GB" }
    return ($linha1 -join "   •   ") + "`n" + ($linha2 -join "   •   ")
}

# V113: kit neon já na tela principal (mesmo visual das outras janelas)
$script:currentTheme = 'dark'
Initialize-Neon
$form.Add_HandleCreated({ param($s, $e) Set-TituloEscuro $s.Handle ($script:currentTheme -ne 'light') })
$header = New-Object IdeiaInfo.Neon.Cabecalho
$header.Location = New-Object System.Drawing.Point(0, 0)
$header.Size = New-Object System.Drawing.Size($form.ClientSize.Width, 84)
$header.Visible = $false
$form.Controls.Add($header)
$ControlsToAnimate.Add($header)

$labelPcInfo = New-Object System.Windows.Forms.Label
$labelPcInfo.Location = New-Object System.Drawing.Point(40, 44)
$labelPcInfo.Size = New-Object System.Drawing.Size(640, 36)
$labelPcInfo.Font = $headerInfoFont
$labelPcInfo.ForeColor = [IdeiaInfo.Neon.Paleta]::Apagado
$labelPcInfo.BackColor = [System.Drawing.Color]::Transparent
$labelPcInfo.Text = Get-PcResumo
$header.Controls.Add($labelPcInfo)

# --- Titulo (com Easter Eggs Uptime e Shake V91) ---
$label = New-Object System.Windows.Forms.Label; $label.Location = New-Object System.Drawing.Point(36, 10); $label.Size = New-Object System.Drawing.Size(560, 32); # V111: Agora é o título do cabeçalho
$label.Text = "TecBox  ·  Ferramentas do técnico"; $label.Font = $headerTitleFont; $label.ForeColor = [IdeiaInfo.Neon.Paleta]::Texto; $label.BackColor = [System.Drawing.Color]::Transparent
$label.Visible = $false
$label.Cursor = [System.Windows.Forms.Cursors]::Hand # Indica clicável
$label.Add_Click({
    if ([System.Windows.Forms.Control]::ModifierKeys -eq [System.Windows.Forms.Keys]::Shift) {
        Show-Uptime # Chama a função Uptime
    }
})
$label.Add_DoubleClick({ # V91: Adiciona DoubleClick para Shake
    Shake-Window -targetForm $form # Passa o formulário
})
$ToolTip.SetToolTip($label, "Shift+Click para ver Uptime | Duplo Clique para ...?") # Tooltip (V91)
$header.Controls.Add($label)
$ControlsToAnimate.Add($label)

# --- V111: Ícone de som removido (a música de fundo foi desativada na versão Ultra Lite) ---


# --- ### ICONE EASTER EGG (Alternar Tema V97) ### ---
$matrixIconPath = "$PSScriptRoot\matrix.png" # <-- FORNECER .PNG
$matrixIcon = $null
if (Test-Path $matrixIconPath) {
    $matrixIcon = New-Object System.Windows.Forms.PictureBox
    $iconSize = 30
    # A POSICAO SERA DEFINIDA NO EVENTO SHOWN
    $matrixIcon.Size = New-Object System.Drawing.Size($iconSize, $iconSize)
    $matrixIcon.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $matrixIcon.BackColor = [System.Drawing.Color]::Transparent
    $matrixIcon.Cursor = [System.Windows.Forms.Cursors]::Hand
    $matrixIcon.Visible = $false
    try {
        $matrixIcon.Image = [System.Drawing.Image]::FromFile($matrixIconPath)
        
        # --- V106: LÓGICA DE CLIQUE COM PlaySync() ---
        $matrixIcon.Add_Click({
            if ($themeSwitchSoundPlayer) {
                try { $themeSwitchSoundPlayer.PlaySync() } catch { Play-ClickSound } # Usa PlaySync()
            } else { Play-ClickSound }
            
            if ($script:currentTheme -eq 'dark') {
                Add-Log "Trocando para Tema Claro." -Type "Info"
                Set-Theme -ThemeName 'light'
            } else {
                Add-Log "Trocando para Tema Escuro." -Type "Info"
                Set-Theme -ThemeName 'dark'
            }
            
            Resume-BackgroundMusic # <-- V105: Reinicia a música APÓS PlaySync() terminar
        })
        # --- FIM V106 ---
        
        $ToolTip.SetToolTip($matrixIcon, "Alternar Tema (Escuro/Claro)")
        $header.Controls.Add($matrixIcon)
        $ControlsToAnimate.Add($matrixIcon)
    } catch {
        Add-Log "ERRO ao carregar 'matrix.png': $($_.Exception.Message)" -Type "Error"
        $matrixIcon = $null
    }
} else { Add-Log "Imagem 'matrix.png' nao encontrada para o Icone de Tema." -Type "Warning" }


# --- Posicao Y inicial e Espacamento para os BOTOES ---
$ButtonY = 70; $ButtonHeight = 40; $ButtonSpacing = 12
$ButtonWidth = 170
$Column1X = 20
$Column2X = 210

# --- Funcao Auxiliar para Estilizar Botoes COM TEMA (V90) ---
function Style-ButtonWithTheme {
    param(
        [System.Windows.Forms.Button]$Button,
        [string]$Text,
        [string]$ToolTipText,
        [System.Drawing.Font]$Font,
        [System.Drawing.Color]$BackColor,
        [System.Drawing.Color]$ForeColor,
        [System.Drawing.Color]$BorderColor,
        [System.Drawing.Color]$MouseOverColor,
        [System.Drawing.Color]$MouseDownColor
    )
    $Button.Text = $Text
    $Button.Font = $Font
    $Button.BackColor = $BackColor
    $Button.ForeColor = $ForeColor
    $Button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $Button.FlatAppearance.BorderSize = 1
    $Button.FlatAppearance.BorderColor = $BorderColor
    $Button.FlatAppearance.MouseOverBackColor = $MouseOverColor
    $Button.FlatAppearance.MouseDownBackColor = $MouseDownColor
    $ToolTip.SetToolTip($Button, $ToolTipText)
}

# --- ### FUNCAO PARA MUDAR O TEMA (V109: Atualizado) ### ---
function Set-Theme {
    param( [string]$ThemeName )

    if ($ThemeName -eq 'light') {
        $bgColor = $lightBackColor; $fgColor = $lightForeColor; $btnBg = $lightButtonBackColor; $btnFg = $lightButtonForeColor
        $btnBorder = $lightButtonBorderColor; $btnHover = $lightButtonMouseOverColor; $btnDown = $lightButtonMouseDownColor
        $logBg = $lightLogBackColor; $logFg = $lightLogForeColor
    } else {
        $ThemeName = 'dark'; $bgColor = $darkBackColor; $fgColor = $darkForeColor; $btnBg = $darkButtonBackColor; $btnFg = $darkButtonForeColor
        $btnBorder = $darkButtonBorderColor; $btnHover = $darkButtonMouseOverColor; $btnDown = $darkButtonMouseDownColor
        $logBg = $darkLogBackColor; $logFg = $darkLogForeColor
    }

    # V113: a paleta neon (escura ou clara) manda em tudo; as cores antigas ficam só de reserva
    $script:currentTheme = $ThemeName
    Initialize-Neon
    $P = [IdeiaInfo.Neon.Paleta]
    $bgColor = $P::Fundo; $fgColor = $P::Texto; $btnBg = $P::Painel2; $btnFg = $P::Texto
    $btnBorder = $P::Linha; $btnHover = $P::Painel; $btnDown = $P::Painel; $logBg = $P::Painel; $logFg = $P::Texto
    $sectionFg = $P::Ciano
    $warnFg = $P::Ambar
    if ($form.IsHandleCreated) { Set-TituloEscuro $form.Handle ($ThemeName -ne 'light') }
    foreach ($k in $script:cartoesPrincipal) { $k.BackColor = $P::Painel; $k.CorTitulo = $P::Ciano }
    if ($labelLog -ne $null) { $labelLog.BackColor = $P::Painel; $labelLog.CorTitulo = $P::Ciano }
    $label.ForeColor = $P::Texto; $labelPcInfo.ForeColor = $P::Apagado

    $form.BackColor = $bgColor; $form.ForeColor = $fgColor
    # V111: Título e ícones ficam no cabeçalho azul, que não muda com o tema
    $labelCredit.BackColor = $bgColor; $labelCredit.ForeColor = $P::Apagado

    # V109: Atualiza log e logbox
    if ($script:logBox -ne $null) { $script:logBox.BackColor = $logBg; $script:logBox.ForeColor = $logFg }

    if ($robotImage -ne $null) { $robotImage.BackColor = $bgColor }

    # V111: Títulos e linhas das seções
    foreach ($sec in $script:sectionTitles) { $sec.BackColor = $bgColor; $sec.ForeColor = $sectionFg }
    foreach ($ln in $script:sectionLines) { $ln.BackColor = $btnBorder }

    # V111: Todos os botões das seções (lista montada no layout) + Sair/Reiniciar
    $allButtons = @($script:todosBotoes) + @($buttonExit, $buttonExitRestart)

    foreach ($btn in $allButtons) {
        $currentFont = if ($btn -eq $buttonExit -or $btn -eq $buttonExitRestart) { $defaultFont } else { $buttonFont }
        Style-ButtonWithTheme $btn $btn.Text ($ToolTip.GetToolTip($btn)) $currentFont $btnBg $btnFg $btnBorder $btnHover $btnDown
        if ($btn -is [IdeiaInfo.Neon.Botao]) { $btn.Estilo = [IdeiaInfo.Neon.EstiloBotao]::Bloco }
    }
    if ($buttonExit -is [IdeiaInfo.Neon.Botao]) { $buttonExit.Estilo = [IdeiaInfo.Neon.EstiloBotao]::Fantasma }
    if ($buttonExitRestart -is [IdeiaInfo.Neon.Botao]) { $buttonExitRestart.Estilo = [IdeiaInfo.Neon.EstiloBotao]::Contorno; $buttonExitRestart.ForeColor = $P::Vermelho }
    # V111: Botões que mexem em segurança ficam com texto laranja
    foreach ($btn in @($buttonSmb, $buttonDisableBitLocker, $buttonControleInteligente)) { if ($btn -ne $null) { $btn.ForeColor = $warnFg } }
    $script:currentTheme = $ThemeName
    $form.Refresh()
}

# ######################################
# # CRIAÇÃO DOS BOTÕES (1 a 14)
# ######################################

# ######################################
# # GRUPO 1: CONFIGURACAO INICIAL ... (Botoes 1 a 4)
# ######################################
# --- Botao 1: Mudar Nomes (V108) ---
$buttonRename = New-Object IdeiaInfo.Neon.Botao
$buttonRename.Location = New-Object System.Drawing.Point($Column1X, $ButtonY)
$buttonRename.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonRename "1. Mudar Nomes" "Muda nome do PC e Nome Completo do usuário atual." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor # V107: Texto e Tooltip atualizados
$buttonRename.Add_MouseEnter({ Play-HoverSound }); $buttonRename.Add_Click({ Play-ClickSound; Start-RenameComputer })
$buttonRename.Visible = $false; $form.Controls.Add($buttonRename); $ControlsToAnimate.Add($buttonRename)

# --- Botao 2: Mostrar Icones Desktop ---
$buttonDesktopIcons = New-Object IdeiaInfo.Neon.Botao
$buttonDesktopIcons.Location = New-Object System.Drawing.Point($Column2X, $ButtonY)
$buttonDesktopIcons.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonDesktopIcons "2. Mostrar Icones" "Mostra os icones 'Computador', 'Ficheiros do Utilizador' e 'Rede' na Area de Trabalho." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonDesktopIcons.Add_MouseEnter({ Play-HoverSound }); $buttonDesktopIcons.Add_Click({ Play-ClickSound; Start-ShowDesktopIcons })
$buttonDesktopIcons.Visible = $false; $form.Controls.Add($buttonDesktopIcons); $ControlsToAnimate.Add($buttonDesktopIcons)

$ButtonY += $ButtonHeight + $ButtonSpacing # Incrementa a linha

# --- Botao 3: Definir Energia (Combinado) ---
$buttonPower = New-Object IdeiaInfo.Neon.Botao
$buttonPower.Location = New-Object System.Drawing.Point($Column1X, $ButtonY)
$buttonPower.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonPower "3. Definir Energia" "Define o plano de energia para 'Alto Desempenho' e configura para nunca desligar o monitor ou suspender (na Tomada e Bateria)." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonPower.Add_MouseEnter({ Play-HoverSound }); $buttonPower.Add_Click({ Play-ClickSound; Start-SetPowerNever })
$buttonPower.Visible = $false; $form.Controls.Add($buttonPower); $ControlsToAnimate.Add($buttonPower)

# --- Botao 4: Desativar Inicializacao Rapida ---
$buttonFastStartup = New-Object IdeiaInfo.Neon.Botao
$buttonFastStartup.Location = New-Object System.Drawing.Point($Column2X, $ButtonY)
$buttonFastStartup.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonFastStartup "4. Desat. Init. Rapida" "Desativa a funcionalidade de Inicializacao Rapida do Windows. Requer reinicio." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonFastStartup.Add_MouseEnter({ Play-HoverSound }); $buttonFastStartup.Add_Click({ Play-ClickSound; Start-DisableFastStartup })
$buttonFastStartup.Visible = $false; $form.Controls.Add($buttonFastStartup); $ControlsToAnimate.Add($buttonFastStartup)

$ButtonY += $ButtonHeight + $ButtonSpacing # Incrementa a linha

# ######################################
# # GRUPO 2: HARDWARE E DIAGNOSTICO ... (Botoes 5 a 7)
# ######################################
# --- Botao 5: Diagnostico de Drivers ---
$buttonDriverDiag = New-Object IdeiaInfo.Neon.Botao
$buttonDriverDiag.Location = New-Object System.Drawing.Point($Column1X, $ButtonY)
$buttonDriverDiag.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonDriverDiag "5. Diagnostico Drivers" "Abre Gestor de Dispositivos, DxDiag (Video/Som) e Camera para verificacao." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonDriverDiag.Add_MouseEnter({ Play-HoverSound }); $buttonDriverDiag.Add_Click({ Play-ClickSound; Start-DriverDiagnostics })
$buttonDriverDiag.Visible = $false; $form.Controls.Add($buttonDriverDiag); $ControlsToAnimate.Add($buttonDriverDiag)

# --- Botao 6: Configurar Impressora ---
$buttonPrinter = New-Object IdeiaInfo.Neon.Botao
$buttonPrinter.Location = New-Object System.Drawing.Point($Column2X, $ButtonY)
$buttonPrinter.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonPrinter "6. Configurar Impressora" "Inicia o assistente para criar um utilizador 'Impressora', aplicar correcoes e partilhar uma impressora." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonPrinter.Add_MouseEnter({ Play-HoverSound }); $buttonPrinter.Add_Click({ Play-ClickSound; Start-PrinterScript }) # V110: .Hide()/.Show() removidos
$buttonPrinter.Visible = $false; $form.Controls.Add($buttonPrinter); $ControlsToAnimate.Add($buttonPrinter)

$ButtonY += $ButtonHeight + $ButtonSpacing # Incrementa a linha

# --- Botao 7: Reiniciar Spooler ---
$buttonSpooler = New-Object IdeiaInfo.Neon.Botao
$buttonSpooler.Location = New-Object System.Drawing.Point($Column1X, $ButtonY)
$buttonSpooler.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonSpooler "7. Reiniciar Spooler" "Para e reinicia o servico Spooler de Impressao. Util para resolver problemas de impressao." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonSpooler.Add_MouseEnter({ Play-HoverSound }); $buttonSpooler.Add_Click({ Play-ClickSound; Start-RestartSpooler })
$buttonSpooler.Visible = $false; $form.Controls.Add($buttonSpooler); $ControlsToAnimate.Add($buttonSpooler)


# ######################################
# # GRUPO 3: INSTALACAO DE SOFTWARE ... (Botoes 8 a 10)
# ######################################

# --- Botao 8: Abrir Ninite.com ---
$buttonNinite = New-Object IdeiaInfo.Neon.Botao
$buttonNinite.Location = New-Object System.Drawing.Point($Column2X, $ButtonY)
$buttonNinite.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonNinite "8. Abrir Ninite.com" "Abre Ninite.com no navegador para instalar varios aplicativos populares de uma vez." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonNinite.Add_MouseEnter({ Play-HoverSound }); $buttonNinite.Add_Click({ Play-ClickSound; Start-OpenNinite })
$buttonNinite.Visible = $false; $form.Controls.Add($buttonNinite); $ControlsToAnimate.Add($buttonNinite)

$ButtonY += $ButtonHeight + $ButtonSpacing # Incrementa a linha

# --- Botao 9: Abrir Link de Download do Office 365 ---
$buttonDownloadOffice = New-Object IdeiaInfo.Neon.Botao
$buttonDownloadOffice.Location = New-Object System.Drawing.Point($Column1X, $ButtonY)
$buttonDownloadOffice.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonDownloadOffice "9. Download Office" "Abre o link direto para download do instalador online do Office 365 ProPlus x64 PT-BR." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonDownloadOffice.Add_MouseEnter({ Play-HoverSound }); $buttonDownloadOffice.Add_Click({ Play-ClickSound; Start-OpenOfficeDownloadLink })
$buttonDownloadOffice.Visible = $false; $form.Controls.Add($buttonDownloadOffice); $ControlsToAnimate.Add($buttonDownloadOffice)

# --- Botao 10: Criar Atalhos Office ---
$buttonOfficeShortcuts = New-Object IdeiaInfo.Neon.Botao
$buttonOfficeShortcuts.Location = New-Object System.Drawing.Point($Column2X, $ButtonY)
$buttonOfficeShortcuts.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonOfficeShortcuts "10. Criar Atalhos Office" "Tenta encontrar Word, Excel e PowerPoint e cria atalhos na Area de Trabalho." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonOfficeShortcuts.Add_MouseEnter({ Play-HoverSound }); $buttonOfficeShortcuts.Add_Click({ Play-ClickSound; Start-CreateOfficeShortcuts })
$buttonOfficeShortcuts.Visible = $false; $form.Controls.Add($buttonOfficeShortcuts); $ControlsToAnimate.Add($buttonOfficeShortcuts)

$ButtonY += $ButtonHeight + $ButtonSpacing # Incrementa a linha

# ######################################
# # GRUPO 4: AVANCADO / LABORATORIO ... (Botoes 11 a 14)
# ######################################

# --- Botao 11: Corrigir Compartilhamento de Rede (SMB) ---
$buttonSmb = New-Object IdeiaInfo.Neon.Botao
$buttonSmb.Location = New-Object System.Drawing.Point($Column1X, $ButtonY)
$buttonSmb.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonSmb "11. Corrigir Rede (SMB)" "AVISO: Reduz a seguranca. Permite acesso a partilhas de rede antigas. Requer reinicio." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonSmb.Add_MouseEnter({ Play-HoverSound }); $buttonSmb.Add_Click({ Play-ClickSound; Start-SmbScript }) # V110: .Hide()/.Show() removidos
$buttonSmb.Visible = $false; $form.Controls.Add($buttonSmb); $ControlsToAnimate.Add($buttonSmb)

# --- Botao 12: Ativar Windows e Office ---
$buttonNew = New-Object IdeiaInfo.Neon.Botao
$buttonNew.Location = New-Object System.Drawing.Point($Column2X, $ButtonY)
$buttonNew.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonNew "12. Ativar Windows/Office" "Executa o script de ativacao personalizado (Apenas para Laboratorio)." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonNew.Add_MouseEnter({ Play-HoverSound }); $buttonNew.Add_Click({ Play-ClickSound; Start-NewButtonAction }) # V110: .Hide()/.Show() removidos
$buttonNew.Visible = $false; $form.Controls.Add($buttonNew); $ControlsToAnimate.Add($buttonNew)

$ButtonY += $ButtonHeight + $ButtonSpacing # Incrementa a linha

# --- Botao 13: Desativar BitLocker (Lab) ---
$buttonDisableBitLocker = New-Object IdeiaInfo.Neon.Botao
$buttonDisableBitLocker.Location = New-Object System.Drawing.Point($Column1X, $ButtonY) # Coluna 1
$buttonDisableBitLocker.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonDisableBitLocker "13. Desativar BitLocker" "PERIGO: Inicia a descriptografia permanente da unidade C:. Use apenas em laboratorio." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonDisableBitLocker.Add_MouseEnter({ Play-HoverSound }); $buttonDisableBitLocker.Add_Click({ Play-ClickSound; Start-DisableBitLocker })
$buttonDisableBitLocker.Visible = $false; $form.Controls.Add($buttonDisableBitLocker); $ControlsToAnimate.Add($buttonDisableBitLocker)

# --- Botao 14: Instalar Win 11 (Bypass) - (NOVO V102) ---
$buttonInstallWin11 = New-Object IdeiaInfo.Neon.Botao
$buttonInstallWin11.Location = New-Object System.Drawing.Point($Column2X, $ButtonY) # Coluna 2
$buttonInstallWin11.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
Style-ButtonWithTheme $buttonInstallWin11 "14. Instalar Win 11" "Inicia a instalação do Win 11 a partir de uma ISO montada, ignorando os requisitos (TPM/CPU)." $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonInstallWin11.Add_MouseEnter({ Play-HoverSound }); $buttonInstallWin11.Add_Click({ Play-ClickSound; Start-InstallWin11 }) # V110: .Hide()/.Show() removidos
$buttonInstallWin11.Visible = $false; $form.Controls.Add($buttonInstallWin11); $ControlsToAnimate.Add($buttonInstallWin11)

# ######################################
# # V111: BOTÕES NOVOS (ferramentas de bancada)
# ######################################
function New-BotaoFerramenta {
    param([string]$Texto, [string]$Dica, [scriptblock]$Acao)
    $b = New-Object IdeiaInfo.Neon.Botao
    Style-ButtonWithTheme $b $Texto $Dica $buttonFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
    $b.Add_MouseEnter({ Play-HoverSound }); $b.Add_Click($Acao)
    $b.Visible = $false; $form.Controls.Add($b)
    return $b
}
$buttonInfoPC        = New-BotaoFerramenta "Info do PC e Saúde" "Mostra modelo, serial, CPU, RAM, vídeo, saúde dos discos (SMART), bateria e rede. Dá para copiar tudo." { Play-ClickSound; Show-InfoPC }
$buttonBateria       = New-BotaoFerramenta "Relatório Bateria" "Gera o relatório de bateria do Windows (notebook) na Área de Trabalho e abre no navegador." { Play-ClickSound; Start-RelatorioBateria }
$buttonRepararWindows = New-BotaoFerramenta "Reparar Windows" "Roda DISM RestoreHealth + SFC /scannow em segundo plano (15 a 40 min)." { Play-ClickSound; Start-RepararWindows }
$buttonLimparTemp    = New-BotaoFerramenta "Limpar Temporários" "Apaga arquivos temporários do usuário e do Windows e mostra quanto espaço liberou." { Play-ClickSound; Start-LimparTemporarios }
$buttonResetWU       = New-BotaoFerramenta "Resetar Win Update" "Para os serviços do Windows Update, limpa o cache (SoftwareDistribution/catroot2) e inicia de novo." { Play-ClickSound; Start-ResetWindowsUpdate }
$buttonTestarRede    = New-BotaoFerramenta "Testar Rede" "Testa IP, roteador, internet, DNS e navegação HTTPS e mostra o resultado no log." { Play-ClickSound; Start-TestarRede }
$buttonRepararRede   = New-BotaoFerramenta "Reparar Rede" "Limpa DNS, renova IP e reseta Winsock e TCP/IP. Recomenda reiniciar depois." { Play-ClickSound; Start-RepararRede }
$buttonControleInteligente = New-BotaoFerramenta "Desat. Ctrl. Inteligente" "Windows 11: desativa o Controle Inteligente de Aplicativos (Segurança do Windows), que bloqueia o Office e instaladores como o acesso remoto." { Play-ClickSound; Start-DesativarControleInteligente }
$buttonBackupDrivers = New-BotaoFerramenta "Salvar/Voltar Drivers" "Abre o menu de drivers: exportar todos os drivers para uma pasta (pendrive) ou restaurar de um backup." { Play-ClickSound; Show-MenuDrivers }

# ######################################
# # V111: LAYOUT POR CATEGORIAS
# # Botões em 3 colunas à esquerda, log de atividades na lateral direita.
# # Para incluir um botão novo, basta colocá-lo na lista da seção certa:
# # a numeração e a posição são automáticas.
# ######################################
$Secoes = @(
    @{ Titulo = "CONFIGURAÇÃO INICIAL";     Botoes = @($buttonRename, $buttonDesktopIcons, $buttonPower, $buttonFastStartup, $buttonDisableBitLocker, $buttonControleInteligente) },
    @{ Titulo = "DIAGNÓSTICO E REPARO";     Botoes = @($buttonInfoPC, $buttonDriverDiag, $buttonBateria, $buttonRepararWindows, $buttonLimparTemp, $buttonResetWU) },
    @{ Titulo = "IMPRESSORA E REDE";        Botoes = @($buttonPrinter, $buttonSpooler, $buttonSmb, $buttonTestarRede, $buttonRepararRede) },
    @{ Titulo = "PROGRAMAS E INSTALAÇÃO";   Botoes = @($buttonNinite, $buttonDownloadOffice, $buttonOfficeShortcuts, $buttonNew, $buttonInstallWin11, $buttonBackupDrivers) }
)
$LayoutMargin = 16; $LayoutCols = 3; $LayoutGap = 8; $PadCartao = 12
$ButtonHeight = 36; $ButtonWidth = 192
$AreaBotoesW = $LayoutCols * $ButtonWidth + ($LayoutCols - 1) * $LayoutGap
$script:sectionTitles = @(); $script:sectionLines = @(); $script:todosBotoes = @(); $script:cartoesPrincipal = @()

# Reordena a animação de abertura: cabeçalho, depois cada seção (título + botões)
$headerItems = @($ControlsToAnimate | Where-Object { $_ -eq $header -or $_ -eq $label -or $_ -eq $matrixIcon })
$ControlsToAnimate.Clear()
foreach ($c in $headerItems) { if ($c -ne $null) { $ControlsToAnimate.Add($c) } }

$TopoConteudo = $header.Height + 14
$ButtonY = $TopoConteudo
$numeroBotao = 0
foreach ($secao in $Secoes) {
    # V113: a seção é um cartão neon (o título fica desenhado no próprio cartão)
    $rows = [math]::Ceiling($secao.Botoes.Count / $LayoutCols)
    $cartaoSec = New-Cartao -X $LayoutMargin -Y $ButtonY -Largura ($AreaBotoesW + 2 * $PadCartao) -Altura (34 + $rows * ($ButtonHeight + 8) + 4) -Titulo $secao.Titulo
    $cartaoSec.CorTitulo = [IdeiaInfo.Neon.Paleta]::Ciano
    $cartaoSec.Visible = $false
    $form.Controls.Add($cartaoSec); $ControlsToAnimate.Add($cartaoSec)
    $script:cartoesPrincipal += $cartaoSec

    $i = 0
    foreach ($btn in $secao.Botoes) {
        $col = $i % $LayoutCols; $row = [math]::Floor($i / $LayoutCols)
        $cartaoSec.Controls.Add($btn)
        $btn.Location = New-Object System.Drawing.Point(($PadCartao + $col * ($ButtonWidth + $LayoutGap)), (32 + $row * ($ButtonHeight + 8)))
        $btn.Size = New-Object System.Drawing.Size($ButtonWidth, $ButtonHeight)
        # Numera na ordem em que aparece na tela (troca o número antigo do texto)
        $numeroBotao++
        $btn.Text = "$numeroBotao. " + ($btn.Text -replace '^\d+\.\s*', '')
        $ControlsToAnimate.Add($btn)
        $script:todosBotoes += $btn
        $i++
    }
    $ButtonY += $cartaoSec.Height + 10
}
$FimBotoesY = $ButtonY - 10

# --- ### ÁREA DE LOG (V111: na lateral direita) ### ---
$LogX = $LayoutMargin + $AreaBotoesW + 2 * $PadCartao + 12
$LogW = $form.ClientSize.Width - $LogX - $LayoutMargin

# --- Titulo do Log ---
# V113: o "título do log" agora é o cartão onde a caixa de log fica
$labelLog = New-Cartao -X $LogX -Y $TopoConteudo -Largura $LogW -Altura ($FimBotoesY - $TopoConteudo) -Titulo "Log de atividades"
$labelLog.CorTitulo = [IdeiaInfo.Neon.Paleta]::Ciano
$labelLog.Visible = $false
$form.Controls.Add($labelLog)

# --- Caixa de Log (RichTextBox) ---
$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.Location = New-Object System.Drawing.Point(12, 32)
$logBox.Size = New-Object System.Drawing.Size(($LogW - 20), ($FimBotoesY - $TopoConteudo - 44))
$logBox.Font = $logFont
$logBox.BackColor = $darkLogBackColor # V109: Cor de fundo específica
$logBox.ForeColor = $darkLogForeColor # V109: Cor de texto específica
$logBox.ReadOnly = $true
$logBox.BorderStyle = [System.Windows.Forms.BorderStyle]::None
$logBox.Visible = $false
$labelLog.Controls.Add($logBox)
$script:logBox = $logBox # Armazena na variável global

$ButtonY = $FimBotoesY + 14 # Linha do rodapé (Sair / Reiniciar / créditos)

# --- ### FIM DA ÁREA DE LOG ### ---


# ######################################
# # CONTROLES DE SAIDA
# ######################################

# --- Botao Sair (Não numerado) ---
$buttonExit = New-Object IdeiaInfo.Neon.Botao; $buttonExit.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 116), $ButtonY); $buttonExit.Size = New-Object System.Drawing.Size(100, 32);
Style-ButtonWithTheme $buttonExit "Sair" "Fecha a ferramenta. (Shift+Click para Easter Egg)" $defaultFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonExit.Add_MouseEnter({ Play-HoverSound });
$buttonExit.Add_Click({
    if ([System.Windows.Forms.Control]::ModifierKeys -eq [System.Windows.Forms.Keys]::Shift) {
        # Easter Egg Death Note
        Add-Log "Easter Egg: Death Note ativado." -Type "Warning"
        if ($deathNoteBGImage -ne $null) {
            foreach ($control in $ControlsToAnimate) { if($control.Visible){$control.Visible = $false} }
            if($labelCredit.Visible){$labelCredit.Visible = $false}
            if ($script:logBox.Visible) { $script:logBox.Visible = $false } # V109
            if ($labelLog.Visible) { $labelLog.Visible = $false } # V109
            
            $form.Refresh()
            $form.BackgroundImageLayout = [System.Windows.Forms.ImageLayout]::Zoom
            $form.BackgroundImage = $deathNoteBGImage
            $form.Refresh()
            if ($deathNoteSoundPlayer) { try { $deathNoteSoundPlayer.PlaySync() } catch { Add-Log "Erro ao tocar Death_note.wav" -Type "Error"; Start-Sleep -Seconds 3 } } else { Play-ClickSound; Start-Sleep -Seconds 3 }
            $form.BackgroundImage = $null
        } else {
             if ($deathNoteSoundPlayer) { try { $deathNoteSoundPlayer.PlaySync() } catch { Play-ClickSound } } else { Play-ClickSound }
        }
        Play-ClosingAnimationAndClose # V104: CORRIGIDO (removido '()')
    } else {
        Play-ClickSound
        Play-ClosingAnimationAndClose # V104: CORRIGIDO (removido '()')
    }
})
$buttonExit.Visible = $false; $form.Controls.Add($buttonExit); $ControlsToAnimate.Add($buttonExit);

# --- Botao Reiniciar (Não numerado) ---
$buttonExitRestart = New-Object IdeiaInfo.Neon.Botao; $buttonExitRestart.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 224), $ButtonY); $buttonExitRestart.Size = New-Object System.Drawing.Size(100, 32);
Style-ButtonWithTheme $buttonExitRestart "Reiniciar" "Reinicia o computador." $defaultFont $darkButtonBackColor $darkButtonForeColor $darkButtonBorderColor $darkButtonMouseOverColor $darkButtonMouseDownColor
$buttonExitRestart.Add_MouseEnter({ Play-HoverSound });
$buttonExitRestart.Add_Click({
    Play-ClickSound
    $confirmRestart = [IdeiaInfo.Neon.Caixa]::Show("Tem a certeza que deseja reiniciar o computador agora?", "Confirmar Reinicio", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
    if ($confirmRestart -eq 'Yes') {
        # V103: Parar a musica antes de reiniciar
        if ($backgroundMusicPlayer -ne $null) { try { $backgroundMusicPlayer.Stop() } catch {} }
        Add-Log "REINICIANDO O COMPUTADOR..." -Type "Error"
        Start-Sleep -Seconds 1
        Restart-Computer -Force
    }
})
$buttonExitRestart.Visible = $false; $form.Controls.Add($buttonExitRestart); $ControlsToAnimate.Add($buttonExitRestart)

# --- Imagem do Robo ---
$robotPath = "$PSScriptRoot\robo.png"
$robotImage = $null
if (Test-Path $robotPath) {
    $robotImage = New-Object System.Windows.Forms.PictureBox
    $robotImage.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 270), $buttonExit.Location.Y)
    $robotImage.Size = New-Object System.Drawing.Size(30, 30)
    $robotImage.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $robotImage.BackColor = $darkBackColor
    $robotImage.Visible = $false
    $robotImage.Image = [System.Drawing.Image]::FromFile($robotPath)
    
    # --- V106: LÓGICA DE CLIQUE COM PlaySync() ---
    $robotImage.Add_Click({
        if ($robotSoundPlayer) {
            try { $robotSoundPlayer.PlaySync() } catch { Play-ClickSound } # Usa PlaySync()
        } else { Play-ClickSound }
        
        Resume-BackgroundMusic # <-- V105: Reinicia a música APÓS PlaySync() terminar
    })
    # --- FIM V106 ---
    
    $ToolTip.SetToolTip($robotImage, "Obrigado por usar a ferramenta!")
    $form.Controls.Add($robotImage)
    $ControlsToAnimate.Add($robotImage)
} else { Add-Log "Imagem 'robo.png' nao encontrada." -Type "Warning" }
# V111: Créditos ficam à esquerda, na mesma linha dos botões Sair/Reiniciar

# --- Creditos ---
# --- V112: Botão "Mais Ferramentas" (abre o submenu com as ferramentas extras) ---
$buttonMais = New-Object IdeiaInfo.Neon.Botao
$buttonMais.Location = New-Object System.Drawing.Point($LayoutMargin, $ButtonY)
$buttonMais.Size = New-Object System.Drawing.Size(($ButtonWidth + 20), 34)
Style-ButtonWithTheme $buttonMais ("Mais Ferramentas  " + [char]0x25B8) "Pós-formatação, remover apps, data e hora, chave da BIOS, histórico do Windows, ponto de restauração, teste de disco, chkdsk, teste de tela e teclado, Wi-Fi." $buttonFont $accentColor ([System.Drawing.Color]::White) $accentColor ([System.Drawing.Color]::FromArgb(255, 0, 95, 170)) ([System.Drawing.Color]::FromArgb(255, 0, 80, 145))
$buttonMais.Estilo = [IdeiaInfo.Neon.EstiloBotao]::Principal
$buttonMais.Add_Click({ Play-ClickSound; Show-MaisFerramentas })
$buttonMais.Visible = $false; $form.Controls.Add($buttonMais); $ControlsToAnimate.Add($buttonMais)

$labelCredit = New-Object System.Windows.Forms.Label; $labelCredit.Location = New-Object System.Drawing.Point(($LayoutMargin + $ButtonWidth + 36), $ButtonY); $labelCredit.Size = New-Object System.Drawing.Size(300, 34); $labelCredit.Text = "TecBox  ·  V113"; $labelCredit.TextAlign = "MiddleLeft"; $labelCredit.Font = $creditFont; $labelCredit.ForeColor = $darkForeColor; $labelCredit.BackColor = $darkBackColor;
$labelCredit.Visible = $false;
# V111: Easter egg "Fuleiro" (5 cliques nos créditos) removido

$form.Controls.Add($labelCredit) # Adiciona ANTES do evento Shown

# --- ### EVENTO 'Shown' PARA ANIMACAO DE ABERTURA ### ---
$form.Add_Shown({
    # V112: quando a ferramenta se reabre como administrador com -WindowStyle Hidden,
    # o Windows aplica o "escondido" à primeira janela dela. Força a janela a aparecer.
    try {
        if (-not [IdeiaInfo.JanelaConsole]::IsWindowVisible($form.Handle)) {
            [void][IdeiaInfo.JanelaConsole]::ShowWindow($form.Handle, 5) # 5 = mostrar
            Write-Etapa "Janela estava invisivel: forcada a aparecer"
        }
    } catch {}
    try { $form.Activate() } catch {}
    Write-Etapa ("Janela aberta | PID {0}" -f $PID) # o iniciar.ps1 usa o PID para saber quando a ferramenta fechou
    Hide-ConsoleWindow # V111: esconde o console assim que a janela aparece

    # V98: Easter Egg de Abertura Rara
    if ($script:playSpecialOpening -eq $true) {
        if ($specialOpeningBGImage -ne $null -and $specialOpeningSoundPlayer -ne $null) {
            $form.BackgroundImageLayout = [System.Windows.Forms.ImageLayout]::Zoom
            $form.BackgroundImage = $specialOpeningBGImage
            $form.Refresh()
            try { $specialOpeningSoundPlayer.PlaySync() } catch { Add-Log "Erro ao tocar special_opening_sound.wav" -Type "Error"; Start-Sleep -Seconds 3 } # .PlaySync() é intencional
            $form.BackgroundImage = $null
            $form.Refresh()
        }
    }
    # Fim do Easter Egg V98

    $form.Refresh()
    Start-Sleep -Milliseconds 100

    # V103: Tocar a musica de fundo (se não estiver mutado e o player existir)
    # V105: Abertura Rara (Acima) usa PlaySync(), então a música de fundo SÓ começará DEPOIS, o que é perfeito.
    #if ($backgroundMusicPlayer -ne $null -and $script:isMuted -eq $false) {
    #    try { $backgroundMusicPlayer.PlayLooping() } catch { Add-Log "Erro ao tocar background_music.wav" -Type "Error" }
    #}

    # V111: Posiciona o ícone de tema no canto direito do cabeçalho
    $iconSize = 30

    if ($matrixIcon -ne $null) {
        try {
            $matrixIconX = $header.ClientSize.Width - $iconSize - 18
            $matrixIcon.Location = New-Object System.Drawing.Point($matrixIconX, 27)
        } catch {
            Add-Log "ERRO ao calcular a posição dos ícones: $($_.Exception.Message)" -Type "Error"
        }
    }

    # Anima os Botoes (e Icones) em cascata
    foreach ($control in $ControlsToAnimate) {
        Start-Sleep -Milliseconds 50
        $control.Visible = $true
        $form.Refresh()
    }
    
    # V109: Anima o Log e os Creditos no final
    Start-Sleep -Milliseconds 50
    $labelLog.Visible = $true # Torna o titulo do log visível
    $script:logBox.Visible = $true # Torna o log visível
    $form.Refresh()
    
    Start-Sleep -Milliseconds 50
    $labelCredit.Visible = $true # Torna os créditos visíveis SÓ AGORA
    $form.Refresh()
    
    Add-Log "Interface carregada. Aguardando comandos..." -Type "Success"
})

# --- ### EVENTO 'FormClosing' PARA ANIMACAO E SOM DE FECHO ### ---
$form.Add_FormClosing({
    param($sender, $e)
    if ($script:isClosing -eq $true) {
        $e.Cancel = $false
        return
    }
    $e.Cancel = $true
    Play-ClosingAnimationAndClose # V104: CORRIGIDO (removido '()')
})

# --- V111: Altura da janela conforme o conteúdo e cores iniciais ---
$form.ClientSize = New-Object System.Drawing.Size($form.ClientSize.Width, ($labelCredit.Bottom + 12))
Set-Theme -ThemeName 'dark'

# --- V114: senha (só pede se SAL e HASH estiverem preenchidos lá em cima) ---
if ($script:senhaHash) {
    Write-Etapa ("Janela aberta | PID {0} (pedindo senha)" -f $PID) # o iniciar.ps1 espera essa linha; sem ela acharia que travou
    if (-not (Test-SenhaAbertura)) {
        Write-Etapa "Senha não confirmada"
        Write-Etapa "Janela fechada"
        Restore-ConsoleWindow
        Start-LimpezaFinal
        return
    }
}

# --- Mostrar a janela ---
Write-Etapa "Janela montada, abrindo"
[void]$form.ShowDialog()
Write-Etapa "Janela fechada"
Restore-ConsoleWindow
Start-LimpezaFinal