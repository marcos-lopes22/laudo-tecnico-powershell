#Requires -Version 5.1
<#
.SYNOPSIS
    Script para criar Laudo Tecnico de Analise de Maquina.

.DESCRIPTION
    Coleta dados do sistema (hardware e software) e gera PDF automaticamente.
    Inclui classificacao de tier, top 20 aplicacoes pesadas e analise de gargalos.

.NOTES
    Autor: Marcos Lopes da Silva
    Data: 27/07/2026
    Versao: 1.4 (17/12/2026) - modo de execucao escolhido no inicio (administrador
            via UAC ou usuario atual sem elevacao); script unico, sem .bat.
    Versao 1.3 (20/11/2026) - execucao elevada com conta admin do Entra ID,
            laudo salvo no Downloads do colaborador logado, e-mail detectado
            automaticamente, diagnostico rapido removido.
    
    Execute como Administrador para melhor desempenho.

.EXAMPLE
    .\Criar_Laudo_Tecnico.ps1
    
    Executa o script e gera o laudo tecnico.
#>

[CmdletBinding()]
param(
    # Preenchidos automaticamente pela propria instancia nao elevada antes do UAC.
    # Garantem que o laudo seja salvo no perfil do COLABORADOR, e nao do admin.
    [string]$UsuarioSID,
    [string]$PastaDestino,
    [string]$EmailColaborador,
    # Auto: pergunta no inicio. Admin: reabre elevado (UAC). Usuario: segue na sessao atual, sem elevacao.
    [ValidateSet('Auto','Admin','Usuario')]
    [string]$Modo = 'Auto'
)

# ========================
# CONFIGURACAO DA EMPRESA (ajuste antes de usar)
# ========================
$EmpresaNome             = 'Sua Empresa'                 # aparece na janela e no laudo
$DominioCorporativo      = 'suaempresa.com.br'           # dominio aceito para o e-mail do colaborador (contas pessoais sao ignoradas)
$EmailResponsavelTecnico = 'suporte@suaempresa.com.br'   # e-mail do responsavel tecnico impresso no laudo
$PastaTrabalho           = 'LaudoTI'                     # nome da pasta temporaria em %PUBLIC% e %TEMP%

function Test-EmailCorporativo {
    param([string]$Email)
    if (-not $Email) { return $false }
    return ($Email.Trim() -match ('^[^@\s]+@' + [regex]::Escape($DominioCorporativo) + '$'))
}

# ========================
# FUNCOES
# ========================

function Test-Administrator {
    <#
    .SYNOPSIS
        Verifica se o script esta sendo executado como administrador.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param()
    
    try {
        $user = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($user)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        Write-Warning "Erro ao verificar permissao de administrador: $_"
        return $false
    }
}

function Get-InteractiveUser {
    <#
    .SYNOPSIS
        Identifica o COLABORADOR logado na sessao (nao o admin que elevou o script).
    .DESCRIPTION
        Em maquinas Entra ID (AzureAD), o nome exibido (AzureAD\Fulano) quase nunca
        coincide com a pasta do perfil (C:\Users\fulano.silva). Por isso o usuario e
        resolvido pelo SID, e o perfil e lido do ProfileList pelo SID.
        Ordem: SID recebido por parametro > dono do explorer.exe da sessao atual >
        Win32_ComputerSystem.UserName > usuario do processo atual.
    .PARAMETER Sid
        SID ja conhecido (passado pela instancia nao elevada antes do UAC).
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param(
        [string]$Sid
    )

    # Metodo 1 e o SID recebido por parametro.
    # Metodo 2: dono do explorer.exe na MESMA sessao deste processo (evita pegar outro usuario logado via troca rapida)
    if (-not $Sid) {
        try {
            $MySession = (Get-Process -Id $PID).SessionId
            $Explorer = Get-CimInstance -ClassName Win32_Process -Filter "Name = 'explorer.exe'" -ErrorAction Stop |
                Where-Object { $_.SessionId -eq $MySession } | Select-Object -First 1
            if ($Explorer) {
                $OwnerSid = Invoke-CimMethod -InputObject $Explorer -MethodName GetOwnerSid -ErrorAction Stop
                if ($OwnerSid.Sid) { $Sid = $OwnerSid.Sid; Write-Verbose "SID via explorer.exe: $Sid" }
            }
        }
        catch { Write-Verbose "Deteccao via explorer.exe falhou: $_" }
    }

    # Metodo 3: Win32_ComputerSystem.UserName -> SID
    if (-not $Sid) {
        try {
            $CsUser = (Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).UserName
            if ($CsUser) {
                $Sid = ([Security.Principal.NTAccount]$CsUser).Translate([Security.Principal.SecurityIdentifier]).Value
                Write-Verbose "SID via Win32_ComputerSystem: $Sid"
            }
        }
        catch { Write-Verbose "Deteccao via Win32_ComputerSystem falhou: $_" }
    }

    # Ultimo fallback: o proprio processo
    if (-not $Sid) { $Sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value }

    # Nome da conta (DOMINIO\usuario)
    $Account = $null
    try { $Account = ([Security.Principal.SecurityIdentifier]$Sid).Translate([Security.Principal.NTAccount]).Value } catch { }
    if (-not $Account) { $Account = "$env:USERDOMAIN\$env:USERNAME" }
    $Parts = $Account -split '\\', 2

    # Perfil real pelo SID
    $ProfilePath = $null
    try {
        $ProfilePath = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$Sid" -ErrorAction Stop).ProfileImagePath
        $ProfilePath = [Environment]::ExpandEnvironmentVariables($ProfilePath)
    }
    catch { }
    if (-not $ProfilePath -or -not (Test-Path $ProfilePath)) {
        $ProfilePath = "C:\Users\$($Parts[-1])"
    }

    return [PSCustomObject]@{
        Sid         = $Sid
        Account     = $Account
        Domain      = if ($Parts.Count -gt 1) { $Parts[0] } else { $env:COMPUTERNAME }
        Name        = $Parts[-1]
        ProfilePath = $ProfilePath
    }
}

function Get-UserEmail {
    <#
    .SYNOPSIS
        Detecta o e-mail da conta Microsoft com que o colaborador entrou no Windows.
    .DESCRIPTION
        Prioriza a conta de LOGON do Windows (Entra ID / conta Microsoft):
        cache de identidade do Windows (IdentityStore) > IdentityCRL (conta Microsoft
        vinculada ao usuario). OneDrive e Office sao usados so como ultimo recurso.
        Le pelo SID, funcionando mesmo elevado como admin.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$Sid
    )

    $Candidatos = @()

    # 1) IdentityStore (UPN da conta AzureAD usada no logon)
    try {
        $Cache = "HKLM:\SOFTWARE\Microsoft\IdentityStore\Cache\$Sid\IdentityCache\$Sid"
        $Candidatos += (Get-ItemProperty -Path $Cache -ErrorAction Stop).UserName
    } catch { }

    # 1b) Conta Microsoft vinculada ao logon (IdentityCRL)
    try {
        Get-ChildItem -Path "Registry::HKEY_USERS\$Sid\Software\Microsoft\IdentityCRL\UserExtendedProperties" -ErrorAction Stop |
            ForEach-Object { $Candidatos += $_.PSChildName }
    } catch { }

    # 2) OneDrive corporativo
    try {
        $Candidatos += (Get-ItemProperty -Path "Registry::HKEY_USERS\$Sid\Software\Microsoft\OneDrive\Accounts\Business1" -ErrorAction Stop).UserEmail
    } catch { }

    # 3) Office
    try {
        Get-ChildItem -Path "Registry::HKEY_USERS\$Sid\Software\Microsoft\Office\16.0\Common\Identity\Identities" -ErrorAction Stop |
            ForEach-Object { $Candidatos += (Get-ItemProperty -Path $_.PSPath -ErrorAction SilentlyContinue).EmailAddress }
    } catch { }

    # Somente conta corporativa (@$DominioCorporativo). Gmail, Outlook/Hotmail pessoal etc. sao descartados.
    foreach ($c in $Candidatos) {
        if (Test-EmailCorporativo $c) { return $c.Trim().ToLower() }
    }
    return $null
}

function Get-UserDownloadsFolder {
    <#
    .SYNOPSIS
        Retorna a pasta Downloads do colaborador (considerando redirecionamento).
    .DESCRIPTION
        Le o hive do proprio usuario em HKEY_USERS\<SID> (carregado enquanto ele esta
        logado). %USERPROFILE% e expandido com o perfil do COLABORADOR, nao com o do
        admin - ExpandEnvironmentVariables usaria o perfil do processo elevado.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$Sid,
        [Parameter(Mandatory)][string]$ProfilePath
    )

    $Raw = $null
    try {
        $Key = "Registry::HKEY_USERS\$Sid\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
        $Raw = (Get-ItemProperty -Path $Key -ErrorAction Stop).'{374DE290-123F-4565-9164-39C4925E467B}'
    }
    catch { Write-Verbose "Hive do usuario nao acessivel: $_" }

    if ($Raw) {
        $Expanded = $Raw -ireplace '%USERPROFILE%', $ProfilePath
        $Expanded = $Expanded -ireplace '%USERNAME%', (Split-Path $ProfilePath -Leaf)
        $Expanded = [Environment]::ExpandEnvironmentVariables($Expanded)   # demais variaveis (ex.: %OneDrive%) raramente aparecem aqui
        if ($Expanded -notmatch '%') { return $Expanded }
    }
    return (Join-Path $ProfilePath 'Downloads')
}

function Get-BrowserPath {
    <#
    .SYNOPSIS
        Obtem o caminho do navegador para conversao HTML para PDF.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param()
    
    $browserPaths = @(
        "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        "C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        "$env:LOCALAPPDATA\Microsoft\Edge\Application\msedge.exe",
        "C:\Program Files\Google\Chrome\Application\chrome.exe",
        "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe"
    )
    
    foreach ($path in $browserPaths) {
        if (Test-Path -Path $path) {
            Write-Verbose "Navegador encontrado: $path"
            return $path
        }
    }
    
    Write-Warning "Nenhum navegador encontrado para conversao PDF"
    return $null
}

function Get-TierClassification {
    <#
    .SYNOPSIS
        Classifica o hardware da maquina em um tier.
    .DESCRIPTION
        Analisa threads da CPU, RAM e SSD para determinar se o equipamento e
        Avancado, Intermediario, Basico ou Nao Classificado.
        Retorna objeto com tier e avisos de nao conformidade.
    .PARAMETER Threads
        Quantidade de threads (processadores logicos) da CPU.
    .PARAMETER RamGB
        Quantidade de memoria RAM em GB.
    .PARAMETER SsdGB
        Tamanho do armazenamento em GB.
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param(
        [Parameter(Mandatory)]
        [int]$Threads,
        
        [Parameter(Mandatory)]
        [double]$RamGB,
        
        [Parameter(Mandatory)]
        [double]$SsdGB
    )
    
    # Tier Avancado: 16 threads / 32 GB RAM / 237 GB SSD
    if ($Threads -ge 16 -and $RamGB -ge 32 -and $SsdGB -ge 237) {
        return [PSCustomObject]@{ Tier = "Avancado"; Avisos = @() }
    }
    
    # Tier Intermediario: 12 threads / 16 GB RAM / 237 GB SSD
    if ($Threads -ge 12 -and $RamGB -ge 16 -and $SsdGB -ge 237) {
        return [PSCustomObject]@{ Tier = "Intermediario"; Avisos = @() }
    }
    
    # Tier Basico: 8 threads / 16 GB RAM / 237 GB SSD
    if ($Threads -ge 8 -and $RamGB -ge 16 -and $SsdGB -ge 237) {
        return [PSCustomObject]@{
            Tier = "Basico"
            Avisos = @("O equipamento atende apenas para tarefas basicas do dia a dia.")
        }
    }
    
    # Nao Classificado - identificar componentes fora do criterio minimo
    $Avisos = @()
    if ($Threads -lt 8) {
        $Avisos += "Processador com menos de 8 threads (minimo 8 para tarefas basicas)."
    }
    if ($RamGB -lt 16) {
        $Avisos += "Memoria RAM insuficiente (minimo 16 GB para tarefas basicas)."
    }
    if ($SsdGB -lt 237) {
        $Avisos += "Armazenamento insuficiente (minimo 237 GB para tarefas basicas)."
    }
    $Avisos += "O equipamento NAO atende os requisitos minimos para tarefas basicas. Solicite revisao do hardware."
    
    return [PSCustomObject]@{ Tier = "Nao Classificado"; Avisos = $Avisos }
}

function Get-TierDescricao {
    <#
    .SYNOPSIS
        Retorna o veredicto e as capacidades da maquina conforme o tier atribuido.
    .DESCRIPTION
        Traduz o tier (Avancado, Intermediario, Basico ou Nao Classificado) em um
        veredicto textual e na lista de tarefas que o equipamento e capaz de executar.
    .PARAMETER Tier
        Tier atribuido pela funcao Get-TierClassification.
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param(
        [Parameter(Mandatory)]
        [string]$Tier
    )

    switch ($Tier) {
        "Avancado" {
            return [PSCustomObject]@{
                Veredicto   = "EQUIPAMENTO AVANCADO - APTO PARA DESENVOLVIMENTO DE IA E CARGAS PESADAS"
                Classe      = "ok"
                Capacidades = @(
                    "Desenvolvimento de IA e Machine Learning (treino e ajuste de modelos)",
                    "Treino de modelos em Python (Jupyter, TensorFlow, PyTorch)",
                    "IDEs pesadas (Cursor, PyCharm, IntelliJ) e compilacao rapida",
                    "Containers e virtualizacao para IA (Docker, WSL2, VMs)",
                    "Processamento intensivo de dados (CPU/GPU)"
                )
            }
        }
        "Intermediario" {
            return [PSCustomObject]@{
                Veredicto   = "EQUIPAMENTO INTERMEDIARIO - APTO PARA QA (TESTES) E TAREFAS INTERMEDIARIAS"
                Classe      = "ok"
                Capacidades = @(
                    "Automacao de testes (Playwright, Selenium, Cypress)",
                    "Testes de API (Postman, Insomnia, SoapUI)",
                    "Testes manuais e gestao de defeitos (Jira, TestRail)",
                    "Execucao de suites de regressao",
                    "Ambientes de teste locais (Docker)"
                )
            }
        }
        "Basico" {
            return [PSCustomObject]@{
                Veredicto   = "EQUIPAMENTO BASICO - APTO PARA NAVEGACAO, PLANILHAS E TAREFAS BASICAS"
                Classe      = "highlight"
                Capacidades = @(
                    "Navegacao web (Edge, Chrome)",
                    "Planilhas e documentos (Word, Excel, PowerPoint)",
                    "E-mail e comunicacao (Outlook, Teams)",
                    "Sistemas web e intranet",
                    "Tarefas administrativas do dia a dia"
                )
            }
        }
        default {
            return [PSCustomObject]@{
                Veredicto   = "EQUIPAMENTO NAO CLASSIFICADO - NAO ATENDE AOS REQUISITOS MINIMOS"
                Classe      = "critical"
                Capacidades = @(
                    "Uso corporativo nao recomendado ate regularizacao do hardware",
                    "Solicitar revisao/upgrade de hardware"
                )
            }
        }
    }
}

function Get-HeavyApplications {
    <#
    .SYNOPSIS
        Coleta as top 20 aplicacoes pesadas instaladas.
    .DESCRIPTION
        Usa multiplos metodos para detectar aplicativos instalados:
        1. Registro do Windows (HKLM/HKCU Uninstall)
        2. Pastas de programas comuns (Program Files, User Profile)
        3. Atalhos do Menu Iniciar
        4. Caminhos conhecidos de apps comuns
        Exclui apenas componentes nativos do Windows e infraestrutura.
    #>
    [CmdletBinding()]
    [OutputType([array])]
    param(
        [Parameter(Mandatory=$false)]
        [string]$LoggedUserProfile,

        [Parameter(Mandatory=$false)]
        [string]$LoggedUserSID
    )

    # Caminhos do COLABORADOR (quando elevado com outra conta, $env:* aponta para o admin)
    $UserLocalAppData = if ($LoggedUserProfile) { "$LoggedUserProfile\AppData\Local" } else { "$env:LOCALAPPDATA" }
    $UserAppData      = if ($LoggedUserProfile) { "$LoggedUserProfile\AppData\Roaming" } else { "$env:APPDATA" }
    $UserHome         = if ($LoggedUserProfile) { $LoggedUserProfile } else { "$env:USERPROFILE" }
    $UserUninstallKey = if ($LoggedUserSID -and (Test-Path "Registry::HKEY_USERS\$LoggedUserSID")) {
        "Registry::HKEY_USERS\$LoggedUserSID\Software\Microsoft\Windows\CurrentVersion\Uninstall\*"
    } else {
        "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*"
    }
    
    # PADROES DE EXCLUSAO
    $ExcludePatterns = @(
        "Microsoft Windows", "Windows SDK", "Windows Driver Package",
        "Windows Hotfix", "Windows Update", "Windows Defender",
        "Windows Firewall", "Windows Media Player", "Windows Photo Viewer",
        "Windows Calculator", "Windows Clock", "Windows Maps", "Windows Mail",
        "Windows Camera", "Windows Alarms", "Windows Feedback Hub",
        "Windows Get Help", "Windows Tips", "Windows Terminal",
        "Windows PowerShell", "Windows Notepad", "Windows Paint",
        "Windows Snipping Tool", "Windows Voice Recorder", "Windows Security",
        "Windows Web Experience Pack", "Windows App SDK", "Windows Capabilities",
        "Web Experience", "Notas Autoadesivas", "Relogio do Windows",
        "Pacote de Experiencia Local", "Pacote de Experiencia",
        "Microsoft Edge", "Microsoft Visual C++", ".NET Framework",
        ".NET Runtime", "Microsoft .NET", "Microsoft VC redistributable",
        "Microsoft VC Redistributable", "VC Runtime", "VCRuntime",
        "Xbox", "OneDrive", "Skype", "Microsoft Teams",
        "Microsoft Office", "Office 16", "Office16",
        "Microsoft OneNote", "Microsoft Outlook", "Microsoft Word",
        "Microsoft Excel", "Microsoft PowerPoint", "Microsoft Access",
        "Microsoft Publisher", "Microsoft InfoPath", "Microsoft Visio",
        "Microsoft Project", "Microsoft SharePoint", "Microsoft Lync",
        "Microsoft Silverlight", "Microsoft SQL Server", "SQL Server",
        "Microsoft Azure", "Azure CLI", "Azure Functions",
        "Microsoft Intune", "Microsoft SCCM", "Microsoft Endpoint",
        "Microsoft Security", "Microsoft Defender", "Microsoft Bing",
        "Microsoft PowerToys", "PowerToys", "Microsoft Windows SDK",
        "Microsoft Device Inventory Agent", "Microsoft Update Health Tools",
        "Microsoft Edge WebView2", "WebView2",
        "AMD", "Intel(R)", "Intel Corporation", "NVIDIA", "Realtek",
        "Qualcomm", "Broadcom", "Synaptics", "Conexant", "Dolby",
        "Realtek Semiconductor", "Realtek Audio Console",
        "Google Chrome", "Mozilla Firefox", "Opera", "Brave",
        "Vivaldi", "Tor Browser", "Arc",
        "SplashTop", "Splashtop", "GlobalProtect",
        "GLPI", "Sophos", "Antivirus", "Antimalware", "CrowdStrike",
        "Sentinel", "Carbon Black", "Tanium", "SCCM", "Intune", "JAMF",
        "Lansweeper", "PDQ Deploy", "PDQ Inventory", "TeamViewer",
        "AnyDesk", "ConnectWise", "SolarWinds", "NinjaRMM", "Atera",
        "Datto", "Kaseya", "ManageEngine", "ServiceNow",
        "Fortinet", "Palo Alto", "Cisco", "Check Point",
        "Webex", "Zoom Workplace", "HitmanPro",
        "Windows Subsystem for Linux", "WSL", "GitHub Desktop",
        "C++ Runtime", "Visual C++ Runtime", "VC Redist",
        "Java Runtime", "JRE", "Java(TM)", "OpenJDK",
        "Microsoft Store", "Windows Store", "App Installer",
        "Desktop App Installer", "Webp Image Extension",
        "HEIF Image Extension", "HEVC Video Extension",
        "VP9 Video Extensions", "AV1 Video Extension",
        "Raw Image Extension", "Screenshots",
        "Alarms", "Calculator", "Camera", "Maps", "Mail",
        "Weather", "News", "Sports", "Finance", "Solitaire",
        "Paint 3D", "3D Viewer", "Mixed Reality",
        "Telemetry", "Diagnostics", "CEIP", "Customer Experience",
        "Application Experience", "Program Compatibility",
        "Windows Error Reporting", "Problem Reports",
        "Security Update", "Cumulative Update",
        "Feature Update", "Service Pack", "Hotfix",
        "Update for Windows", "Servicing Stack",
        "Microsoft Corporation"
    )
    
    # Apps que devem ser INCLUIDOS mesmo se parecem Microsoft
    $ForceInclude = @("OpenCode", "VS Code", "Visual Studio Code", "Cursor", "PowerToys")
    
    # Pastas do sistema para excluir
    $SystemFolders = @(
        "Microsoft", "Common Files", "Google", "WSL", "Windows NT",
        "Windows Defender", "Windows Kits", "WindowsPowerShell",
        "Microsoft.NET", "Microsoft Visual Studio", "Microsoft SDKs",
        "PackageManagement", "NuGet", "Reference Assemblies",
        "MSBuild", "PowerShell", "Uninstall Information",
        "Windows Performance Toolkit", "Windows Security",
        "Internet Information Services", "Windows NTAccessories",
        "Windows Portable Devices", "Windows Sidebar"
    )
    
    # Mapeamento de nomes de pastas
    $FolderNameMap = @{
        "Poly" = "Poly Studio"
    }
    
    $AllPrograms = [System.Collections.Generic.List[object]]::new()
    $SeenNames = @{}
    
    # === METODO 1: REGISTRO DO WINDOWS ===
    $RegistryPaths = @(
        "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        $UserUninstallKey
    )
    
    foreach ($Path in $RegistryPaths) {
        try {
            $Programs = Get-ItemProperty -Path $Path -ErrorAction SilentlyContinue | 
                Where-Object { 
                    $DisplayName = if ($_.DisplayName) { $_.DisplayName.Trim() } else { $null }
                    $Publisher = if ($_.Publisher) { $_.Publisher.Trim() } else { $null }
                    
                    if (-not $DisplayName) { return $false }
                    if ($_.SystemComponent -eq 1) { return $false }
                    if ($_.ReleaseType -in @("Update", "Hotfix", "Security Update")) { return $false }
                    if ($_.ParentKeyName) { return $false }
                    if ($DisplayName -match "^KB\d+") { return $false }
                    
                    # ForceInclude - incluir mesmo se parecem Microsoft
                    $Force = $false
                    foreach ($fi in $ForceInclude) {
                        if ($DisplayName -like "*$fi*") { $Force = $true; break }
                    }
                    if ($Force) {
                        # Limpar nome: remover versao no final (ex: "OpenCode 1.18.4" -> "OpenCode")
                        $_.DisplayName = $DisplayName -replace '\s+\d+(\.\d+)*\s*$', ''
                        return $true
                    }
                    
                    # Excluir por padroes
                    foreach ($Pattern in $ExcludePatterns) {
                        if ($DisplayName -like "*$Pattern*") { return $false }
                        if ($Publisher -and $Publisher -like "*$Pattern*") { return $false }
                    }
                    
                    return $true
                } |
                Select-Object -Property DisplayName, DisplayVersion, Publisher, 
                    @{N='EstimatedSizeMB';E={
                        if ($_.EstimatedSize -and $_.EstimatedSize -gt 0) {
                            [math]::Round($_.EstimatedSize / 1024, 2)
                        } else { 0 }
                    }}
            
            foreach ($prog in $Programs) {
                if (-not $SeenNames.ContainsKey($prog.DisplayName)) {
                    $AllPrograms.Add($prog)
                    $SeenNames[$prog.DisplayName] = $true
                }
            }
        }
        catch { }
    }
    
    # === METODO 2: PASTAS DE PROGRAMAS ===
    $ProgramFolders = @(
        "${env:ProgramFiles}",
        "${env:ProgramFiles(x86)}",
        "$UserLocalAppData\Programs"
    )
    
    foreach ($Folder in $ProgramFolders) {
        if (-not (Test-Path $Folder)) { continue }
        
        try {
            $SubFolders = Get-ChildItem -Path $Folder -Directory -ErrorAction SilentlyContinue
            
            foreach ($Sub in $SubFolders) {
                $Name = $Sub.Name
                
                # Verificar pasta do sistema
                $IsSystemFolder = $false
                foreach ($SysFolder in $SystemFolders) {
                    if ($Name -eq $SysFolder -or $Name -like "*$SysFolder*") { 
                        $IsSystemFolder = $true; break 
                    }
                }
                if ($IsSystemFolder) { continue }
                
                # Verificar exclusao
                $ShouldExclude = $false
                foreach ($Pattern in $ExcludePatterns) {
                    if ($Name -like "*$Pattern*") { $ShouldExclude = $true; break }
                }
                if ($ShouldExclude) { continue }
                
                # Verificar duplicata
                $AlreadyAdded = $false
                foreach ($Key in $SeenNames.Keys) {
                    if ($Key -like "*$Name*" -or $Name -like "*$Key*") {
                        $AlreadyAdded = $true; break
                    }
                }
                if ($AlreadyAdded) { continue }
                
                # Calcular tamanho
                try {
                    $Size = (Get-ChildItem -Path $Sub.FullName -Recurse -File -Depth 3 -ErrorAction SilentlyContinue | 
                        Measure-Object -Property Length -Sum).Sum
                    $SizeMB = [math]::Round($Size / 1MB, 2)
                }
                catch { $SizeMB = 0 }
                
                if ($SizeMB -gt 50) {
                    $DisplayName = if ($FolderNameMap.ContainsKey($Name)) { $FolderNameMap[$Name] } else { $Name }
                    $AllPrograms.Add([PSCustomObject]@{
                        DisplayName = $DisplayName
                        DisplayVersion = ""
                        Publisher = ""
                        EstimatedSizeMB = $SizeMB
                    })
                    $SeenNames[$DisplayName] = $true
                }
            }
        }
        catch { }
    }
    
    # === METODO 3: ATALHOS DO MENU INICAR ===
    $StartMenuPaths = @(
        "$env:ProgramData\Microsoft\Windows\Start Menu\Programs",
        "$UserAppData\Microsoft\Windows\Start Menu\Programs"
    )
    
    foreach ($StartPath in $StartMenuPaths) {
        if (-not (Test-Path $StartPath)) { continue }
        
        try {
            $Shell = New-Object -ComObject WScript.Shell
            $Shortcuts = Get-ChildItem -Path $StartPath -Recurse -Filter "*.lnk" -ErrorAction SilentlyContinue
            
            foreach ($Shortcut in $Shortcuts) {
                $Name = [System.IO.Path]::GetFileNameWithoutExtension($Shortcut.Name)
                
                if ($Name -match "^(Uninstall|Readme|License|Help)") { continue }
                
                $ShouldExclude = $false
                foreach ($Pattern in $ExcludePatterns) {
                    if ($Name -like "*$Pattern*") { $ShouldExclude = $true; break }
                }
                if ($ShouldExclude) { continue }
                
                $AlreadyAdded = $false
                foreach ($Key in $SeenNames.Keys) {
                    if ($Key -like "*$Name*" -or $Name -like "*$Key*") {
                        $AlreadyAdded = $true; break
                    }
                }
                if ($AlreadyAdded) { continue }
                
                try {
                    $Target = $Shell.CreateShortcut($Shortcut.FullName)
                    if ($Target.TargetPath -and (Test-Path $Target.TargetPath)) {
                        $Item = Get-Item $Target.TargetPath -ErrorAction SilentlyContinue
                        if ($Item -and -not $Item.PSIsContainer -and $Item.Length -gt 10MB) {
                            $SizeMB = [math]::Round($Item.Length / 1MB, 2)
                            $AllPrograms.Add([PSCustomObject]@{
                                DisplayName = $Name
                                DisplayVersion = ""
                                Publisher = ""
                                EstimatedSizeMB = $SizeMB
                            })
                            $SeenNames[$Name] = $true
                        }
                    }
                }
                catch { }
            }
        }
        catch { }
    }
    
    # === METODO 4: CAMINHOS CONHECIDOS ===
    # (caminhos do usuario definidos no inicio da funcao)
    
    $KnownPaths = @{
        "$UserLocalAppData\Programs\Microsoft VS Code" = "Visual Studio Code"
        "$UserLocalAppData\Programs\cursor" = "Cursor"
        "$UserLocalAppData\Programs\Git" = "Git"
        "$UserLocalAppData\Programs\Python" = "Python"
        "$UserLocalAppData\Programs\nodejs" = "Node.js"
        "$UserLocalAppData\Programs\Ruby" = "Ruby"
        "$UserLocalAppData\Programs\Go" = "Go"
        "$UserLocalAppData\Programs\Rust" = "Rust"
        "$UserLocalAppData\Programs\PHP" = "PHP"
        "$UserLocalAppData\Android\Sdk" = "Android SDK"
        "$UserHome\.cargo" = "Rust Cargo"
        "$UserHome\.gradle" = "Gradle"
        "$UserHome\.m2" = "Maven"
        "$env:ProgramFiles\Docker" = "Docker"
        "$env:ProgramFiles\Oracle\VirtualBox" = "VirtualBox"
        "$env:ProgramFiles\VMware" = "VMware"
        "$UserLocalAppData\Programs\Sublime Text" = "Sublime Text"
        "$UserLocalAppData\Programs\Notepad++" = "Notepad++"
        "$UserAppData\Notepad++" = "Notepad++"
        "$UserLocalAppData\JetBrains" = "JetBrains"
        "$UserAppData\JetBrains" = "JetBrains"
        "$UserLocalAppData\Discord" = "Discord"
        "$UserLocalAppData\Programs\Slack" = "Slack"
        "$UserAppData\Spotify" = "Spotify"
        "$UserLocalAppData\Programs\Telegram Desktop" = "Telegram"
        "$UserLocalAppData\Programs\WhatsApp" = "WhatsApp"
        "$UserLocalAppData\Programs\Zoom" = "Zoom"
        "$UserLocalAppData\Postman" = "Postman"
        "$UserLocalAppData\DBeaver" = "DBeaver"
        "$UserLocalAppData\Figma" = "Figma"
        "$UserLocalAppData\Blender Foundation" = "Blender"
        "$UserAppData\ai.opencode.desktop" = "OpenCode"
        "$UserAppData\opencode-browser" = "OpenCode"
        "$UserLocalAppData\@opencode-aidesktop-updater" = "OpenCode"
    }
    
    foreach ($Path in $KnownPaths.Keys) {
        $AppName = $KnownPaths[$Path]
        if (-not $AppName -or -not (Test-Path $Path)) { continue }
        
        $AlreadyAdded = $false
        foreach ($Key in $SeenNames.Keys) {
            if ($Key -like "*$AppName*" -or $AppName -like "*$Key*") {
                $AlreadyAdded = $true; break
            }
        }
        if ($AlreadyAdded) { continue }
        
        $ShouldExclude = $false
        foreach ($Pattern in $ExcludePatterns) {
            if ($AppName -like "*$Pattern*") { $ShouldExclude = $true; break }
        }
        if ($ShouldExclude) { continue }
        
        try {
            $Size = (Get-ChildItem -Path $Path -Recurse -File -Depth 3 -ErrorAction SilentlyContinue | 
                Measure-Object -Property Length -Sum).Sum
            $SizeMB = [math]::Round($Size / 1MB, 2)
        }
        catch { $SizeMB = 0 }
        
        if ($SizeMB -gt 10) {
            $AllPrograms.Add([PSCustomObject]@{
                DisplayName = $AppName
                DisplayVersion = ""
                Publisher = ""
                EstimatedSizeMB = $SizeMB
            })
            $SeenNames[$AppName] = $true
        }
    }
    
    # === RESULTADO FINAL ===
    $UniquePrograms = [System.Collections.Generic.List[object]]::new()
    $AddedKeys = [System.Collections.Generic.List[string]]::new()
    
    foreach ($App in ($AllPrograms | Sort-Object -Property EstimatedSizeMB -Descending)) {
        $NormalizedName = ($App.DisplayName -replace '[^a-zA-Z0-9]', '').ToLower()
        
        $IsDuplicate = $false
        foreach ($Key in $AddedKeys) {
            $CleanKey = ($Key -replace '[^a-zA-Z0-9]', '').ToLower()
            if ($NormalizedName -like "*$CleanKey*" -or $CleanKey -like "*$NormalizedName*" -or 
                ($NormalizedName.Length -gt 5 -and $CleanKey.Length -gt 5 -and 
                 $NormalizedName.Substring(0, [Math]::Min(5, $NormalizedName.Length)) -eq $CleanKey.Substring(0, [Math]::Min(5, $CleanKey.Length)))) {
                $IsDuplicate = $true; break
            }
        }
        
        if (-not $IsDuplicate) {
            $UniquePrograms.Add($App)
            $AddedKeys.Add($App.DisplayName)
        }
    }
    
    return $UniquePrograms | Select-Object -First 20
}

function Format-DiskType {
    <#
    .SYNOPSIS
        Normaliza o rotulo do tipo do disco (SSD/HDD + barramento).
    .PARAMETER MediaType
        MediaType textual (SSD/HDD) ou numerico do MSFT_PhysicalDisk (3=HDD, 4=SSD).
    .PARAMETER BusType
        Barramento textual (NVMe/SATA) ou numerico do MSFT_PhysicalDisk (11=SATA, 17=NVMe).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        $MediaType,
        $BusType
    )

    $media = "$MediaType"
    switch ($media) {
        "0" { $media = "" }
        "3" { $media = "HDD" }
        "4" { $media = "SSD" }
        "5" { $media = "SCM" }
    }

    $bus = "$BusType"
    switch ($bus) {
        "7"  { $bus = "USB" }
        "8"  { $bus = "RAID" }
        "11" { $bus = "SATA" }
        "17" { $bus = "NVMe" }
    }
    if ($bus -eq "Unspecified") { $bus = "" }

    switch ($media) {
        "SSD"   { if ($bus) { return "SSD $bus" } else { return "SSD" } }
        "HDD"   { if ($bus) { return "HDD $bus" } else { return "HDD" } }
        ""      { if ($bus -eq "NVMe") { return "SSD NVMe" } elseif ($bus) { return "$bus" } else { return "Nao identificado" } }
        default { return "$media $bus".Trim() }
    }
}

function Get-SystemDiskInfo {
    <#
    .SYNOPSIS
        Identifica o disco fisico de sistema: tipo (SSD/HDD + barramento) e tamanho total.
    .DESCRIPTION
        Prioriza Get-PhysicalDisk e MSFT_PhysicalDisk, que retornam MediaType/BusType
        confiaveis. Usa Get-Disk apenas para localizar o disco de sistema. Nao usa
        Win32_DiskDrive.MediaType, que devolve "Fixed hard disk media" e nao distingue SSD de HDD.
    #>
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param()

    $Type = "Nao identificado"
    $TotalGB = 0

    $SystemNumber = $null
    try {
        $SysDisk = Get-Disk -ErrorAction Stop | Where-Object { $_.IsSystem } | Select-Object -First 1
        if (-not $SysDisk) { $SysDisk = Get-Disk -ErrorAction Stop | Select-Object -First 1 }
        if ($SysDisk) { $SystemNumber = $SysDisk.Number }
    }
    catch { }

    try {
        $PhysDisks = @(Get-PhysicalDisk -ErrorAction Stop)
        $Target = $null
        if ($null -ne $SystemNumber) { $Target = $PhysDisks | Where-Object { $_.DeviceId -eq [string]$SystemNumber } | Select-Object -First 1 }
        if (-not $Target) { $Target = $PhysDisks | Where-Object { $_.BusType -eq "NVMe" } | Select-Object -First 1 }
        if (-not $Target) { $Target = $PhysDisks | Select-Object -First 1 }
        if ($Target) {
            $TotalGB = [math]::Round($Target.Size / 1GB, 2)
            $Type = Format-DiskType -MediaType $Target.MediaType -BusType $Target.BusType
        }
    }
    catch { }

    if ($Type -eq "Nao identificado" -or $TotalGB -le 0) {
        try {
            $PhysDisks = @(Get-CimInstance -Namespace 'root\microsoft\windows\storage' -ClassName MSFT_PhysicalDisk -ErrorAction Stop)
            $Target = $null
            if ($null -ne $SystemNumber) { $Target = $PhysDisks | Where-Object { $_.DeviceId -eq [string]$SystemNumber } | Select-Object -First 1 }
            if (-not $Target) { $Target = $PhysDisks | Where-Object { $_.BusType -eq 17 } | Select-Object -First 1 }
            if (-not $Target) { $Target = $PhysDisks | Select-Object -First 1 }
            if ($Target) {
                if ($TotalGB -le 0) { $TotalGB = [math]::Round($Target.Size / 1GB, 2) }
                if ($Type -eq "Nao identificado") { $Type = Format-DiskType -MediaType $Target.MediaType -BusType $Target.BusType }
            }
        }
        catch { }
    }

    return [PSCustomObject]@{ Type = $Type; TotalGB = $TotalGB }
}

function ConvertTo-HtmlSafe {
    <#
    .SYNOPSIS
        Escapa caracteres HTML perigosos em textos de entrada.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$false)]
        [AllowEmptyString()]
        [string]$Text
    )
    
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    return ($Text -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;')
}

# ========================
# INTERFACE (console)
# ========================
$UiNome      = "$($EmpresaNome.ToUpper())  |  Servicos de TI"
$UiSubtitulo = "Verificacao de Conformidade do Equipamento"
$UiLargura   = 64

function Write-UiHeader {
    param([string]$Etapa = "")
    try { $Host.UI.RawUI.WindowTitle = "$EmpresaNome | Servicos de TI" } catch { }
    try { $Host.UI.RawUI.BackgroundColor = "Black"; $Host.UI.RawUI.ForegroundColor = "Gray" } catch { }
    Clear-Host
    $Linha = "=" * $UiLargura
    Write-Host ""
    Write-Host "  $Linha" -ForegroundColor DarkCyan
    Write-Host "    $UiNome" -ForegroundColor White
    Write-Host "    $UiSubtitulo" -ForegroundColor Gray
    Write-Host "  $Linha" -ForegroundColor DarkCyan
    if ($Etapa) { Write-Host "    $Etapa" -ForegroundColor DarkGray }
    Write-Host ""
}

function Write-UiSection {
    param([string]$Titulo)
    $Traco = "-" * [math]::Max($UiLargura - $Titulo.Length - 4, 4)
    Write-Host ""
    Write-Host "  $Titulo " -ForegroundColor Cyan -NoNewline
    Write-Host $Traco -ForegroundColor DarkGray
}

function Write-UiField {
    param([string]$Rotulo, [string]$Valor)
    $Pontos = "." * [math]::Max(24 - $Rotulo.Length, 2)
    Write-Host "    $Rotulo " -ForegroundColor Gray -NoNewline
    Write-Host "$Pontos " -ForegroundColor DarkGray -NoNewline
    Write-Host $Valor -ForegroundColor White
}

function Read-UiInput {
    param([string]$Rotulo)
    Write-Host "    > " -ForegroundColor Cyan -NoNewline
    Write-Host "$Rotulo`: " -ForegroundColor White -NoNewline
    return (Read-Host)
}

function Write-UiStatus {
    param([string]$Texto, [ValidateSet('OK','INFO','AVISO','ERRO')][string]$Tipo = 'INFO')
    $Cor = @{ OK = 'Green'; INFO = 'Cyan'; AVISO = 'Yellow'; ERRO = 'Red' }[$Tipo]
    Write-Host "    [" -ForegroundColor DarkGray -NoNewline
    Write-Host $Tipo.PadRight(5) -ForegroundColor $Cor -NoNewline
    Write-Host "] " -ForegroundColor DarkGray -NoNewline
    Write-Host $Texto -ForegroundColor Gray
}

# ========================
# INICIO DO SCRIPT
# ========================

$ScriptInicio = Get-Date
$TotalEtapas = 8

function Show-Progress {
    param(
        [int]$Etapa,
        [string]$Mensagem,
        [int]$Total = 8
    )
    $Largura = 30
    $Pct     = [math]::Round(($Etapa / $Total) * 100)
    $Cheio   = [math]::Floor(($Etapa / $Total) * $Largura)
    $Barra   = ("=" * $Cheio).PadRight($Largura, " ")
    $Texto   = $Mensagem.PadRight(34).Substring(0, 34)
    Write-Host "`r    [" -ForegroundColor DarkGray -NoNewline
    Write-Host $Barra -ForegroundColor Cyan -NoNewline
    Write-Host "] " -ForegroundColor DarkGray -NoNewline
    Write-Host ("{0,3}%  " -f $Pct) -ForegroundColor White -NoNewline
    Write-Host $Texto -ForegroundColor Gray -NoNewline
}

# Modo de execucao
$IsAdmin = Test-Administrator
$ModoExecucao = $Modo
if (-not $IsAdmin -and -not $UsuarioSID -and $Modo -eq 'Auto') {
    Write-UiHeader -Etapa "Modo de execucao"
    Write-Host "    [1] Conta administradora (UAC) - laudo completo" -ForegroundColor Gray
    Write-Host "    [2] Usuario atual, sem elevacao - testes e laudo parcial" -ForegroundColor Gray
    Write-Host "        (conta local ou conta Microsoft corporativa)" -ForegroundColor DarkGray
    Write-Host ""
    do {
        $Escolha = (Read-UiInput "Escolha 1 ou 2").Trim()
    } until ($Escolha -in '1','2')
    $ModoExecucao = if ($Escolha -eq '1') { 'Admin' } else { 'Usuario' }
}

if (-not $IsAdmin -and $ModoExecucao -eq 'Admin') {
    Write-UiHeader -Etapa "Autorizacao"
    Write-UiStatus "Esta verificacao requer autorizacao administrativa." INFO
    Write-UiStatus "Informe as credenciais administrativas na janela do Windows." INFO
    Write-Host ""

    try {
        # 1) Capturar o COLABORADOR antes do UAC (depois do UAC, HKCU/%USERPROFILE% passam a ser do admin)
        $ColabSID = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $ColabDownloads = $null
        try { $ColabDownloads = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path } catch { }
        if (-not $ColabDownloads) { $ColabDownloads = Join-Path $env:USERPROFILE 'Downloads' }
        $ColabEmail = $null
        try { $ColabEmail = (& whoami.exe /upn 2>$null | Select-Object -First 1) } catch { }
        if (Test-EmailCorporativo $ColabEmail) { $ColabEmail = "$ColabEmail".Trim().ToLower() } else { $ColabEmail = "" }

        # 2) A conta admin nao enxerga unidades de rede mapeadas pelo colaborador nem o OneDrive dele
        #    de forma confiavel: copiar o script para uma pasta local publica antes de elevar.
        $scriptPath = $MyInvocation.MyCommand.Definition
        $IsLocal = $false
        try {
            $Root = [System.IO.Path]::GetPathRoot($scriptPath)
            $IsLocal = ($Root -match '^[A-Za-z]:\\$') -and ((New-Object System.IO.DriveInfo($Root)).DriveType -eq 'Fixed') -and ($scriptPath -notlike "$env:USERPROFILE\*")
        } catch { }
        if (-not $IsLocal) {
            $LocalDir = Join-Path $env:PUBLIC $PastaTrabalho
            New-Item -ItemType Directory -Path $LocalDir -Force | Out-Null
            $LocalScript = Join-Path $LocalDir (Split-Path $scriptPath -Leaf)
            Copy-Item -Path $scriptPath -Destination $LocalScript -Force
            $scriptPath = $LocalScript
        }

        # 3) Reabrir elevado passando quem e o colaborador e onde salvar
        $ArgList = "-ExecutionPolicy Bypass -NoProfile -File `"$scriptPath`" -UsuarioSID `"$ColabSID`" -PastaDestino `"$ColabDownloads`""
        if ($ColabEmail) { $ArgList += " -EmailColaborador `"$ColabEmail`"" }
        Start-Process powershell.exe -ArgumentList $ArgList -Verb RunAs -ErrorAction Stop
        Write-UiStatus "Verificacao iniciada em janela administrativa." OK
        exit
    }
    catch {
        Write-Error "Falha ao solicitar elevacao de privilegios: $_"
        exit 1
    }
}

Write-UiHeader -Etapa ("Sessao iniciada em " + (Get-Date -Format "dd/MM/yyyy HH:mm"))
if (-not $IsAdmin) {
    Write-UiStatus "Sem elevacao: eventos de seguranca e alguns dados de hardware podem ficar indisponiveis." AVISO
}

# ========================
# CONFIGURACOES
# ========================

# Obter o COLABORADOR (dono da sessao), e nao a conta admin que elevou o script
$Colaborador = Get-InteractiveUser -Sid $UsuarioSID
$LoggedUser = $Colaborador.Name
$DomainName = $Colaborador.Domain
$UserProfilePath = $Colaborador.ProfilePath
$MachineName = $env:COMPUTERNAME
$AdminExecutor = [Security.Principal.WindowsIdentity]::GetCurrent().Name


# Pasta Downloads do colaborador: a informada pela instancia nao elevada tem prioridade
if ($PastaDestino -and (Test-Path -Path $PastaDestino)) {
    $OutputFolder = $PastaDestino
} else {
    $OutputFolder = Get-UserDownloadsFolder -Sid $Colaborador.Sid -ProfilePath $UserProfilePath
}

# Seguranca: nunca salvar no perfil do admin por engano
$AdminProfile = $env:USERPROFILE
if ($Colaborador.Sid -ne [Security.Principal.WindowsIdentity]::GetCurrent().User.Value -and
    $OutputFolder -like "$AdminProfile*") {
    Write-Verbose "Pasta de saida apontava para o perfil do admin. Corrigida para o perfil do colaborador."
    $OutputFolder = Join-Path $UserProfilePath 'Downloads'
}

$TempFolder = Join-Path $env:TEMP $PastaTrabalho

# Criar pastas necessarias
if (-not (Test-Path -Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}
if (-not (Test-Path -Path $TempFolder)) {
    New-Item -ItemType Directory -Path $TempFolder -Force | Out-Null
}

# Obter navegador
$EdgePath = Get-BrowserPath


# ========================
# COLETA DE DADOS DO COLABORADOR
# ========================

$NomeColaborador = $LoggedUser
$Holding = $MachineName
if (-not (Test-EmailCorporativo $EmailColaborador)) { $EmailColaborador = Get-UserEmail -Sid $Colaborador.Sid }

Write-UiSection "IDENTIFICACAO"
Write-UiField "Equipamento" $MachineName
Write-UiField "Usuario" $Colaborador.Account
if ($EmailColaborador) {
    Write-UiField "Conta Microsoft" $EmailColaborador
} else {
    Write-UiStatus "Conta corporativa nao identificada automaticamente." AVISO
    Write-UiStatus "Digite o e-mail corporativo do colaborador ou ENTER para pular." INFO
    while ($true) {
        $Entrada = (Read-UiInput "Conta Microsoft (@$DominioCorporativo)").Trim().ToLower()
        if (-not $Entrada) { $EmailColaborador = ""; break }
        if (Test-EmailCorporativo $Entrada) { $EmailColaborador = $Entrada; break }
        Write-UiStatus "E-mail fora do dominio @$DominioCorporativo. Tente novamente ou ENTER para pular." ERRO
    }
}
Write-UiField "Operador" $AdminExecutor
$ModoAtual = if ($IsAdmin) { 'Administrador (elevado)' } else { 'Usuario sem elevacao' }
Write-UiField "Modo" $ModoAtual

Write-UiSection "DADOS DO ATENDIMENTO"
$NomeTecnico      = Read-UiInput "Responsavel pelo atendimento"
$TicketGLPI       = Read-UiInput "Numero do chamado"
$Patrimonio       = Read-UiInput "Patrimonio"
$ProblemaRelatado = Read-UiInput "Observacoes"

Write-UiSection "PROCESSAMENTO"

# ========================
# COLETA DE DADOS DO SISTEMA
# ========================

# --- CPU ---
Show-Progress -Etapa 1 -Mensagem "Processador"
try {
    $CPU = Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop | Select-Object -First 1
    $CPUName = $CPU.Name
    $CPUCores = $CPU.NumberOfCores
    $CPUThreads = $CPU.NumberOfLogicalProcessors
    $CPUGHz = [math]::Round($CPU.MaxClockSpeed / 1000, 2)
    $CPULoad = $CPU.LoadPercentage
    $CPUGeneration = if ($CPUName -match "12th") { "12a Geracao" } 
                    elseif ($CPUName -match "13th") { "13a Geracao" } 
                    elseif ($CPUName -match "14th") { "14a Geracao" } 
                    else { "Verificar" }
}
catch {
    Write-Warning "Erro ao coletar dados da CPU: $_"
    $CPUName = "Nao identificado"
    $CPUCores = 0
    $CPUThreads = 0
    $CPUGHz = 0
    $CPULoad = 0
    $CPUGeneration = "Nao identificado"
}

# --- RAM ---
Show-Progress -Etapa 2 -Mensagem "Memoria"
try {
    $RAMModules = Get-CimInstance -ClassName Win32_PhysicalMemory -ErrorAction Stop
    $RAMTotalGB = [math]::Round(($RAMModules | Measure-Object -Property Capacity -Sum).Sum / 1GB, 2)
    $RAMSpeed = ($RAMModules | Select-Object -First 1).Speed
    $SMBIOSMemoryType = ($RAMModules | Select-Object -First 1).SMBIOSMemoryType
    switch ($SMBIOSMemoryType) {
        20 { $RAMType = "DDR" }
        21 { $RAMType = "DDR2" }
        22 { $RAMType = "DDR2 FB" }
        24 { $RAMType = "DDR3" }
        25 { $RAMType = "FBD2" }
        26 { $RAMType = "DDR4" }
        27 { $RAMType = "LPDDR" }
        28 { $RAMType = "LPDDR2" }
        29 { $RAMType = "LPDDR3" }
        30 { $RAMType = "LPDDR4" }
        34 { $RAMType = "DDR5" }
        35 { $RAMType = "LPDDR5" }
        default {
            if ($RAMSpeed -ge 4800) { $RAMType = "DDR5" }
            elseif ($RAMSpeed -ge 2133) { $RAMType = "DDR4" }
            elseif ($RAMSpeed -ge 800) { $RAMType = "DDR3" }
            else { $RAMType = "Nao identificado" }
        }
    }
    $RAMSlots = @($RAMModules).Count
    $OS = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
    $RAMUsedGB = [math]::Round($OS.TotalVisibleMemorySize / 1MB - $OS.FreePhysicalMemory / 1MB, 2)
    $RAMFreeGB = [math]::Round($OS.FreePhysicalMemory / 1MB, 2)
    $RAMPercentUsed = [math]::Round(($RAMUsedGB / $RAMTotalGB) * 100, 1)
}
catch {
    Write-Warning "Erro ao coletar dados da RAM: $_"
    $RAMTotalGB = 0
    $RAMSpeed = 0
    $RAMType = "Nao identificado"
    $RAMSlots = 0
    $RAMUsedGB = 0
    $RAMFreeGB = 0
    $RAMPercentUsed = 0
}

# --- DISCO ---
Show-Progress -Etapa 3 -Mensagem "Armazenamento"
try {
    $Disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:'" -ErrorAction Stop
    $DiskSizeGB = [math]::Round($Disk.Size / 1GB, 2)
    $DiskFreeGB = [math]::Round($Disk.FreeSpace / 1GB, 2)
    $DiskUsedGB = [math]::Round(($Disk.Size - $Disk.FreeSpace) / 1GB, 2)
    $DiskPercentUsed = [math]::Round((($Disk.Size - $Disk.FreeSpace) / $Disk.Size) * 100, 1)
    $SystemDisk = Get-SystemDiskInfo
    $DiskType = $SystemDisk.Type
    $DiskTotalGB = if ($SystemDisk.TotalGB -gt 0) { $SystemDisk.TotalGB } else { $DiskSizeGB }
}
catch {
    Write-Warning "Erro ao coletar dados do disco: $_"
    $DiskSizeGB = 0
    $DiskFreeGB = 0
    $DiskUsedGB = 0
    $DiskPercentUsed = 0
    $DiskTotalGB = 0
    $DiskType = "Nao identificado"
}

# --- MONITORES ---
try {
    $Monitors = Get-CimInstance -Namespace "root\wmi" -ClassName WmiMonitorBasicDisplayParams -ErrorAction Stop
    $MonitorCount = ($Monitors | Measure-Object).Count
    if ($MonitorCount -eq 0) {
        $MonitorCount = 1
    }
}
catch {
    try {
        $VideoControllers = Get-CimInstance -ClassName Win32_VideoController -ErrorAction Stop
        $MonitorCount = ($VideoControllers | Measure-Object).Count
        if ($MonitorCount -eq 0) {
            $MonitorCount = 1
        }
    }
    catch {
        $MonitorCount = 1
    }
}

# --- PROGRAMAS ---
Show-Progress -Etapa 4 -Mensagem "Software instalado"

# --- EVENT VIEWER ---
Show-Progress -Etapa 5 -Mensagem "Registros do sistema"
$StartTime = (Get-Date).AddHours(-24)
$EventCritical = Get-WinEvent -FilterHashtable @{LogName='System'; Level=1; StartTime=$StartTime} -MaxEvents 12 -ErrorAction SilentlyContinue

# --- PROCESSOS TOP CPU ---
Show-Progress -Etapa 6 -Mensagem "Processos em execucao"
$ProcSample1 = @{}
foreach ($p in Get-Process -ErrorAction SilentlyContinue) { $ProcSample1[$p.Id] = $p.CPU }
Start-Sleep -Seconds 2
$TopProcesses = Get-Process -ErrorAction SilentlyContinue | ForEach-Object {
    $PrevCpu = if ($ProcSample1.ContainsKey($_.Id) -and $ProcSample1[$_.Id]) { $ProcSample1[$_.Id] } else { 0 }
    $DeltaPct = [math]::Round((($_.CPU - $PrevCpu) / 2 / [Environment]::ProcessorCount) * 100, 1)
    [PSCustomObject]@{
        Name = $_.Name
        'CPU(%)' = $DeltaPct
        'RAM(MB)' = [math]::Round($_.WorkingSet64 / 1MB, 2)
    }
} | Sort-Object -Property 'CPU(%)' -Descending | Select-Object -First 5

# --- TOP 20 APLICACOES PESADAS ---
Show-Progress -Etapa 7 -Mensagem "Aplicacoes"
$AllPrograms = Get-HeavyApplications -LoggedUserProfile $UserProfilePath -LoggedUserSID $Colaborador.Sid


# --- CLASSIFICACAO TIER ---
Show-Progress -Etapa 8 -Mensagem "Consolidando informacoes"
$TierResultado = Get-TierClassification -Threads $CPUThreads -RamGB $RAMTotalGB -SsdGB $DiskSizeGB
$TierClassificacao = $TierResultado.Tier
$TierAvisos = $TierResultado.Avisos
$TierDescricao = Get-TierDescricao -Tier $TierClassificacao


# --- DATA ATUAL ---
$DataAtual = Get-Date -Format "dd/MM/yyyy HH:mm:ss"
$HoraAtual = Get-Date -Format "HH:mm:ss"
$TimestampCompleto = Get-Date -Format "dd/MM/yyyy HH:mm:ss"

$ScriptFim = Get-Date
$TempoTotal = ($ScriptFim - $ScriptInicio).TotalSeconds

Write-Host ""
Write-Host ""
Write-UiStatus ("Coleta concluida em {0} segundos." -f [math]::Round($TempoTotal, 1)) OK

# ========================
# GERACAO DO HTML
# ========================
Write-UiStatus "Gerando documento..." INFO

$HtmlContent = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <title>Laudo Tecnico - $NomeColaborador</title>
    <style>
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: 'Segoe UI', Arial, sans-serif; line-height: 1.5; color: #333; padding: 30px; }
        .header { background-color: #1a365d; color: white; padding: 20px; text-align: center; margin-bottom: 25px; border-radius: 5px; }
        .header h1 { font-size: 22px; margin: 0; }
        table.info { width: 100%; border-collapse: collapse; margin-bottom: 20px; background-color: #f8f9fa; }
        table.info td { padding: 8px 12px; border: 1px solid #dee2e6; }
        table.info td:first-child { font-weight: bold; width: 200px; background-color: #e9ecef; }
        h2 { color: #1a365d; border-bottom: 2px solid #1a365d; padding-bottom: 5px; margin: 25px 0 15px 0; font-size: 16px; }
        .problem-box { background-color: #fff3cd; border-left: 4px solid #ffc107; padding: 12px; margin: 15px 0; min-height: 60px; }
        .problem-box p { margin: 0; line-height: 1.6; }
        table.config { width: 100%; border-collapse: collapse; margin: 15px 0; }
        table.config th, table.config td { border: 1px solid #dee2e6; padding: 8px 10px; text-align: left; }
        table.config th { background-color: #1a365d; color: white; font-size: 13px; }
        table.config tr:nth-child(even) { background-color: #f8f9fa; }
        .critical { color: #dc3545; font-weight: bold; }
        .ok { color: #28a745; font-weight: bold; }
        .highlight { color: #856404; font-weight: bold; }
        .programs-box { background-color: #d1ecf1; border-left: 4px solid #17a2b8; padding: 12px; margin: 15px 0; }
        .evidence-section { background-color: #f8f9fa; padding: 12px; margin: 15px 0; border: 1px solid #dee2e6; border-radius: 5px; }
        .performance-box { background-color: #e2e3e5; border-left: 4px solid #6c757d; padding: 12px; margin: 15px 0; }
        .state-box { background-color: #fff3cd; border-left: 4px solid #ffc107; padding: 12px; margin: 15px 0; }
        .conclusion-box { background-color: #d4edda; border-left: 4px solid #28a745; padding: 12px; margin: 15px 0; }
        .recommendation-box { background-color: #cce5ff; border-left: 4px solid #004085; padding: 12px; margin: 15px 0; }
        .signature-box { margin-top: 30px; padding-top: 15px; border-top: 2px solid #dee2e6; }
        ul { margin-left: 20px; }
        li { margin-bottom: 3px; }
        .top-processes { margin: 10px 0; }
        .top-processes table { width: 100%; border-collapse: collapse; }
        .top-processes th, .top-processes td { border: 1px solid #dee2e6; padding: 5px 8px; text-align: left; font-size: 12px; }
        .top-processes th { background-color: #495057; color: white; }
        .tier-box { background-color: #e2e3e5; border-left: 4px solid #6c757d; padding: 12px; margin: 15px 0; }
        .tier-avancado { color: #28a745; font-weight: bold; font-size: 18px; }
        .tier-intermediario { color: #17a2b8; font-weight: bold; font-size: 18px; }
        .tier-basico { color: #ffc107; font-weight: bold; font-size: 18px; }
        .tier-nao-classificado { color: #dc3545; font-weight: bold; font-size: 18px; }
        .diagnostic-box { background-color: #f8f9fa; border-left: 4px solid #6c757d; padding: 12px; margin: 15px 0; }
        .diagnostic-box table { width: 100%; border-collapse: collapse; }
        .diagnostic-box th { background-color: #495057; color: white; padding: 8px; border: 1px solid #dee2e6; }
        .diagnostic-box td { padding: 8px; border: 1px solid #dee2e6; }
        .status-critico { color: #dc3545; font-weight: bold; }
        .status-atencao { color: #ffc107; font-weight: bold; }
        .status-ok { color: #28a745; font-weight: bold; }
        .watermark { position: fixed; bottom: 6px; right: 10px; font-size: 9px; color: #1a365d; opacity: 0.35; font-style: italic; letter-spacing: 0.3px; z-index: 9999; }
    </style>
</head>
<body>
<div class="watermark">Criado por: Marcos Lopes</div>

<div class="header">
    <h1>LAUDO TECNICO - ANALISE DE MAQUINA</h1>
</div>

<table class="info">
    <tr>
        <td>Maquina:</td>
        <td>$(ConvertTo-HtmlSafe $MachineName)</td>
        <td>Usuario Logado:</td>
        <td>$(ConvertTo-HtmlSafe "$DomainName\$LoggedUser")</td>
    </tr>
    <tr>
        <td>N Patrimonio:</td>
        <td>$(ConvertTo-HtmlSafe $Patrimonio)</td>
        <td>Holding:</td>
        <td>$(ConvertTo-HtmlSafe $Holding)</td>
    </tr>
    <tr>
        <td>N do Chamado (Suporte):</td>
        <td>$(ConvertTo-HtmlSafe $TicketGLPI)</td>
        <td>Data/Hora:</td>
        <td>$TimestampCompleto</td>
    </tr>
    <tr>
        <td>E-mail do Colaborador:</td>
        <td colspan="3">$(if ($EmailColaborador) { ConvertTo-HtmlSafe $EmailColaborador } else { 'Nao informado' })</td>
    </tr>
    <tr>
        <td>Responsavel Tecnico:</td>
        <td colspan="3">$(ConvertTo-HtmlSafe $EmailResponsavelTecnico)</td>
    </tr>
    <tr>
        <td>Executado por (admin):</td>
        <td colspan="3">$(ConvertTo-HtmlSafe $AdminExecutor)</td>
    </tr>
</table>

<div class="problem-box">
    <h2>1. Resumo do Problema</h2>
    <p>$(ConvertTo-HtmlSafe $ProblemaRelatado)</p>
</div>

<div class="tier-box">
    <h2>2. Classificacao do Hardware</h2>
    <p><strong>Tier Atribuido:</strong> <span class="tier-$($TierClassificacao.ToLower() -replace ' ','-')">$TierClassificacao</span></p>
    $(if ($TierAvisos.Count -gt 0) {
        "<p><strong>Observacoes:</strong></p><ul>"
        foreach ($aviso in $TierAvisos) { "<li>$(ConvertTo-HtmlSafe $aviso)</li>" }
        "</ul>"
    })
    <p><strong>Data/Hora:</strong> $TimestampCompleto</p>
</div>

<h2>3. Especificacoes do Hardware</h2>
<table class="config">
    <tr>
        <td><strong>Processador</strong></td>
        <td>$CPUName ($CPUGeneration) - $CPUCores nucleos, $CPUThreads threads, ate $CPUGHz GHz</td>
    </tr>
    <tr>
        <td><strong>Memoria RAM</strong></td>
        <td>$("{0:0.##}" -f [double]$RAMTotalGB) GB $RAMType $RAMSpeed MHz - $RAMSlots modulo(s)</td>
    </tr>
    <tr>
        <td><strong>Uso de Memoria</strong></td>
        <td>$RAMUsedGB GB em uso ($RAMPercentUsed%) - $RAMFreeGB GB livre</td>
    </tr>
    <tr>
        <td><strong>Armazenamento</strong></td>
        <td>$DiskTotalGB GB $DiskType</td>
    </tr>
    <tr>
        <td><strong>Sistema Operacional</strong></td>
        <td>$(ConvertTo-HtmlSafe $OS.Caption)</td>
    </tr>
    <tr>
        <td><strong>Monitores Conectados</strong></td>
        <td>$MonitorCount monitor(es)</td>
    </tr>
</table>

<h2>4. Top 20 Aplicacoes Pesadas Instaladas (Terceiros)</h2>
<div class="programs-box">
    <p><em>Apenas aplicativos de terceiros instalados, excluindo ferramentas nativas do Windows</em></p>
    <table class="config">
        <tr>
            <th>Aplicacao</th>
            <th>Versao</th>
            <th>Fabricante</th>
            <th>Tamanho (MB)</th>
        </tr>
"@

foreach ($App in $AllPrograms) {
    $AppSize = if ($App.EstimatedSizeMB -gt 0) { $App.EstimatedSizeMB } else { "-" }
    $HtmlContent += "        <tr><td>$(ConvertTo-HtmlSafe $App.DisplayName)</td><td>$(ConvertTo-HtmlSafe $App.DisplayVersion)</td><td>$(ConvertTo-HtmlSafe $App.Publisher)</td><td>$AppSize</td></tr>`n"
}

$HtmlContent += @"
    </table>
</div>

<h2>5. Top Processos por Consumo</h2>
<div class="top-processes">
    <table>
        <tr>
            <th>Processo</th>
            <th>CPU (%)</th>
            <th>RAM (MB)</th>
        </tr>
"@

foreach ($Proc in $TopProcesses) {
    $HtmlContent += "        <tr><td>$(ConvertTo-HtmlSafe $Proc.Name)</td><td>$($Proc.'CPU(%)')</td><td>$($Proc.'RAM(MB)')</td></tr>`n"
}

$HtmlContent += @"
    </table>
</div>

<h2>6. Evidencias Coletadas</h2>

<div class="evidence-section">
    <h3>6.1 Uso de CPU</h3>
    <p><strong>Uso atual:</strong> $CPULoad%</p>
</div>

<div class="evidence-section">
    <h3>6.2 Uso de Memoria RAM</h3>
    <p><strong>Uso atual:</strong> $("{0:0.##}" -f [double]$RAMUsedGB) GB de $("{0:0.##}" -f [double]$RAMTotalGB) GB ($RAMPercentUsed%)</p>
</div>

<div class="evidence-section">
    <h3>6.3 Uso de Disco</h3>
    <p><strong>Espaco:</strong> $DiskUsedGB GB usado de $DiskSizeGB GB ($DiskPercentUsed%)</p>
</div>

<div class="evidence-section">
    <h3>6.4 Visualizador de Eventos - Eventos Criticos (ultimas 24h)</h3>
    <p><strong>Eventos criticos encontrados:</strong> $(($EventCritical | Measure-Object).Count)</p>
"@

if ($EventCritical) {
    $HtmlContent += "    <h4>Eventos Criticos do Sistema:</h4>`n"
    $HtmlContent += "    <table class='config'>`n"
    $HtmlContent += "        <tr><th>Horario</th><th>Evento</th><th>Fonte</th><th>Descricao</th></tr>`n"
    foreach ($Err in $EventCritical | Select-Object -First 10) {
        $EventId = $Err.Id
        $Provider = $Err.ProviderName
        $Message = $Err.Message -replace "`n", " " -replace "`r", ""
        $TimeCreated = $Err.TimeCreated.ToString('dd/MM/yyyy HH:mm:ss')
        $HtmlContent += "        <tr><td>$TimeCreated</td><td>$EventId</td><td>$(ConvertTo-HtmlSafe $Provider)</td><td>$(ConvertTo-HtmlSafe $Message)</td></tr>`n"
    }
    $HtmlContent += "    </table>`n"
}

$HtmlContent += @"
</div>

<div class="evidence-section">
    <h3>6.5 Armazenamento - Espaco Utilizado vs Disponivel</h3>
    <p><strong>Disco C:</strong> $DiskUsedGB GB usado / $DiskSizeGB GB total / $DiskFreeGB GB livre ($DiskPercentUsed% usado)</p>
</div>

<h2>7. Analise de Gargalos de Desempenho</h2>
<div class="performance-box">
    <h3>7.1 CPU - Processador</h3>
    <p><strong>Situacao:</strong> $(if ($CPULoad -gt 80) { '<span class="critical">GARGALO IDENTIFICADO</span>' } elseif ($CPULoad -gt 50) { '<span class="highlight">USO ELEVADO</span>' } else { '<span class="ok">ADEQUADO</span>' })</p>
    <p>Uso atual: $CPULoad% | $CPUCores nucleos | $CPUThreads threads</p>
    $(if ($CPULoad -gt 80) {
        '<p class="critical">Fator de Limitacao: O processador esta com uso elevado, podendo causar lentidao em aplicativos, travamentos e dificuldade em processar tarefas simultaneas.</p>'
    })
    
    <h3>7.2 RAM - Memoria</h3>
    <p><strong>Situacao:</strong> $(if ($RAMPercentUsed -gt 80) { '<span class="critical">GARGALO IDENTIFICADO</span>' } elseif ($RAMPercentUsed -gt 70) { '<span class="highlight">USO ELEVADO</span>' } else { '<span class="ok">ADEQUADO</span>' })</p>
    <p>Uso atual: $("{0:0.##}" -f [double]$RAMUsedGB) GB de $("{0:0.##}" -f [double]$RAMTotalGB) GB ($RAMPercentUsed%)</p>
    $(if ($RAMPercentUsed -gt 80) {
        '<p class="critical">Fator de Limitacao: A memoria RAM esta com uso elevado, podendo causar lentidao ao alternar entre aplicativos, travamentos e erros de falta de memoria.</p>'
    })
    
    <h3>7.3 SSD - Armazenamento</h3>
    <p><strong>Situacao:</strong> $(if ($DiskPercentUsed -gt 90) { '<span class="critical">GARGALO IDENTIFICADO</span>' } elseif ($DiskPercentUsed -gt 80) { '<span class="highlight">USO ELEVADO</span>' } else { '<span class="ok">ADEQUADO</span>' })</p>
    <p>Espaco: $DiskFreeGB GB livre de $DiskSizeGB GB</p>
    $(if ($DiskPercentUsed -gt 80) {
        '<p class="highlight">Fator de Limitacao: O disco esta com pouco espaco livre, podendo afetar performance e impedir instalacao de atualizacoes.</p>'
    })
</div>

<h2>8. Estado Atual da Maquina</h2>
<div class="state-box">
    <p><strong>Veredicto:</strong> <span class="$($TierDescricao.Classe)">$($TierDescricao.Veredicto)</span></p>
    <p><strong>O equipamento e capaz de:</strong></p>
    <ul>
        $(foreach ($cap in $TierDescricao.Capacidades) { "<li>$(ConvertTo-HtmlSafe $cap)</li>" })
    </ul>
    <p>Carga observada no momento da coleta: CPU $CPULoad%, RAM $RAMPercentUsed%, Disco $DiskPercentUsed%.</p>
    $(if ($CPULoad -gt 80 -or $RAMPercentUsed -gt 80) {
        '<p class="highlight">Atencao: no momento da coleta a maquina apresentava carga elevada (CPU ou RAM acima de 80%). Pode indicar gargalo pontual - recomenda-se reavaliar sob condicoes normais de uso.</p>'
    })
</div>

<div class="signature-box">
    <h2>9. Aprovacao</h2>
    <table class="info">
        <tr>
            <td>Elaborado por:</td>
            <td>$(ConvertTo-HtmlSafe $NomeTecnico)</td>
        </tr>
        <tr>
            <td>Data de elaboracao:</td>
            <td>$DataAtual</td>
        </tr>
    </table>
</div>

</body>
</html>
"@

# Salvar HTML temporariamente para conversao
$HtmlFileName = "temp_laudo_$([System.IO.Path]::GetRandomFileName()).html"
$HtmlPath = Join-Path -Path $TempFolder -ChildPath $HtmlFileName
$Utf8Bom = New-Object System.Text.UTF8Encoding $true
[System.IO.File]::WriteAllText($HtmlPath, $HtmlContent, $Utf8Bom)


# ========================
# CONVERSAO PARA PDF
# ========================

$PdfFileName = "Laudo_$($MachineName)_$($LoggedUser)_$(Get-Date -Format 'yyyyMMdd_HHmmss').pdf"
$PdfPath = Join-Path -Path $OutputFolder -ChildPath $PdfFileName

$PdfGenerated = $false

# Tentar com navegador
if ($EdgePath) {
    
    $EdgeArgs = @(
        "--headless=new"
        "--disable-gpu"
        "--no-sandbox"
        "--disable-software-rasterizer"
        "--run-all-compositor-stages-before-draw"
        "--print-to-pdf=`"$PdfPath`""
        "--print-to-pdf-no-header"
        "--no-pdf-header-footer"
        "--virtual-time-budget=10000"
        "--no-first-run"
        "--no-default-browser-check"
        "`"$HtmlPath`""
    )
    
    try {
        $Process = Start-Process -FilePath $EdgePath -ArgumentList $EdgeArgs -Wait -PassThru -NoNewWindow -ErrorAction Stop
        Start-Sleep -Seconds 3
        
        if ((Test-Path -Path $PdfPath) -and ((Get-Item -Path $PdfPath).Length -gt 0)) {
            $PdfGenerated = $true
            Write-UiStatus "Documento gerado." OK

            # O arquivo e criado pela conta admin: garantir acesso total ao colaborador
            try {
                & icacls.exe "$PdfPath" /grant "*$($Colaborador.Sid):F" /Q | Out-Null
            }
            catch { Write-Warning "Nao foi possivel ajustar permissao do PDF: $_" }
        }
    }
    catch {
        Write-Warning "Erro ao gerar PDF: $($_.Exception.Message)"
    }
}

# Se nao gerou, usar metodo alternativo
if (-not $PdfGenerated) {
    Write-UiStatus "Conversao automatica indisponivel. Abrindo documento para salvamento manual." AVISO
    
    try {
        Start-Process $HtmlPath
        Write-UiStatus "Pressione Ctrl+P, escolha 'Salvar como PDF' e salve em Downloads." INFO
    }
    catch {
        Write-Error "Erro ao abrir HTML: $($_.Exception.Message)"
    }
}

# ========================
# LIMPEZA
# ========================

# Remover HTML temporario
if (Test-Path -Path $HtmlPath) {
    Remove-Item -Path $HtmlPath -Force -ErrorAction SilentlyContinue
}

# Limpar qualquer HTML temporario anterior
Get-ChildItem -Path $TempFolder -Filter "temp_laudo_*.html" -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue


# ========================
# RESUMO FINAL
# ========================
Write-UiSection "CONCLUIDO"
if ($PdfGenerated) {
    Write-UiStatus "Verificacao finalizada com sucesso." OK
    Write-UiField "Documento salvo em" "Downloads"
} else {
    Write-UiStatus "Verificacao finalizada. Documento pendente de salvamento." AVISO
}
Write-Host ""
Write-Host ("  " + ("=" * $UiLargura)) -ForegroundColor DarkCyan

# Remover copia local temporaria do script (criada antes do UAC)
$PublicCopy = Join-Path $env:PUBLIC $PastaTrabalho
if ($MyInvocation.MyCommand.Path -like "$PublicCopy\*") {
    Remove-Item -Path $PublicCopy -Recurse -Force -ErrorAction SilentlyContinue
}

# Pausa para o tecnico ler o resultado antes de a janela fechar
Write-Host ""
Write-Host "    Pressione ENTER para encerrar." -ForegroundColor DarkGray -NoNewline
[void](Read-Host)
