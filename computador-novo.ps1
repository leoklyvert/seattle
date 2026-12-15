# ============================================================
# SEATTLE - LR TECNOLOGIA
# Modulo: computador-novo.ps1 (Execucao 100% sem interacao)
# Versao: 1.1.0 | Atualizado: 2026-12-15
# Criado e desenvolvido por Leonardo M. Batista
# ============================================================

$ErrorActionPreference = "Continue"
$ConfirmPreference     = "None"
$ProgressPreference    = "SilentlyContinue"
$VersaoScript          = "1.1.0"

# ------------------------------------------------------------
# CONFIGURACAO DE ORIGENS
# ------------------------------------------------------------

$GitHubBase = "https://raw.githubusercontent.com/leoklyvert/seattle/main"

$ModulosAlvo = @(
    @{ Nome = "Manutencao";     Url = "$GitHubBase/manuten%C3%A7%C3%A3o.ps1" }
    @{ Nome = "Personalizacao"; Url = "$GitHubBase/personalizacao.ps1" }
    @{ Nome = "Programas";      Url = "$GitHubBase/programas.ps1" }
    @{ Nome = "Office";         Url = "$GitHubBase/office.ps1" }
)

# Nomes de funcoes de interface/menu/pausa que devem ser ignoradas
# caso existam dentro dos scripts baixados
$FuncoesIgnoradas = @(
    "Menu",
    "Menu-Principal",
    "Mostrar-Menu",
    "Exibir-Menu",
    "Pausar",
    "Pause",
    "Aguardar-Tecla",
    "Limpar-Tela",
    "Mostrar-Cabecalho"
)

# ------------------------------------------------------------
# FUNCOES AUXILIARES
# ------------------------------------------------------------

function Escrever-Log {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Mensagem,

        [ValidateSet("Info", "Sucesso", "Aviso", "Erro")]
        [string]$Nivel = "Info"
    )

    $Cor = switch ($Nivel) {
        "Info"    { "Cyan" }
        "Sucesso" { "Green" }
        "Aviso"   { "Yellow" }
        "Erro"    { "Red" }
    }

    $Timestamp = Get-Date -Format "HH:mm:ss"
    Write-Host "[$Timestamp] [v$VersaoScript] $Mensagem" -ForegroundColor $Cor
}

function Obter-CodigoRemoto {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Url,

        [Parameter(Mandatory = $true)]
        [string]$Nome
    )

    try {
        Escrever-Log "Baixando $Nome..." -Nivel "Info"

        $Resposta = Invoke-RestMethod `
            -Uri $Url `
            -Method Get `
            -UseBasicParsing `
            -TimeoutSec 120

        if ($Resposta -isnot [string]) {
            $Resposta = [string]$Resposta
        }

        if ([string]::IsNullOrWhiteSpace($Resposta)) {
            throw "Conteudo vazio retornado de $Url"
        }

        return $Resposta.TrimStart([char]0xFEFF)
    }
    catch {
        Escrever-Log "Falha ao baixar '$Nome': $($_.Exception.Message)" -Nivel "Erro"
        return $null
    }
}

function Obter-FuncoesDoCodigo {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Codigo
    )

    $Tokens = $null
    $Erros  = $null

    $Ast = [System.Management.Automation.Language.Parser]::ParseInput(
        $Codigo,
        [ref]$Tokens,
        [ref]$Erros
    )

    if (-not $Ast) {
        return @()
    }

    $Definicoes = $Ast.FindAll(
        { param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] },
        $true
    )

    $Resultado = foreach ($FnAst in $Definicoes) {
        [PSCustomObject]@{
            Nome   = $FnAst.Name
            Codigo = $FnAst.Extent.Text
        }
    }

    return @($Resultado)
}

function Invocar-FuncaoSemInteracao {
    param(
        [Parameter(Mandatory = $true)]
        [string]$NomeFuncao
    )

    $Cmd = Get-Command -Name $NomeFuncao -CommandType Function -ErrorAction SilentlyContinue
    if (-not $Cmd) {
        return
    }

    $Parametros = $Cmd.Parameters

    # Monta argumentos opcionais comuns de modo silencioso se a funcao declarar
    $ArgsDinamicos = @{}
    foreach ($Chave in @("Silencioso", "Silent", "SemInteracao", "Unattended", "Quiet", "Force", "Confirm")) {
        if ($Parametros.ContainsKey($Chave)) {
            if ($Chave -eq "Confirm") {
                $ArgsDinamicos[$Chave] = $false
            }
            elseif ($Parametros[$Chave].ParameterType -eq [switch]) {
                $ArgsDinamicos[$Chave] = $true
            }
        }
    }

    # Evita que parametros obrigatorios sem padrao travem pedindo entrada
    foreach ($Param in $Parametros.Values) {
        $Obrigatorio = $Param.Attributes | Where-Object {
            $_ -is [System.Management.Automation.ParameterAttribute] -and $_.Mandatory
        }
        if ($Obrigatorio -and (-not $ArgsDinamicos.ContainsKey($Param.Name))) {
            Escrever-Log "Pulando '$NomeFuncao': exige parametro obrigatorio '$($Param.Name)'." -Nivel "Aviso"
            return
        }
    }

    Escrever-Log "Executando funcao: $NomeFuncao" -Nivel "Info"

    try {
        if ($ArgsDinamicos.Count -gt 0) {
            & $NomeFuncao @ArgsDinamicos
        }
        else {
            & $NomeFuncao
        }

        Escrever-Log "Concluida: $NomeFuncao" -Nivel "Sucesso"
    }
    catch {
        Escrever-Log "Erro em '$NomeFuncao': $($_.Exception.Message)" -Nivel "Erro"
    }
}

function Configurar-WindowsUpdate {
    Write-Host ""
    Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray
    Escrever-Log "Configurando opcoes do Windows Update..." -Nivel "Info"
    Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray

    # 1. "Obtenha as atualizações mais recentes assim que elas estiverem disponíveis"
    try {
        $UxSettingsPath = "HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings"
        if (-not (Test-Path -LiteralPath $UxSettingsPath)) {
            New-Item -Path $UxSettingsPath -Force | Out-Null
        }
        Set-ItemProperty -Path $UxSettingsPath -Name "IsContinuousInnovationOptedIn" -Type DWord -Value 1 -ErrorAction Stop
        Escrever-Log "Atualizacoes mais recentes assim que disponiveis: ATIVADO." -Nivel "Sucesso"
    }
    catch {
        Escrever-Log "Falha ao ativar atualizacoes recentes: $($_.Exception.Message)" -Nivel "Erro"
    }

    # 2. "Receba atualizações para outros produtos Microsoft" (Microsoft Update Service ID)
    try {
        $ServiceManager = New-Object -ComObject "Microsoft.Update.ServiceManager"
        $ServiceManager.ClientApplicationID = "LR Tecnologia"
        $null = $ServiceManager.AddService2("7971f918-a847-4430-9279-4a52d1efe18d", 7, "")
        Escrever-Log "Atualizacoes para outros produtos Microsoft: ATIVADO." -Nivel "Sucesso"
    }
    catch {
        Escrever-Log "Aviso ao registrar servico Microsoft Update: $($_.Exception.Message)" -Nivel "Aviso"
    }

    # 3. "Me atualize" (inicia verificação de atualizações imediatamente)
    try {
        Start-Process -FilePath "$env:SystemRoot\System32\UsoClient.exe" -ArgumentList "StartInteractiveScan" -WindowStyle Hidden -ErrorAction Stop
        Escrever-Log "Verificacao imediata de atualizacoes iniciada." -Nivel "Sucesso"
    }
    catch {
        Escrever-Log "Aviso ao iniciar verificacao de atualizacoes: $($_.Exception.Message)" -Nivel "Aviso"
    }
}

# ------------------------------------------------------------
# PIPELINE PRINCIPAL (SEM INTERACAO)
# ------------------------------------------------------------

function Executar-SetupComputadorNovo {
    Write-Host ""
    Write-Host "============================================================" -ForegroundColor Cyan
    Write-Host "     SEATTLE - COMPUTADOR NOVO (v$VersaoScript - SEM INTERACAO)" -ForegroundColor Cyan
    Write-Host "============================================================" -ForegroundColor Cyan
    Write-Host ""

    foreach ($Modulo in $ModulosAlvo) {
        Write-Host ""
        Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray
        Escrever-Log "Iniciando modulo: $($Modulo.Nome)" -Nivel "Info"
        Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray

        $Codigo = Obter-CodigoRemoto -Url $Modulo.Url -Nome $Modulo.Nome
        if ([string]::IsNullOrWhiteSpace($Codigo)) {
            continue
        }

        $Funcoes = Obter-FuncoesDoCodigo -Codigo $Codigo

        if ($Funcoes.Count -gt 0) {
            foreach ($Fn in $Funcoes) {
                if ($FuncoesIgnoradas -contains $Fn.Nome) {
                    Escrever-Log "Ignorando funcao interativa/menu: $($Fn.Nome)" -Nivel "Aviso"
                    continue
                }

                try {
                    # Carrega apenas a definicao da funcao na sessao atual
                    . ([scriptblock]::Create($Fn.Codigo))
                    Invocar-FuncaoSemInteracao -NomeFuncao $Fn.Nome
                }
                catch {
                    Escrever-Log "Falha ao carregar funcao '$($Fn.Nome)': $($_.Exception.Message)" -Nivel "Erro"
                }
            }
        }
        else {
            # Caso o arquivo nao tenha blocos function e seja uma sequencia direta de comandos
            Escrever-Log "Nenhuma funcao nomeada encontrada; executando bloco direto de $($Modulo.Nome)..." -Nivel "Aviso"
            try {
                $BlocoLimpo = [scriptblock]::Create($Codigo)
                & $BlocoLimpo
                Escrever-Log "Bloco de $($Modulo.Nome) finalizado." -Nivel "Sucesso"
            }
            catch {
                Escrever-Log "Erro ao executar bloco de $($Modulo.Nome): $($_.Exception.Message)" -Nivel "Erro"
            }
        }
    }

    Configurar-WindowsUpdate

    Write-Host ""
    Write-Host "============================================================" -ForegroundColor Green
    Write-Host "   TODAS AS ROTINAS DE COMPUTADOR NOVO FORAM PROCESSADAS" -ForegroundColor Green
    Write-Host "============================================================" -ForegroundColor Green
    Write-Host ""
}

Executar-SetupComputadorNovo
