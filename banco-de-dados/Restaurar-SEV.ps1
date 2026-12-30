# Por padrão, recupera uma cópia separada. A substituição exige opção explícita e origem compatível.
param(
    [Parameter(Mandatory = $true)][string]$ArquivoBackup,
    [string]$Servidor = '.\SQLEXPRESS',
    [string]$BancoDestino = ('SEV_Recuperado_'+(Get-Date -Format 'yyyyMMdd_HHmmss')),
    [string]$OrigemEsperada = 'SEV_DB_1.3',
    [switch]$SubstituirPrincipal
)

$ErrorActionPreference = 'Stop'
if ($BancoDestino -notmatch '^SEV_[A-Za-z0-9_]{1,90}$' -and $BancoDestino -notin 'SEV_DB_1.1', 'SEV_DB_1.2', 'SEV_DB_1.3') {
    throw 'Nome de destino inválido.'
}
if ($OrigemEsperada -notmatch '^SEV_[A-Za-z0-9_]{1,90}(?:\.[0-9])?$') {
    throw 'Nome de origem inválido.'
}
if ($SubstituirPrincipal -and ($BancoDestino -notin 'SEV_DB', 'SEV_DB_1.3' -or $OrigemEsperada -ne $BancoDestino)) {
    throw 'A substituição exige backup do mesmo banco principal.'
}
if (($BancoDestino -in 'SEV_DB', 'SEV_DB_1.3') -and !$SubstituirPrincipal) {
    throw 'Para substituir o banco principal, use -SubstituirPrincipal. A operação pedirá confirmação e criará um backup preventivo.'
}
if (![System.IO.Path]::IsPathRooted($ArquivoBackup)) {
    throw 'Informe o caminho absoluto do backup, acessível ao serviço SQL Server.'
}
$ArquivoBackup = [System.IO.Path]::GetFullPath($ArquivoBackup)
$conexao = New-Object System.Data.SqlClient.SqlConnection
$configuracao = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$configuracao['Data Source'] = $Servidor
$configuracao['Initial Catalog'] = 'master'
$configuracao['Integrated Security'] = $true
$configuracao['Encrypt'] = $true
$configuracao['TrustServerCertificate'] = $Servidor -in '.\SQLEXPRESS', 'localhost\SQLEXPRESS'
$conexao.ConnectionString = $configuracao.ConnectionString
$conexao.Open()

# Escapa aspas de caminhos e nomes lógicos usados como literais nas instruções de restauração.
function Formatar-LiteralSql([string]$valor) {
    return "N'"+$valor.Replace("'", "''")+"'"
}

# Retorna a tabela inteira para preservar os metadados mesmo quando a consulta traz uma única linha.
function Consultar-Dados([string]$sql) {
    $comando = $conexao.CreateCommand()
    $comando.CommandTimeout = 600
    $comando.CommandText = $sql
    $dados = New-Object System.Data.DataTable
    $adaptador = New-Object System.Data.SqlClient.SqlDataAdapter $comando
    [void]$adaptador.Fill($dados)
    return , $dados
}

# Executa as etapas de recuperação na conexão administrativa e propaga falhas para a limpeza final.
function Executar-ComandoSql([string]$sql) {
    $comando = $conexao.CreateCommand()
    $comando.CommandTimeout = 600
    $comando.CommandText = $sql
    [void]$comando.ExecuteNonQuery()
}
$modoExclusivo = $false

try {
    $origem = Formatar-LiteralSql $ArquivoBackup
    # Confere a origem declarada no backup antes de escolher os arquivos físicos do destino.
    $cabecalho = Consultar-Dados "RESTORE HEADERONLY FROM DISK=$origem;"
    if ($cabecalho.Rows.Count -ne 1 -or $cabecalho.Rows[0].DatabaseName -ne $OrigemEsperada -or $cabecalho.Rows[0].BackupType -ne 1) {
        throw 'Use um arquivo contendo exatamente um backup completo do banco esperado.'
    }
    Executar-ComandoSql "RESTORE VERIFYONLY FROM DISK=$origem WITH CHECKSUM;"
    $arquivos = Consultar-Dados "RESTORE FILELISTONLY FROM DISK=$origem;"
    $pastas = Consultar-Dados "SELECT CONVERT(nvarchar(500),SERVERPROPERTY('InstanceDefaultDataPath')) Dados,CONVERT(nvarchar(500),SERVERPROPERTY('InstanceDefaultLogPath')) Logs,CONVERT(nvarchar(500),SERVERPROPERTY('InstanceDefaultBackupPath')) Backups;"
    $existe = (Consultar-Dados ('SELECT DB_ID('+(Formatar-LiteralSql $BancoDestino)+') AS ID;')).Rows[0].ID -isnot [DBNull]
    if ($existe -and !$SubstituirPrincipal) {
        throw 'O banco de destino já existe. Escolha outro nome; nada foi substituído.'
    }
    $movimentos = @()
    $indice = 0
    # Cada arquivo lógico recebe um caminho próprio para evitar reutilizar os arquivos físicos da origem.
    foreach ($arquivo in $arquivos.Rows) {
        $indice++
        if ($arquivo.Type -notin @('D', 'L')) {
            throw 'Este utilitário suporta apenas arquivos de dados e log comuns.'
        }
        $pasta = if ($arquivo.Type -eq 'L') {
            $pastas.Rows[0].Logs
        } else {
            $pastas.Rows[0].Dados
        }
        if ([string]::IsNullOrWhiteSpace($pasta)) {
            throw 'Pasta padrão da instância não encontrada.'
        }
        $extensao = if ($arquivo.Type -eq 'L') {
            '.ldf'
        } else {
            '.mdf'
        }
        $destino = Join-Path $pasta ($BancoDestino+'_'+[Guid]::NewGuid().ToString('N')+'_'+$indice+$extensao)
        $movimentos += ('MOVE '+(Formatar-LiteralSql $arquivo.LogicalName)+' TO '+(Formatar-LiteralSql $destino))
    }
    if ($SubstituirPrincipal) {
        Write-Host "Feche o SEV em todos os computadores. O destino é $BancoDestino."
        if ((Read-Host "Digite RESTAURAR $BancoDestino para confirmar") -cne "RESTAURAR $BancoDestino") {
            throw 'Restauração cancelada.'
        }
        if ($existe) {
            # A cópia preventiva precisa passar pela verificação antes de desconectar os usuários do banco atual.
            $preventivo = Join-Path $pastas.Rows[0].Backups ($BancoDestino+'_antes_restauracao_'+[Guid]::NewGuid().ToString('N')+'.bak')
            Executar-ComandoSql ("BACKUP DATABASE [$BancoDestino] TO DISK="+(Formatar-LiteralSql $preventivo)+' WITH COPY_ONLY,CHECKSUM;')
            Executar-ComandoSql ('RESTORE VERIFYONLY FROM DISK='+(Formatar-LiteralSql $preventivo)+' WITH CHECKSUM;')
            Write-Host ('Backup preventivo verificado: '+$preventivo)
            Executar-ComandoSql "ALTER DATABASE [$BancoDestino] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;"
            $modoExclusivo = $true
        }
    }
    $opcoes = $movimentos -join ','
    if ($SubstituirPrincipal) {
        $opcoes += ',REPLACE'
    }
    Executar-ComandoSql ("RESTORE DATABASE [$BancoDestino] FROM DISK=$origem WITH $opcoes,RECOVERY,CHECKSUM;")
    Executar-ComandoSql "ALTER DATABASE [$BancoDestino] SET MULTI_USER;"
    $modoExclusivo = $false
    # Confere a integridade da base restaurada antes de invalidar as sessões trazidas pelo backup.
    Executar-ComandoSql "DBCC CHECKDB ([$BancoDestino]) WITH NO_INFOMSGS;"
    Executar-ComandoSql "USE [$BancoDestino]; IF OBJECT_ID('dbo.SessoesAplicacao','U') IS NOT NULL DELETE dbo.SessoesAplicacao;"
    $conexao.ChangeDatabase("master")
    Write-Output "Restauração concluída e integridade verificada: $BancoDestino"
    if (!$SubstituirPrincipal) {
        Write-Output 'O banco original foi preservado. Este banco recuperado serve para conferir os dados antes de uma substituição.'
    }
} finally {
    # Se a restauração falhar após o bloqueio, tenta devolver o acesso aos demais usuários.
    if ($modoExclusivo) {
        try {
            Executar-ComandoSql "ALTER DATABASE [$BancoDestino] SET MULTI_USER;"
        } catch {
            Write-Warning "Confira o estado de $BancoDestino no SSMS."
        }
    }
    $conexao.Dispose()
}
