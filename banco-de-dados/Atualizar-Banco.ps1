# Atualiza a base 1.2 indicada explicitamente e exige um backup verificado antes da migração.
[CmdletBinding()]
param(
    [string]$Servidor = '.\SQLEXPRESS',
    [Parameter(Mandatory)][ValidatePattern('^(?:[A-Za-z][A-Za-z0-9_]{0,63}|SEV_DB_1\.3)$')][string]$BancoDestino,
    [Parameter(Mandatory)][string]$PastaBackup,
    [hashtable]$Resultado
)

$ErrorActionPreference = 'Stop'
if ($BancoDestino -in 'master', 'tempdb', 'msdb', 'model') {
    throw 'Banco de sistema recusado.'
}
$configuracao = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$configuracao['Data Source'] = $Servidor
$configuracao['Initial Catalog'] = $BancoDestino
$configuracao['Integrated Security'] = $true
$configuracao['Encrypt'] = $true
$configuracao['TrustServerCertificate'] = $Servidor -in '.\SQLEXPRESS', 'localhost\SQLEXPRESS'
$conexaoBanco = New-Object System.Data.SqlClient.SqlConnection $configuracao.ConnectionString
$transacao = $null

# Usa a conexão do destino em todos os lotes e vincula os comandos à transação quando ela está ativa.
function Executar-Lote([string]$Sql) {
    $comandoSql = $conexaoBanco.CreateCommand()
    $comandoSql.CommandText = $Sql
    $comandoSql.CommandTimeout = 600
    $comandoSql.Transaction = $transacao
    if ($Sql.Contains('DISK=@Arquivo')) {
        [void]$comandoSql.Parameters.AddWithValue('@Arquivo', $arquivo)
    }
    $comandoSql.ExecuteScalar()
}

try {
    $conexaoBanco.Open()
    # Uma base já na versão 007 dispensa reaplicação. Um histórico inesperado exige revisão manual.
    $estado = Executar-Lote "SELECT COALESCE(OBJECT_ID('dbo.HistoricoMigracoes'),0)"
    if ($estado -ne 0) {
        $versao = Executar-Lote 'SELECT MAX(Ordem) FROM dbo.HistoricoMigracoes'
        if ($versao -ne 7) {
            throw 'Versão desconhecida. Atualização interrompida.'
        }
        Write-Output 'Versão 007 já instalada.'
        return
    }
    # Recusa uma base parcial antes de iniciar o backup ou alterar objetos.
    $null = Executar-Lote @"
IF OBJECT_ID('dbo.usp_PainelResumo','P') IS NULL
    OR OBJECT_ID('dbo.usp_RelatorioItens','P') IS NULL
    OR OBJECT_ID('dbo.usp_ServicoInserir','P') IS NULL
    OR OBJECT_ID('dbo.usp_FinalizarVenda','P') IS NULL
    OR COL_LENGTH('dbo.Vendas','ChaveOperacao') IS NULL
    OR NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id=OBJECT_ID('dbo.Vendas')
        AND name='UX_Vendas_ChaveOperacao' AND is_unique=1 AND is_disabled=0)
    OR (SELECT COUNT(*) FROM sys.triggers WHERE is_disabled=0 AND name IN
        ('trg_Categorias_Auditoria','trg_Clientes_Auditoria','trg_Fornecedores_Auditoria',
         'trg_Produtos_Auditoria','trg_Servicos_Auditoria'))<>5
    THROW 50700,'Base 1.2 incompleta',1;
"@
    # O caminho é acessado pelo serviço SQL. O nome único preserva cópias de tentativas anteriores.
    $arquivo = $PastaBackup.TrimEnd('\')+'\'+$BancoDestino+'_'+[Guid]::NewGuid().ToString('N')+'.bak'
    $null = Executar-Lote "BACKUP DATABASE [$BancoDestino] TO DISK=@Arquivo WITH COPY_ONLY,CHECKSUM"
    $null = Executar-Lote 'RESTORE VERIFYONLY FROM DISK=@Arquivo WITH CHECKSUM'
    # O ensaio de restauração só recebe o caminho depois que o servidor verifica o backup.
    if ($null -ne $Resultado) {
        $Resultado.Arquivo = $arquivo
    }
    Write-Output "Backup verificado no servidor em $arquivo"
    # A estrutura e o registro da versão precisam ser confirmados juntos.
    $transacao = $conexaoBanco.BeginTransaction()
    $sql = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'migracoes\007_Confiabilidade.sql') -Raw -Encoding UTF8
    foreach ($lote in [regex]::Split($sql, '(?im)^\s*GO\s*\r?$')) {
        if ($lote.Trim()) {
            $null = Executar-Lote $lote
        }
    }
    $null = Executar-Lote "INSERT dbo.Auditoria(Acao,Detalhes) VALUES(N'Backup criado e verificado',N'Atualização 007 antes da migração')"
    $transacao.Commit()
    Write-Output 'Atualização 007 concluída.'
} catch {
    if ($transacao -and $transacao.Connection) {
        $transacao.Rollback()
    }
    throw
} finally {
    $conexaoBanco.Dispose()
}
