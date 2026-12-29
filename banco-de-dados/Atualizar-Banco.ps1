[CmdletBinding()]
param(
    [string]$Servidor='.\SQLEXPRESS',
    [Parameter(Mandatory)][ValidatePattern('^(?:[A-Za-z][A-Za-z0-9_]{0,63}|SEV_DB_1\.3)$')][string]$BancoDestino,
    [Parameter(Mandatory)][string]$PastaBackup,
    [hashtable]$Resultado
)
$ErrorActionPreference='Stop'
if ($BancoDestino -in 'master','tempdb','msdb','model') { throw 'Banco de sistema recusado.' }
$config=New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$config['Data Source']=$Servidor
$config['Initial Catalog']=$BancoDestino
$config['Integrated Security']=$true
$config['Encrypt']=$true
$config['TrustServerCertificate']=$Servidor -in '.\SQLEXPRESS','localhost\SQLEXPRESS'
$cn=New-Object System.Data.SqlClient.SqlConnection $config.ConnectionString
$tx=$null
function Executar-Lote([string]$Sql) {
    $cmd=$cn.CreateCommand()
    $cmd.CommandText=$Sql
    $cmd.CommandTimeout=600
    $cmd.Transaction=$tx
    if ($Sql.Contains('DISK=@Arquivo')) {
        [void]$cmd.Parameters.AddWithValue('@Arquivo',$arquivo)
    }
    $cmd.ExecuteScalar()
}
try {
    $cn.Open()
    $estado=Executar-Lote "SELECT COALESCE(OBJECT_ID('dbo.HistoricoMigracoes'),0)"
    if ($estado -ne 0) {
        $versao=Executar-Lote 'SELECT MAX(Ordem) FROM dbo.HistoricoMigracoes'
        if ($versao -ne 7) { throw 'Versao desconhecida. Atualizacao interrompida.' }
        Write-Output 'Versao 007 ja instalada.'
        return
    }
    # Recusa uma base parcial antes de iniciar o backup ou alterar objetos.
    $null=Executar-Lote @"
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
    $arquivo=$PastaBackup.TrimEnd('\')+'\'+$BancoDestino+'_'+[Guid]::NewGuid().ToString('N')+'.bak'
    $null=Executar-Lote "BACKUP DATABASE [$BancoDestino] TO DISK=@Arquivo WITH COPY_ONLY,CHECKSUM"
    $null=Executar-Lote 'RESTORE VERIFYONLY FROM DISK=@Arquivo WITH CHECKSUM'
    if ($null -ne $Resultado) { $Resultado.Arquivo=$arquivo }
    Write-Output "Backup verificado no servidor em $arquivo"
    $tx=$cn.BeginTransaction()
    $sql=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'migracoes\007_Confiabilidade.sql') -Raw -Encoding UTF8
    foreach ($lote in [regex]::Split($sql,'(?im)^\s*GO\s*\r?$')) {
        if ($lote.Trim()) { $null=Executar-Lote $lote }
    }
    $null=Executar-Lote "INSERT dbo.Auditoria(Acao,Detalhes) VALUES(N'Backup criado e verificado',N'Atualização 007 antes da migração')"
    $tx.Commit()
    Write-Output 'Atualizacao 007 concluida.'
} catch {
    if ($tx -and $tx.Connection) { $tx.Rollback() }
    throw
} finally { $cn.Dispose() }
