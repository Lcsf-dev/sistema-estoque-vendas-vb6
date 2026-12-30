# Instala uma base nova. A atualização de bases existentes é feita por Atualizar-Banco.ps1.
param(
    [string]$Servidor = '.\SQLEXPRESS',
    [string]$BancoDestino = 'SEV_DB_1.3',
    [switch]$BaseTeste12
)

$ErrorActionPreference = 'Stop'
if ($BancoDestino -notmatch '^(?:[A-Za-z][A-Za-z0-9_]{0,63}|SEV_DB_1\.3)$') {
    throw 'Nome de banco inválido.'
}
$configuracao = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$configuracao['Data Source'] = $Servidor
$configuracao['Initial Catalog'] = 'master'
$configuracao['Integrated Security'] = $true
$configuracao['Encrypt'] = $true
$configuracao['TrustServerCertificate'] = $Servidor -in '.\SQLEXPRESS', 'localhost\SQLEXPRESS'
$conexao = New-Object System.Data.SqlClient.SqlConnection $configuracao.ConnectionString
$conexao.Open()
$transacao = $null

# Adapta as referências ao banco padrão para executar cada arquivo no destino validado.
function Executar-ArquivoSql([string]$relativo) {
    $sql = Get-Content -LiteralPath (Join-Path $PSScriptRoot $relativo) -Raw -Encoding UTF8
    # Em T-SQL, o ponto da versão pertence ao nome do banco.
    $sql = $sql.Replace('USE SEV_DB;', 'USE [SEV_DB];')
    $sql = $sql.Replace('BACKUP DATABASE SEV_DB TO', 'BACKUP DATABASE [SEV_DB] TO')
    $sql = $sql.Replace('SEV_DB', $BancoDestino)
    # GO separa lotes no cliente. A mesma conexão mantém o contexto do banco entre os lotes.
    foreach ($lote in [regex]::Split($sql, '(?im)^\s*GO\s*\r?$')) {
        if ([string]::IsNullOrWhiteSpace($lote)) {
            continue
        }
        $comando = $conexao.CreateCommand()
        $comando.CommandTimeout = 120
        $comando.CommandText = $lote
        if ($null -ne $script:transacao) {
            $comando.Transaction = $script:transacao
        }
        [void]$comando.ExecuteNonQuery()
    }
    Write-Output ('Aplicado: '+$relativo)
}

try {
    $comando = $conexao.CreateCommand()
    $comando.CommandText = 'SELECT DB_ID(@Nome);'
    [void]$comando.Parameters.AddWithValue('@Nome', $BancoDestino)
    if ($comando.ExecuteScalar() -isnot [DBNull]) {
        throw 'O banco de destino já existe. Este instalador é exclusivo para banco novo; nenhum arquivo foi aplicado.'
    }
    # O ensaio interrompe a instalação antes da 007 e só pode usar um nome descartável gerado pelos testes.
    if ($BaseTeste12 -and $BancoDestino -notmatch '^SEV_TESTES_[a-f0-9]{32}$') {
        throw 'Base exclusiva para testes.'
    }
    # A criação do banco ocorre antes da transação das migrações. Uma falha posterior pode deixar
    # a estrutura inicial no servidor e requer conferência antes de outra tentativa.
    Executar-ArquivoSql 'migracoes\001_EstruturaInicial.sql'
    $conexao.ChangeDatabase($BancoDestino)
    $script:transacao = $conexao.BeginTransaction()
    # Operações cria as sessões usadas pelos cadastros. A ordem é intencional.
    foreach ($arquivo in @('003_Operacoes.sql', '002_Cadastros.sql', '004_IntegrarServicoExistente.sql', '005_AuditoriaCadastros.sql', '006_PainelRelatorios.sql', '007_Confiabilidade.sql')) {
        if ($BaseTeste12 -and $arquivo.StartsWith('007_')) {
            break
        }
        Executar-ArquivoSql ('migracoes\'+$arquivo)
    }
    $script:transacao.Commit()
    $script:transacao = $null
    Write-Output "Banco $BancoDestino instalado. Não há usuários nem senhas padrão; crie o administrador no aplicativo."
} catch {
    if ($null -ne $script:transacao) {
        try {
            $script:transacao.Rollback()
        } catch {
        }
    }
    throw
} finally {
    $conexao.Dispose()
}
