# Cada execução usa uma base com identificador único para isolar dados, sessões e bloqueios.
param(
    [string]$Servidor = '.\SQLEXPRESS',
    [switch]$ConservarBanco,
    [switch]$EnsaiarAtualizacao,
    [switch]$MedirConsultas
)

$ErrorActionPreference = 'Stop'
$banco = 'SEV_TESTES_'+[Guid]::NewGuid().ToString('N')
$criado = $false
$configuracao = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$configuracao['Data Source'] = $Servidor
$configuracao['Initial Catalog'] = 'master'
$configuracao['Integrated Security'] = $true
$configuracao['Encrypt'] = $true
$configuracao['TrustServerCertificate'] = $Servidor -in '.\SQLEXPRESS', 'localhost\SQLEXPRESS'
$conexaoBanco = New-Object System.Data.SqlClient.SqlConnection $configuracao.ConnectionString
$conexaoBanco.Open()

# Executa a preparação e a limpeza na conexão do ensaio, sem incorporar contagens de linhas aos resultados.
function Executar-ComandoSql([string]$sql) {
    $comando = $conexaoBanco.CreateCommand()
    $comando.CommandTimeout = 120
    $comando.CommandText = $sql
    [void]$comando.ExecuteNonQuery()
}

# A vírgula preserva valores binários como a versão de um cadastro em um único objeto.
function Obter-ValorSql([string]$sql) {
    $comando = $conexaoBanco.CreateCommand()
    $comando.CommandText = $sql
    return , $comando.ExecuteScalar()
}

# A primeira condição falsa interrompe o ensaio e identifica a regra que falhou.
function Verificar-Resultado([bool]$condicao, [string]$nome) {
    if (!$condicao) {
        throw "FALHOU: $nome"
    }
    Write-Output "OK: $nome"
}

# O DataSet mantém os resultados separados para validar rotinas que devolvem várias tabelas.
function Ler-Resultados([System.Data.SqlClient.SqlCommand]$comando) {
    $dados = New-Object System.Data.DataSet
    $adaptador = New-Object System.Data.SqlClient.SqlDataAdapter $comando
    try {
        [void]$adaptador.Fill($dados)
        return , $dados
    } finally {
        $adaptador.Dispose()
    }
}

# Executa a consulta distribuída com o sistema para que o teste acompanhe alterações no próprio SQL.
function Consultar-Arquivo([string]$caminho) {
    $comando = $conexaoBanco.CreateCommand()
    try {
        $comando.CommandTimeout = 120
        $comando.CommandText = Get-Content -LiteralPath (Join-Path $PSScriptRoot $caminho) -Raw -Encoding UTF8
        return , (Ler-Resultados $comando)
    } finally {
        $comando.Dispose()
    }
}

# Compara os totais do relatório com a venda de referência antes e depois do cancelamento.
function Verificar-VendasPorPeriodo([int]$quantidade, [decimal]$valor, [int]$produtos) {
    $relatorio = Consultar-Arquivo '..\consultas\VendasPorPeriodo.sql'
    $vendedores = $relatorio.Tables[0].Rows
    $itens = $relatorio.Tables[1]
    $servicos = $itens.Select("TipoItem = 'S'")
    $mercadorias = $itens.Select("TipoItem = 'P'")

    Verificar-Resultado (
        $vendedores.Count -eq 1 -and $vendedores[0].QuantidadeVendas -eq $quantidade -and
        $vendedores[0].ValorLiquido -eq $valor -and $vendedores[0].TicketMedio -eq ($valor / $quantidade)
    ) "Vendas por período com $quantidade venda(s) finalizada(s)"
    Verificar-Resultado (
        $itens.Rows.Count -eq (1 + $produtos) -and $mercadorias.Count -eq $produtos -and
        (!$produtos -or ($mercadorias[0].Quantidade -eq 1 -and $mercadorias[0].ValorBrutoDosItens -eq 20)) -and
        $servicos.Count -eq 1 -and $servicos[0].Quantidade -eq $quantidade -and
        $servicos[0].ValorBrutoDosItens -eq (15 * $quantidade)
    ) "Itens por período com $produtos produto(s) e $quantidade serviço(s)"
}

# Deriva os parâmetros do servidor para testar a assinatura real e distinguir valores nulos de saídas.
function Executar-Procedimento([string]$nome, [hashtable]$valores) {
    $comando = $conexaoBanco.CreateCommand()
    $comando.CommandType = 'StoredProcedure'
    $comando.CommandText = 'dbo.'+$nome
    $comando.CommandTimeout = 120
    [System.Data.SqlClient.SqlCommandBuilder]::DeriveParameters($comando)
    foreach ($parametro in $comando.Parameters) {
        if ($parametro.Direction -in @('Input', 'InputOutput')) {
            $parametro.Value = [DBNull]::Value
        }
    }
    if ($comando.Parameters.Contains('@Token')) {
        $comando.Parameters['@Token'].Value = $script:identificadorSessao
    }
    foreach ($chaveParametro in $valores.Keys) {
        if ($null -eq $valores[$chaveParametro]) {
            $comando.Parameters['@'+$chaveParametro].Value = [DBNull]::Value
        } else {
            $comando.Parameters['@'+$chaveParametro].Value = $valores[$chaveParametro]
        }
    }
    $dados = Ler-Resultados $comando
    if ($comando.Parameters.Contains('@ServicoID')) {
        $script:servico = [int]$comando.Parameters['@ServicoID'].Value
    }
    return , $dados
}

# Apenas o erro SQL esperado comprova a recusa. Sucesso indevido ou falha de infraestrutura reprova o teste.
function Confirmar-Recusa([string]$nome, [hashtable]$valores, [int]$codigo) {
    try {
        $null = Executar-Procedimento $nome $valores
        throw "Aceitou operação inválida: $nome"
    } catch {
        $excecao = $_.Exception
        while ($excecao.InnerException) {
            $excecao = $excecao.InnerException
        }
        if ($excecao -isnot [System.Data.SqlClient.SqlException] -or $excecao.Number -ne $codigo) {
            throw
        }
        Write-Output "OK: $nome recusou operação ($codigo)"
    }
}

try {
    Write-Output ("Banco temporário: "+$banco)
    & (Join-Path $PSScriptRoot '..\Instalar-Banco.ps1') -Servidor $Servidor -BancoDestino $banco -BaseTeste12
    $criado = $true
    $conexaoBanco.ChangeDatabase($banco)
    $script:identificadorSessao = [Guid]::Empty
    $credencial = ('A'*32)+':'+('B'*64)
    $null = Executar-Procedimento 'usp_PrimeiroAdministrador' @{
        Nome = 'Administrador de validação'
        Usuario = 'admin_teste'
        Credencial = $credencial
    }
    $autenticacao = Executar-Procedimento 'usp_AutenticarUsuario' @{
        Usuario = 'admin_teste'
        Prova = ('B'*64)
    }
    $script:identificadorSessao = [Guid]$autenticacao.Tables[0].Rows[0].Token
    Verificar-Resultado ($script:identificadorSessao -ne [Guid]::Empty) 'Administrador e sessão'
    Executar-ComandoSql (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestarValidacoesServico.sql') -Raw -Encoding UTF8)
    Write-Output 'OK: nome, preço e duração inválidos rejeitados com sessão autenticada'
    $null = Executar-Procedimento 'usp_CategoriasSalvar' @{
        ID = 0
        Nome = 'Categoria de teste'
    }
    $categoria = Obter-ValorSql 'SELECT MAX(CategoriaID) FROM dbo.Categorias'
    $null = Executar-Procedimento 'usp_FornecedoresSalvar' @{
        ID = 0
        NomeRazao = 'Fornecedor de teste'
        CNPJ = ''
        Telefone = ''
        Email = ''
    }
    $fornecedor = Obter-ValorSql 'SELECT MAX(FornecedorID) FROM dbo.Fornecedores'
    $null = Executar-Procedimento 'usp_ClientesSalvar' @{
        ID = 0
        Nome = 'Cliente de teste'
        CPF_CNPJ = ''
        Telefone = ''
        Email = ''
        Endereco = ''
    }
    $cliente = Obter-ValorSql 'SELECT MAX(ClienteID) FROM dbo.Clientes'
    $null = Executar-Procedimento 'usp_ProdutosSalvar' @{
        ID = 0
        Nome = 'Película de teste'
        CodigoBarras = '789000000001'
        CategoriaID = $categoria
        FornecedorID = $fornecedor
        PrecoCusto = 8
        PrecoVenda = 20
        EstoqueMinimo = 2
    }
    $produto = Obter-ValorSql 'SELECT MAX(ProdutoID) FROM dbo.Produtos'
    $null = Executar-Procedimento 'usp_ServicoInserir' @{
        Nome = 'Aplicação de teste'
        Descricao = 'Serviço de validação'
        Preco = 15
        DuracaoEstimadaMinutos = 10
    }
    $null = Executar-Procedimento 'usp_EstoqueMovimentar' @{
        ProdutoID = $produto
        Tipo = 'E'
        Quantidade = 10
        Motivo = 'Estoque de validação'
    }
    $null = Executar-Procedimento 'usp_AbrirCaixa' @{
        TerminalCaixaID = 1
        SaldoInicial = 100
    }
    $caixa = Obter-ValorSql 'SELECT MAX(CaixaID) FROM dbo.Caixas'
    Confirmar-Recusa 'usp_AbrirCaixa' @{
        TerminalCaixaID = 1
        SaldoInicial = 0
    } 50401
    # A restauração usa uma segunda base exclusiva desta execução.
    # Parte da estrutura 1.2, testa a migração e sua reexecução e confere a recuperação do backup anterior.
    if ($EnsaiarAtualizacao) {
        $pasta = Obter-ValorSql "SELECT CONVERT(nvarchar(500),SERVERPROPERTY('InstanceDefaultBackupPath'))"
        $resultado = @{}
        $copia = 'SEV_RESTAURACAO_'+[Guid]::NewGuid().ToString('N')
        $atualizador = Join-Path $PSScriptRoot '..\Atualizar-Banco.ps1'
        & $atualizador -Servidor $Servidor -BancoDestino $banco -PastaBackup $pasta -Resultado $resultado
        & $atualizador -Servidor $Servidor -BancoDestino $banco -PastaBackup $pasta
        Verificar-Resultado ((Obter-ValorSql 'SELECT COUNT(*) FROM dbo.HistoricoMigracoes') -eq 7) 'Reexecução preserva o histórico'
        & (Join-Path $PSScriptRoot '..\Restaurar-SEV.ps1') -Servidor $Servidor -ArquivoBackup $resultado.Arquivo -OrigemEsperada $banco -BancoDestino $copia
        try {
            Verificar-Resultado ((Obter-ValorSql "SELECT EstoqueAtual FROM [$copia].dbo.Produtos WHERE ProdutoID=$produto") -eq 10) 'Restauração preserva saldo anterior'
        } finally {
            if ($copia -notmatch '^SEV_RESTAURACAO_[a-f0-9]{32}$') {
                throw 'Destino inesperado'
            }
            # Libera a sessão ociosa que terminou a restauração conectada à cópia.
            [System.Data.SqlClient.SqlConnection]::ClearAllPools()
            Executar-ComandoSql "DROP DATABASE [$copia]"
        }
    } else {
        # A estrutura e o registro da versão precisam ser confirmados juntos.
        $transacao = $conexaoBanco.BeginTransaction()
        try {
            $sql = Get-Content (Join-Path $PSScriptRoot '..\migracoes\007_Confiabilidade.sql') -Raw -Encoding UTF8
            foreach ($lote in [regex]::Split($sql, '(?im)^\s*GO\s*\r?$')) {
                if (!$lote.Trim()) {
                    continue
                }
                $comandoSql = $conexaoBanco.CreateCommand()
                $comandoSql.Transaction = $transacao
                $comandoSql.CommandText = $lote
                [void]$comandoSql.ExecuteNonQuery()
            }
            $transacao.Commit()
        } finally {
            $transacao.Dispose()
        }
    }
    if ($MedirConsultas) {
        Executar-ComandoSql "ALTER DATABASE [$banco] SET QUERY_STORE = ON (OPERATION_MODE = READ_WRITE, QUERY_CAPTURE_MODE = ALL)"
    }
    Verificar-Resultado ((Obter-ValorSql "SELECT EstoqueAtual FROM dbo.Produtos WHERE ProdutoID=$produto") -eq 10) 'Atualização preserva saldo'
    Verificar-Resultado ((Executar-Procedimento 'usp_Diagnostico' @{}).Tables[0].Rows[0].VersaoBanco -eq 7) 'Estrutura 007'
    Verificar-Resultado ((Executar-Procedimento 'usp_PainelDias' @{}).Tables[0].Rows.Count -eq 7) 'Sete dias no painel'
    Executar-ComandoSql "CREATE USER OperadorTeste WITHOUT LOGIN; ALTER ROLE sev_operacao ADD MEMBER OperadorTeste;"
    Verificar-Resultado ((Obter-ValorSql "EXECUTE AS USER='OperadorTeste'; SELECT COALESCE(HAS_PERMS_BY_NAME('dbo.Vendas','OBJECT','SELECT'),0)+COALESCE(HAS_PERMS_BY_NAME('dbo.usp_BackupCriar','OBJECT','EXECUTE'),0)+1-COALESCE(HAS_PERMS_BY_NAME('dbo.usp_FinalizarVenda','OBJECT','EXECUTE'),0); REVERT;") -eq 0) 'Sem leitura direta ou backup'
    $chave = [Guid]::NewGuid()
    # A repetição da mesma chave e dos mesmos dados deve recuperar a venda sem duplicar lançamentos.
    $venda = @{
        CaixaID = $caixa
        ClienteID = $cliente
        Desconto = 0
        Chave = $chave
        Itens = "<itens><item tipo='P' id='$produto' qtd='1'/><item tipo='S' id='$script:servico' qtd='1'/></itens>"
        Pagamentos = "<pagamentos><pagamento forma='DINHEIRO' valor='20' recebido='50'/><pagamento forma='PIX' valor='15' recebido='15'/></pagamentos>"
    }
    $retorno = Executar-Procedimento 'usp_FinalizarVenda' $venda
    $codigoVenda = $retorno.Tables[0].Rows[0].VendaID
    Verificar-Resultado ((Obter-ValorSql "SELECT EstoqueAtual FROM dbo.Produtos WHERE ProdutoID=$produto") -eq 9) 'Venda baixa somente produto'
    Verificar-Resultado ((Obter-ValorSql "SELECT TotalVenda FROM dbo.Vendas WHERE VendaID=$codigoVenda") -eq 35) 'Venda mista total 35'
    Verificar-Resultado ((Obter-ValorSql "SELECT SUM(Troco) FROM dbo.PagamentosVenda WHERE VendaID=$codigoVenda") -eq 30) 'Troco 30'
    $repeticao = Executar-Procedimento 'usp_FinalizarVenda' $venda
    Verificar-Resultado ($repeticao.Tables[0].Rows[0].VendaID -eq $codigoVenda) 'Repetição retorna o mesmo código de venda'
    Verificar-Resultado ((Obter-ValorSql 'SELECT COUNT(*) FROM dbo.Vendas') -eq 1) 'Repetição não duplica venda'
    $resumo = Executar-Procedimento 'usp_CaixaResumo' @{
        CaixaID = $caixa
    }
    Verificar-Resultado ($resumo.Tables[0].Rows[0].DinheiroEsperado -eq 120 -and $resumo.Tables[0].Rows[0].EletronicosLiquidos -eq 15) 'Caixa separa dinheiro e PIX'
    Verificar-Resultado ($resumo.Tables[0].Rows[0].PixLiquido -eq 15 -and $resumo.Tables[0].Rows[0].CreditoLiquido -eq 0) 'PIX separado dos cartões'
    # Isola dois motivos de recusa, a alteração do desconto na mesma chave e o envio após conciliação sem venda.
    $outra = $venda.Clone()
    $outra.Desconto = 1
    Confirmar-Recusa 'usp_FinalizarVenda' $outra 50701
    $outra.Chave = [Guid]::NewGuid()
    $null = Executar-Procedimento 'usp_ReconciliarVenda' @{
        Chave = $outra.Chave
    }
    Confirmar-Recusa 'usp_FinalizarVenda' $outra 50702
    $original = $venda.Clone()
    # A segunda conexão mantém o recurso ocupado até a reconciliação começar.
    $bloqueio = New-Object System.Data.SqlClient.SqlConnection $configuracao.ConnectionString
    try {
        $bloqueio.Open()
        $bloqueio.ChangeDatabase($banco)
        $comandoSql = $bloqueio.CreateCommand()
        $comandoSql.CommandText = "BEGIN TRAN; EXEC sys.sp_getapplock @Resource='SEV_VENDA_$($chave.ToString().ToUpperInvariant())',@LockMode='Exclusive',@LockOwner='Transaction'"
        [void]$comandoSql.ExecuteNonQuery()
        $consulta = $conexaoBanco.CreateCommand()
        $consulta.CommandText = "EXEC dbo.usp_ReconciliarVenda '$script:identificadorSessao','$chave'"
        # A chamada assíncrona permite liberar o bloqueio enquanto a outra sessão tenta conciliar a venda.
        $tarefa = $consulta.ExecuteScalarAsync()
        Start-Sleep -Milliseconds 250
        Verificar-Resultado (!$tarefa.IsCompleted) 'Reconciliação aguarda a transação concorrente'
        $comandoSql.CommandText = 'COMMIT'
        [void]$comandoSql.ExecuteNonQuery()
        Verificar-Resultado ($tarefa.Result -eq (Obter-ValorSql "SELECT NumeroVenda FROM dbo.Vendas WHERE VendaID=$codigoVenda")) 'Recuperação após commit'
    } finally {
        $bloqueio.Dispose()
    }
    $venda.Chave = [Guid]::NewGuid()
    $venda.Itens = "<itens><item tipo='P' id='$produto' qtd='100'/></itens>"
    Confirmar-Recusa 'usp_FinalizarVenda' $venda 50507
    Verificar-Resultado ((Obter-ValorSql 'SELECT COUNT(*) FROM dbo.Vendas') -eq 1) 'Falha de estoque não grava venda parcial'
    $venda.Itens = "<itens><item tipo='S' id='$script:servico' qtd='1'/></itens>"
    $venda.Desconto = 1
    Confirmar-Recusa 'usp_FinalizarVenda' $venda 50509
    $venda.Desconto = 0
    Confirmar-Recusa 'usp_FinalizarVenda' $venda 50510
    $venda.Pagamentos = "<pagamentos><pagamento forma='CREDITO' valor='15' recebido='15'/></pagamentos>"
    $null = Executar-Procedimento 'usp_FinalizarVenda' $venda
    Verificar-Resultado ((Obter-ValorSql "SELECT EstoqueAtual FROM dbo.Produtos WHERE ProdutoID=$produto") -eq 9) 'Venda só de serviço preserva estoque'
    # Duas parcelas na venda mista não podem multiplicar itens ou valores.
    Verificar-VendasPorPeriodo -quantidade 2 -valor 50 -produtos 1
    $filtros = @{
        Tipo = 'VENDAS'
        Inicio = (Get-Date).Date.AddDays(-1)
        Fim = (Get-Date).Date.AddDays(1)
        Pagina = 1
        Linhas = 1
    }
    $primeira = Executar-Procedimento 'usp_ConsultaOperacional' $filtros
    $filtros.Pagina = 2
    $segunda = Executar-Procedimento 'usp_ConsultaOperacional' $filtros
    Verificar-Resultado ($primeira.Tables[0].Rows.Count -eq 1 -and $segunda.Tables[0].Rows[0].VendaID -eq $codigoVenda -and $primeira.Tables[0].Rows[0].VendaID -ne $codigoVenda) 'Páginas distintas em ordem de venda'
    $filtros.Pagina = 0
    Confirmar-Recusa 'usp_ConsultaOperacional' $filtros 50602
    $null = Executar-Procedimento 'usp_CancelarVenda' @{
        VendaID = $codigoVenda
        CaixaEstornoID = $caixa
        Motivo = 'Cancelamento de validação'
    }
    Verificar-Resultado ((Obter-ValorSql "SELECT EstoqueAtual FROM dbo.Produtos WHERE ProdutoID=$produto") -eq 10) 'Cancelamento devolve produto'
    $resumo = Executar-Procedimento 'usp_CaixaResumo' @{
        CaixaID = $caixa
    }
    Verificar-Resultado ($resumo.Tables[0].Rows[0].PixLiquido -eq 0 -and $resumo.Tables[0].Rows[0].CreditoLiquido -eq 15) 'Estorno por forma de pagamento'
    Confirmar-Recusa 'usp_CancelarVenda' @{
        VendaID = $codigoVenda
        CaixaEstornoID = $caixa
        Motivo = 'Repetição'
    } 50522
    $null = Executar-Procedimento 'usp_MovimentarCaixa' @{
        CaixaID = $caixa
        Tipo = 'SUPRIMENTO'
        Valor = 50
        Motivo = 'Validação'
    }
    $null = Executar-Procedimento 'usp_MovimentarCaixa' @{
        CaixaID = $caixa
        Tipo = 'SANGRIA'
        Valor = 20
        Motivo = 'Validação'
    }
    Confirmar-Recusa 'usp_MovimentarCaixa' @{
        CaixaID = $caixa
        Tipo = 'SANGRIA'
        Valor = 999
        Motivo = 'Validação'
    } 50404
    $retorno = Executar-Procedimento 'usp_FecharCaixa' @{
        CaixaID = $caixa
        Conferido = 129
    }
    Verificar-Resultado ($retorno.Tables[0].Rows[0].Esperado -eq 130 -and $retorno.Tables[0].Rows[0].Diferenca -eq -1) 'Fechamento calcula saldo e diferença'
    $venda.Chave = [Guid]::NewGuid()
    Confirmar-Recusa 'usp_FinalizarVenda' $venda 50504
    # Guarda a versão anterior para simular uma tela desatualizada após a edição por outro operador.
    $versao = Obter-ValorSql "SELECT Versao FROM dbo.Categorias WHERE CategoriaID=$categoria"
    $null = Executar-Procedimento 'usp_CategoriasSalvar' @{
        ID = $categoria
        Versao = $versao
        Nome = 'Categoria alterada'
    }
    Confirmar-Recusa 'usp_CategoriasSalvar' @{
        ID = $categoria
        Versao = $versao
        Nome = 'Sobrescrita indevida'
    } 50100
    # A inclusão também contém o nome original. Exija a alteração deste registro.
    $historico = Obter-ValorSql @"
SELECT COUNT(*) FROM dbo.Auditoria
WHERE Entidade = N'Categorias' AND RegistroID = $categoria AND Acao = N'Cadastro alterado'
    AND Detalhes LIKE N'Antes: %"Nome":"Categoria de teste"%; Depois: %"Nome":"Categoria alterada"%'
"@
    Verificar-Resultado ($historico -eq 1) 'Auditoria registra o nome anterior e o novo na mesma alteração'
    $null = Executar-Procedimento 'usp_UsuariosSalvar' @{
        ID = 0
        Nome = 'Vendedor de teste'
        Usuario = 'vendedor_teste'
        PerfilID = 3
        Ativo = $true
        Credencial = $credencial
    }
    $retorno = Executar-Procedimento 'usp_AutenticarUsuario' @{
        Usuario = 'vendedor_teste'
        Prova = ('B'*64)
    }
    $script:identificadorSessao = [Guid]$retorno.Tables[0].Rows[0].Token
    $filtros.Pagina = 1
    $filtros.Tipo = 'AUDITORIA'
    Confirmar-Recusa 'usp_ConsultaOperacional' $filtros 50201
    Confirmar-Recusa 'usp_FinalizarVenda' $original 50701
    Confirmar-Recusa 'usp_ReconciliarVenda' @{
        Chave = $chave
    } 50701
    $estrutura = Consultar-Arquivo '..\diagnostico\ConferirEstrutura.sql'
    $objetos = $estrutura.Tables[2]
    Verificar-Resultado (
        $estrutura.Tables[0].Rows[0].BancoAtual -eq $banco -and
        $objetos.Select("Objeto = 'HistoricoMigracoes' AND Tipo = 'USER_TABLE'").Count -eq 1 -and
        $objetos.Select("Objeto = 'usp_ReconciliarVenda' AND Tipo = 'SQL_STORED_PROCEDURE'").Count -eq 1
    ) 'Diagnóstico identifica o banco temporário e os objetos da versão 007'

    # Só a venda de serviço continua válida depois do cancelamento.
    Verificar-VendasPorPeriodo -quantidade 1 -valor 15 -produtos 0
    $sql = Get-Content (Join-Path $PSScriptRoot '..\diagnostico\Conciliar.sql') -Raw -Encoding UTF8
    Verificar-Resultado ($null -eq (Obter-ValorSql $sql)) 'Conciliação após venda e cancelamento'
    Confirmar-Recusa 'usp_CategoriasSalvar' @{
        ID = 0
        Nome = 'Não permitido'
    } 50201
    Confirmar-Recusa 'usp_EstoqueMovimentar' @{
        ProdutoID = $produto
        Tipo = 'E'
        Quantidade = 1
        Motivo = 'Não permitido'
    } 50201
    $null = Executar-Procedimento 'usp_Sair' @{}
    Confirmar-Recusa 'usp_CategoriasListar' @{
        Busca = ''
        IncluirInativos = $true
    } 50200
    if ($MedirConsultas) {
        Executar-ComandoSql 'EXEC sys.sp_query_store_flush_db'
        # As medições do Query Store refletem apenas a carga gerada nesta base de testes.
        $medicao = Obter-ValorSql @"
SELECT STRING_AGG(CONVERT(nvarchar(max),CONCAT(nome,' | execucoes=',quantidade,' | leituras medias=',leituras,' | us medios=',duracao)),CHAR(10))
FROM (
    SELECT OBJECT_NAME(q.object_id) nome,SUM(r.count_executions) quantidade,
        CONVERT(int,SUM(r.avg_logical_io_reads*r.count_executions)/SUM(r.count_executions)) leituras,
        CONVERT(int,SUM(r.avg_duration*r.count_executions)/SUM(r.count_executions)) duracao
    FROM sys.query_store_query q
    JOIN sys.query_store_plan p ON p.query_id=q.query_id
    JOIN sys.query_store_runtime_stats r ON r.plan_id=p.plan_id
    JOIN sys.query_store_query_text t ON t.query_text_id=q.query_text_id
    WHERE q.object_id IN(OBJECT_ID('dbo.usp_ConsultaOperacional'),OBJECT_ID('dbo.usp_PainelDias'))
      AND (t.query_sql_text LIKE '%OFFSET%' OR t.query_sql_text LIKE '%vw_VendasFinalizadas%')
      AND r.execution_type=0
    GROUP BY q.object_id
) amostra
"@
        Write-Output "Query Store da base temporária $medicao"
    }
    Write-Output 'INTEGRAÇÃO SQL CONCLUÍDA. Dados exclusivamente no banco de validação.'
} finally {
    try {
        # A limpeza exige a confirmação de criação e a conferência do nome antes de remover o banco.
        if ($criado -and !$ConservarBanco) {
            if ($banco -notmatch '^SEV_TESTES_[a-f0-9]{32}$') {
                throw 'Nome inesperado: limpeza recusada.'
            }
            $conexaoBanco.ChangeDatabase('master')
            [System.Data.SqlClient.SqlConnection]::ClearAllPools()
            Executar-ComandoSql ("DROP DATABASE ["+$banco+"];")
            Write-Output 'Banco temporário removido.'
        }
    } finally {
        $conexaoBanco.Dispose()
    }
}
