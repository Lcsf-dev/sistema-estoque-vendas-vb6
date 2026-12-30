-- Executar após 006, dentro da transação do instalador ou atualizador.
IF OBJECT_ID('dbo.usp_PainelResumo') IS NULL OR OBJECT_ID('dbo.usp_RelatorioItens') IS NULL
    THROW 50700,N'Base 1.2 incompleta.',1;
-- O atualizador consulta a maior ordem registrada. ScriptSQL identifica a migração pelo número.
CREATE TABLE dbo.HistoricoMigracoes (
    Ordem INT PRIMARY KEY, ScriptSQL VARCHAR(80) UNIQUE NOT NULL,
    RegistradoEm DATETIME2 NOT NULL DEFAULT SYSDATETIME()
);
-- A data da linha de base representa a conferência, não a instalação original.
INSERT dbo.HistoricoMigracoes(Ordem,ScriptSQL) VALUES
    (1,'001'),(2,'003'),(3,'002'),(4,'004'),(5,'005'),(6,'006');
ALTER TABLE dbo.Vendas ADD ResumoOperacao BINARY(32) NULL;
-- Uma chave conciliada sem venda fica reservada para impedir que um envio tardio efetive a operação.
CREATE TABLE dbo.ChavesEncerradas (
    Chave UNIQUEIDENTIFIER PRIMARY KEY, UsuarioID INT NOT NULL REFERENCES dbo.Usuarios(UsuarioID),
    EncerradaEm DATETIME2 NOT NULL DEFAULT SYSDATETIME()
);
GO
-- A chave representa uma tentativa do PDV. A transação protege a decisão entre recuperar a venda
-- já confirmada e gerar uma nova com todos os seus lançamentos.
CREATE OR ALTER PROCEDURE dbo.usp_FinalizarVenda @Token UNIQUEIDENTIFIER,@CaixaID INT,@ClienteID INT=NULL,@Desconto DECIMAL(12,2)=0,@Chave UNIQUEIDENTIFIER,@Itens NVARCHAR(MAX),@Pagamentos NVARCHAR(MAX)
AS
BEGIN
 SET NOCOUNT ON; SET XACT_ABORT ON;
 DECLARE @U INT,@VendaID INT,@Subtotal DECIMAL(12,2),@Total DECIMAL(12,2),@Limite DECIMAL(5,2),@Permite BIT,@Operador INT,@Produto INT,@Necessario INT,@Saldo INT,@ResultadoBloqueio INT;
 EXEC dbo.usp_ValidarSessao @Token,'VENDA',@U OUTPUT;
 DECLARE @XmlItens XML=TRY_CONVERT(XML,@Itens),@XmlPagamentos XML=TRY_CONVERT(XML,@Pagamentos);
 IF @Chave IS NULL OR @XmlItens IS NULL OR @XmlPagamentos IS NULL THROW 50500,N'Venda incompleta.',1;
 DECLARE @I TABLE(Sequencia INT IDENTITY PRIMARY KEY,Tipo CHAR(1),ID INT,Qtd INT,Descricao NVARCHAR(150),Preco DECIMAL(12,2),Custo DECIMAL(12,2));
 INSERT @I(Tipo,ID,Qtd) SELECT n.value('@tipo','CHAR(1)'),n.value('@id','INT'),n.value('@qtd','INT') FROM @XmlItens.nodes('/itens/item') t(n);
 DECLARE @P TABLE(Forma VARCHAR(10),Valor DECIMAL(12,2),Recebido DECIMAL(12,2));
 INSERT @P SELECT n.value('@forma','VARCHAR(10)'),n.value('@valor','DECIMAL(12,2)'),n.value('@recebido','DECIMAL(12,2)') FROM @XmlPagamentos.nodes('/pagamentos/pagamento') t(n);
 IF NOT EXISTS(SELECT 1 FROM @I) OR EXISTS(SELECT 1 FROM @I WHERE Tipo NOT IN('P','S') OR ID<=0 OR Qtd<=0) THROW 50501,N'Itens inválidos.',1;
 IF EXISTS(SELECT 1 FROM @P WHERE Forma NOT IN('DINHEIRO','PIX','DEBITO','CREDITO') OR Valor<=0 OR Recebido<Valor OR (Forma<>'DINHEIRO' AND Recebido<>Valor)) THROW 50502,N'Pagamentos inválidos.',1;
 BEGIN TRY BEGIN TRANSACTION;
 -- Serializa a chave de operação, tornando a repetição da mesma requisição segura.
 DECLARE @Recurso NVARCHAR(255)=N'SEV_VENDA_'+CONVERT(NVARCHAR(36),@Chave);
 EXEC @ResultadoBloqueio=sys.sp_getapplock @Resource=@Recurso,@LockMode='Exclusive',@LockOwner='Transaction',@LockTimeout=15000;
 IF @ResultadoBloqueio<0 THROW 50503,N'Venda em processamento. Aguarde e consulte o histórico.',1;
 -- O XML é enviado pelo PDV em formato estável. Uma mudança de representação exige nova operação.
 IF @Desconto IS NULL OR @CaixaID IS NULL THROW 50701,N'Contexto inválido.',1;
 DECLARE @Resumo BINARY(32)=HASHBYTES('SHA2_256',CONCAT(
     CONVERT(NVARCHAR(MAX),@CaixaID),N'|',@ClienteID,N'|',@Desconto,N'|',DATALENGTH(@Itens),N'|',@Itens,@Pagamentos));
 IF EXISTS (SELECT 1 FROM dbo.ChavesEncerradas WHERE Chave=@Chave)
     THROW 50702,N'Tentativa encerrada. Consulte o histórico.',1;
 SELECT @VendaID=VendaID FROM dbo.Vendas WHERE ChaveOperacao=@Chave;
 -- Só o mesmo operador com o mesmo conteúdo pode recuperar o resultado sem repetir os lançamentos.
 IF @VendaID IS NOT NULL AND NOT EXISTS (
     SELECT 1 FROM dbo.Vendas WHERE VendaID=@VendaID AND UsuarioID=@U AND ResumoOperacao=@Resumo)
     THROW 50701,N'Operação incompatível. Confira o histórico.',1;
 IF @VendaID IS NOT NULL BEGIN COMMIT; SELECT @VendaID AS VendaID,NumeroVenda,TotalVenda FROM dbo.Vendas WHERE VendaID=@VendaID; RETURN; END;
 -- O bloqueio mantém o caixa aberto durante a validação e os lançamentos da venda.
 SELECT @Operador=UsuarioAberturaID FROM dbo.Caixas WITH(UPDLOCK,HOLDLOCK) WHERE CaixaID=@CaixaID AND Status='ABERTO';
 IF @Operador IS NULL THROW 50504,N'Abra o caixa antes de vender.',1;
 IF @Operador<>@U EXEC dbo.usp_ValidarSessao @Token,'CADASTRO',@U OUTPUT;
 IF @ClienteID IS NOT NULL AND NOT EXISTS(SELECT 1 FROM dbo.Clientes WITH(HOLDLOCK) WHERE ClienteID=@ClienteID AND Ativo=1) THROW 50505,N'Cliente inativo ou inexistente.',1;
 SELECT @Permite=PermitirEstoqueNegativo FROM dbo.Configuracoes WITH(HOLDLOCK) WHERE ConfiguracaoID=1;
 -- Bloqueia produtos sempre em ordem crescente para reduzir deadlocks.
 DECLARE produtos CURSOR LOCAL FAST_FORWARD FOR SELECT ID,SUM(Qtd) FROM @I WHERE Tipo='P' GROUP BY ID ORDER BY ID;
 OPEN produtos; FETCH NEXT FROM produtos INTO @Produto,@Necessario;
 WHILE @@FETCH_STATUS=0
 BEGIN
  SET @Saldo=NULL;
  SELECT @Saldo=EstoqueAtual FROM dbo.Produtos WITH(UPDLOCK,HOLDLOCK) WHERE ProdutoID=@Produto AND Ativo=1;
  IF @Saldo IS NULL THROW 50506,N'Produto inativo ou inexistente.',1;
  IF @Saldo<@Necessario AND ISNULL(@Permite,0)=0 THROW 50507,N'Estoque insuficiente. A venda não foi gravada.',1;
  FETCH NEXT FROM produtos INTO @Produto,@Necessario;
 END;
 CLOSE produtos; DEALLOCATE produtos;
 -- Os valores comerciais vêm do cadastro no servidor para evitar preços manipulados no PDV.
 UPDATE i SET Descricao=p.Nome,Preco=p.PrecoVenda,Custo=p.PrecoCusto FROM @I i JOIN dbo.Produtos p ON p.ProdutoID=i.ID WHERE i.Tipo='P';
 UPDATE i SET Descricao=s.Nome,Preco=s.Preco FROM @I i JOIN dbo.Servicos s WITH(HOLDLOCK) ON s.ServicoID=i.ID AND s.Ativo=1 WHERE i.Tipo='S';
 IF EXISTS(SELECT 1 FROM @I WHERE Preco IS NULL) THROW 50508,N'Serviço inativo ou inexistente.',1;
 SELECT @Subtotal=SUM(CONVERT(DECIMAL(18,2),Qtd)*Preco) FROM @I;
 SELECT @Limite=p.PercentualMaximoDesconto FROM dbo.Usuarios u JOIN dbo.Perfis p ON p.PerfilID=u.PerfilID WHERE u.UsuarioID=@U;
 IF @Desconto IS NULL OR @Desconto<0 OR @Desconto>@Subtotal OR @Desconto*100>@Subtotal*@Limite THROW 50509,N'Desconto inválido ou acima da permissão do perfil.',1;
 SET @Total=@Subtotal-@Desconto;
 IF COALESCE((SELECT SUM(Valor) FROM @P),0)<>@Total THROW 50510,N'Pagamentos não conferem com o total. Confira os preços atuais.',1;
 INSERT dbo.Vendas(NumeroVenda,ClienteID,UsuarioID,CaixaID,SubTotal,Desconto,Status,ChaveOperacao,ResumoOperacao)
 VALUES(LEFT(REPLACE(CONVERT(VARCHAR(36),@Chave),'-',''),20),@ClienteID,@U,@CaixaID,@Subtotal,@Desconto,'ABERTA',@Chave,@Resumo);
 SET @VendaID=CONVERT(INT,SCOPE_IDENTITY());
 UPDATE dbo.Vendas SET NumeroVenda='V'+CONVERT(VARCHAR(19),@VendaID) WHERE VendaID=@VendaID;
 INSERT dbo.ItensVenda(VendaID,TipoItem,ProdutoID,ServicoID,DescricaoItem,Quantidade,PrecoUnitario,CustoUnitario)
 SELECT @VendaID,Tipo,CASE WHEN Tipo='P' THEN ID END,CASE WHEN Tipo='S' THEN ID END,Descricao,Qtd,Preco,Custo FROM @I;
 INSERT dbo.PagamentosVenda(VendaID,FormaPagamento,Valor,ValorRecebido) SELECT @VendaID,Forma,Valor,Recebido FROM @P;
 -- A baixa considera a quantidade total por produto, mesmo que ele apareça em várias linhas.
 UPDATE p SET EstoqueAtual=p.EstoqueAtual-i.Qtd FROM dbo.Produtos p JOIN(SELECT ID,SUM(Qtd) Qtd FROM @I WHERE Tipo='P' GROUP BY ID)i ON i.ID=p.ProdutoID;
 INSERT dbo.MovimentacoesEstoque(ProdutoID,VendaID,UsuarioID,TipoMovimento,Quantidade,Motivo) SELECT ID,@VendaID,@U,'S',SUM(Qtd),N'Venda' FROM @I WHERE Tipo='P' GROUP BY ID;
 INSERT dbo.MovimentosCaixa(CaixaID,VendaID,UsuarioID,TipoMovimento,FormaPagamento,Valor,Descricao) SELECT @CaixaID,@VendaID,@U,'VENDA',Forma,SUM(Valor),N'Finalização da venda' FROM @P GROUP BY Forma;
 UPDATE dbo.Vendas SET Status='FINALIZADA' WHERE VendaID=@VendaID;
 INSERT dbo.Auditoria(UsuarioID,Acao,Entidade,RegistroID) VALUES(@U,N'Venda finalizada',N'Vendas',@VendaID);
 COMMIT;
 SELECT VendaID,NumeroVenda,TotalVenda FROM dbo.Vendas WHERE VendaID=@VendaID;
 END TRY BEGIN CATCH IF XACT_STATE()<>0 ROLLBACK; THROW; END CATCH;
END;
GO
-- Usa o mesmo bloqueio da finalização para resolver uma resposta perdida sem reenviar a cobrança.
-- Se a operação ainda estiver em curso, a decisão aguarda a liberação da chave ou falha por tempo limite.
CREATE OR ALTER PROCEDURE dbo.usp_ReconciliarVenda @Token UNIQUEIDENTIFIER, @Chave UNIQUEIDENTIFIER
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    DECLARE @U INT, @Resultado INT, @Numero VARCHAR(50), @Estado VARCHAR(30),
            @Recurso NVARCHAR(255)=N'SEV_VENDA_'+CONVERT(NVARCHAR(36),@Chave);
    EXEC dbo.usp_ValidarSessao @Token,'VENDA',@U OUTPUT;
    IF @Chave IS NULL THROW 50701,N'Chave inválida.',1;
    BEGIN TRANSACTION;
    EXEC @Resultado=sys.sp_getapplock @Resource=@Recurso,@LockMode='Exclusive',@LockOwner='Transaction',@LockTimeout=15000;
    IF @Resultado<0 THROW 50503,N'Venda em processamento. Aguarde.',1;
    IF EXISTS (SELECT 1 FROM dbo.Vendas WHERE ChaveOperacao=@Chave AND UsuarioID<>@U)
       OR EXISTS (SELECT 1 FROM dbo.ChavesEncerradas WHERE Chave=@Chave AND UsuarioID<>@U)
        THROW 50701,N'Operação incompatível.',1;
    SELECT @Numero=NumeroVenda,@Estado=Status FROM dbo.Vendas WHERE ChaveOperacao=@Chave AND UsuarioID=@U;
    -- Bloqueia inclusive um envio atrasado que ainda não adquiriu o applock.
    IF @Numero IS NULL AND NOT EXISTS (SELECT 1 FROM dbo.ChavesEncerradas WHERE Chave=@Chave)
        INSERT dbo.ChavesEncerradas(Chave,UsuarioID) VALUES(@Chave,@U);
    COMMIT;
    SELECT @Numero AS NumeroVenda,COALESCE(@Estado,'SEM REGISTRO') AS Situacao;
END;
GO
-- A data do último backup vem da auditoria. A consulta não verifica se o arquivo ainda existe.
CREATE OR ALTER PROCEDURE dbo.usp_Diagnostico @Token UNIQUEIDENTIFIER
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @U INT;
    EXEC dbo.usp_ValidarSessao @Token,'LEITURA',@U OUTPUT;
    SELECT MAX(Ordem) AS VersaoBanco,CONVERT(VARCHAR(50),SERVERPROPERTY('ProductVersion')) AS Servidor,
        (SELECT MAX(DataAcao) FROM dbo.Auditoria WHERE Acao=N'Backup criado e verificado') AS UltimoBackup
    FROM dbo.HistoricoMigracoes;
END;
GO
-- A série parte dos sete dias do calendário para manter no gráfico os dias sem vendas.
CREATE OR ALTER PROCEDURE dbo.usp_PainelDias @Token UNIQUEIDENTIFIER
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @U INT,@Hoje DATE=CONVERT(DATE,SYSDATETIME());
    EXEC dbo.usp_ValidarSessao @Token,'LEITURA',@U OUTPUT;
    SELECT DATEADD(DAY,-n,@Hoje) AS Dia, COALESCE(SUM(v.TotalVenda),0) AS Total
    FROM (VALUES (0),(1),(2),(3),(4),(5),(6)) d(n)
    LEFT JOIN dbo.vw_VendasFinalizadas v ON v.DataVenda>=DATEADD(DAY,-n,@Hoje)
        AND v.DataVenda<DATEADD(DAY,1-n,@Hoje)
    GROUP BY n ORDER BY n DESC;
END;
GO
-- O dinheiro esperado inclui o saldo inicial. Cada total eletrônico desconta os respectivos estornos.
CREATE OR ALTER PROCEDURE dbo.usp_CaixaResumo @Token UNIQUEIDENTIFIER,@CaixaID INT
AS BEGIN SET NOCOUNT ON; DECLARE @U INT; EXEC dbo.usp_ValidarSessao @Token,'LEITURA',@U OUTPUT;
 SELECT c.CaixaID,c.Status,c.SaldoInicial,c.SaldoInicial+COALESCE(SUM(CASE WHEN m.FormaPagamento='DINHEIRO' THEN CASE WHEN m.TipoMovimento IN('VENDA','SUPRIMENTO') THEN m.Valor ELSE -m.Valor END ELSE 0 END),0) AS DinheiroEsperado,
 COALESCE(SUM(CASE WHEN m.FormaPagamento<>'DINHEIRO' THEN CASE WHEN m.TipoMovimento='VENDA' THEN m.Valor WHEN m.TipoMovimento='ESTORNO' THEN -m.Valor ELSE 0 END ELSE 0 END),0) AS EletronicosLiquidos,
 COALESCE(SUM(CASE WHEN m.FormaPagamento='PIX' THEN
    CASE m.TipoMovimento WHEN 'VENDA' THEN m.Valor WHEN 'ESTORNO' THEN -m.Valor ELSE 0 END
    ELSE 0 END),0) AS PixLiquido,
 COALESCE(SUM(CASE WHEN m.FormaPagamento='DEBITO' THEN
    CASE m.TipoMovimento WHEN 'VENDA' THEN m.Valor WHEN 'ESTORNO' THEN -m.Valor ELSE 0 END
    ELSE 0 END),0) AS DebitoLiquido,
 COALESCE(SUM(CASE WHEN m.FormaPagamento='CREDITO' THEN
    CASE m.TipoMovimento WHEN 'VENDA' THEN m.Valor WHEN 'ESTORNO' THEN -m.Valor ELSE 0 END
    ELSE 0 END),0) AS CreditoLiquido
 FROM dbo.Caixas c LEFT JOIN dbo.MovimentosCaixa m ON m.CaixaID=c.CaixaID WHERE c.CaixaID=@CaixaID GROUP BY c.CaixaID,c.Status,c.SaldoInicial; END;
GO
-- As consultas de detalhe usam o identificador como critério de ordenação para paginar o histórico.
-- Os resumos consideram o período inteiro.
CREATE OR ALTER PROCEDURE dbo.usp_ConsultaOperacional @Token UNIQUEIDENTIFIER,@Tipo VARCHAR(30),@Inicio DATE,@Fim DATE,@ID INT=0,
    @Pagina INT=1, @Linhas INT=NULL
AS
BEGIN
 SET NOCOUNT ON; DECLARE @U INT; EXEC dbo.usp_ValidarSessao @Token,'LEITURA',@U OUTPUT;
 IF @Inicio IS NULL OR @Fim IS NULL OR @Fim<@Inicio THROW 50600,N'Período inválido.',1;
 -- Mantém a primeira página do contrato anterior. O painel solicita apenas cinco linhas.
 SET @Pagina=COALESCE(@Pagina,1);
 DECLARE @Tamanho INT=COALESCE(@Linhas,1000);
 IF @Pagina NOT BETWEEN 1 AND 2147483 OR @Tamanho NOT BETWEEN 1 AND 1000
     THROW 50602,N'Página inválida.',1;
 DECLARE @InicioPagina INT=(@Pagina-1)*@Tamanho;
 IF @Tipo='VENDAS' SELECT v.VendaID,v.NumeroVenda,v.DataVenda,u.Nome AS Vendedor,v.TotalVenda,v.Status FROM dbo.Vendas v JOIN dbo.Usuarios u ON u.UsuarioID=v.UsuarioID WHERE v.DataVenda>=@Inicio AND v.DataVenda<DATEADD(DAY,1,CONVERT(DATETIME2,@Fim))
     ORDER BY v.VendaID DESC OFFSET @InicioPagina ROWS FETCH NEXT @Tamanho ROWS ONLY;
 ELSE IF @Tipo='ITENS' SELECT TipoItem,DescricaoItem,Quantidade,PrecoUnitario,SubTotal FROM dbo.ItensVenda WHERE VendaID=@ID;
 ELSE IF @Tipo='PAGAMENTOS' SELECT FormaPagamento,Valor,ValorRecebido,Troco FROM dbo.PagamentosVenda WHERE VendaID=@ID;
 ELSE IF @Tipo='ESTOQUE' SELECT m.MovimentacaoID,p.Nome,m.TipoMovimento,m.Quantidade,m.Motivo,m.DataMovimento FROM dbo.MovimentacoesEstoque m JOIN dbo.Produtos p ON p.ProdutoID=m.ProdutoID WHERE m.DataMovimento>=@Inicio AND m.DataMovimento<DATEADD(DAY,1,CONVERT(DATETIME2,@Fim))
     ORDER BY m.MovimentacaoID DESC OFFSET @InicioPagina ROWS FETCH NEXT @Tamanho ROWS ONLY;
 ELSE IF @Tipo='MINIMO' SELECT TOP(COALESCE(@Linhas,2147483647)) ProdutoID,Nome,EstoqueAtual,EstoqueMinimo FROM dbo.Produtos WHERE Ativo=1 AND EstoqueAtual<=EstoqueMinimo ORDER BY Nome,ProdutoID;
 ELSE IF @Tipo='CAIXA' SELECT CaixaID,TipoMovimento,FormaPagamento,Valor,Descricao,DataMovimento FROM dbo.MovimentosCaixa WHERE DataMovimento>=@Inicio AND DataMovimento<DATEADD(DAY,1,CONVERT(DATETIME2,@Fim))
     ORDER BY MovimentoID DESC OFFSET @InicioPagina ROWS FETCH NEXT @Tamanho ROWS ONLY;
 ELSE IF @Tipo='AUDITORIA' BEGIN EXEC dbo.usp_ValidarSessao @Token,'CADASTRO',@U OUTPUT; SELECT AuditoriaID,UsuarioID,Acao,Entidade,RegistroID,Detalhes,DataAcao FROM dbo.Auditoria WHERE DataAcao>=@Inicio AND DataAcao<DATEADD(DAY,1,CONVERT(DATETIME2,@Fim))
     ORDER BY AuditoriaID DESC OFFSET @InicioPagina ROWS FETCH NEXT @Tamanho ROWS ONLY; END
 ELSE IF @Tipo='VENDEDOR' SELECT u.Nome,COUNT(*) AS Vendas,SUM(v.TotalVenda) AS Total FROM dbo.Vendas v JOIN dbo.Usuarios u ON u.UsuarioID=v.UsuarioID WHERE v.Status='FINALIZADA' AND v.DataVenda>=@Inicio AND v.DataVenda<DATEADD(DAY,1,CONVERT(DATETIME2,@Fim)) GROUP BY u.Nome,u.UsuarioID;
 ELSE IF @Tipo='RESUMO' SELECT COUNT(*) AS VendasFinalizadas,COALESCE(SUM(TotalVenda),0) AS Total,COALESCE(SUM(Desconto),0) AS Descontos FROM dbo.Vendas WHERE Status='FINALIZADA' AND DataVenda>=@Inicio AND DataVenda<DATEADD(DAY,1,CONVERT(DATETIME2,@Fim));
 ELSE THROW 50601,N'Consulta desconhecida.',1;
END;
GO
-- A aplicação recebe permissão para executar as rotinas previstas, sem concessão direta sobre as tabelas.
CREATE ROLE sev_operacao;
CREATE ROLE sev_backup;
GRANT EXECUTE ON dbo.usp_AbrirCaixa TO sev_operacao;
GRANT EXECUTE ON dbo.usp_AutenticarUsuario TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CaixaResumo TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CaixasListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CancelarVenda TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CategoriasListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CategoriasObter TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CategoriasSalvar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_CategoriasSituacao TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ClientesListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ClientesObter TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ClientesSalvar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ClientesSituacao TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ConfiguracoesObter TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ConfiguracoesSalvar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ConsultaOperacional TO sev_operacao;
GRANT EXECUTE ON dbo.usp_Diagnostico TO sev_operacao;
GRANT EXECUTE ON dbo.usp_EstoqueMovimentar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_FecharCaixa TO sev_operacao;
GRANT EXECUTE ON dbo.usp_FinalizarVenda TO sev_operacao;
GRANT EXECUTE ON dbo.usp_FornecedoresListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_FornecedoresObter TO sev_operacao;
GRANT EXECUTE ON dbo.usp_FornecedoresSalvar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_FornecedoresSituacao TO sev_operacao;
GRANT EXECUTE ON dbo.usp_LoginPreparar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_LoginSalt TO sev_operacao;
GRANT EXECUTE ON dbo.usp_MovimentarCaixa TO sev_operacao;
GRANT EXECUTE ON dbo.usp_PainelDias TO sev_operacao;
GRANT EXECUTE ON dbo.usp_PainelResumo TO sev_operacao;
GRANT EXECUTE ON dbo.usp_PerfisListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_PrimeiroAdministrador TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ProdutosListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ProdutosObter TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ProdutosSalvar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ProdutosSituacao TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ReconciliarVenda TO sev_operacao;
GRANT EXECUTE ON dbo.usp_RelatorioItens TO sev_operacao;
GRANT EXECUTE ON dbo.usp_Sair TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ServicoInserir TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ServicosAtualizar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ServicosListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ServicosObter TO sev_operacao;
GRANT EXECUTE ON dbo.usp_ServicosSituacao TO sev_operacao;
GRANT EXECUTE ON dbo.usp_TerminaisListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_UsuariosListar TO sev_operacao;
GRANT EXECUTE ON dbo.usp_UsuariosSalvar TO sev_operacao;
-- A execução de backups exige uma concessão separada das operações de balcão.
GRANT EXECUTE ON dbo.usp_BackupCriar TO sev_backup;
GO
-- O registro final participa da transação do instalador ou atualizador.
INSERT dbo.HistoricoMigracoes(Ordem,ScriptSQL) VALUES(7,'007');
GO
