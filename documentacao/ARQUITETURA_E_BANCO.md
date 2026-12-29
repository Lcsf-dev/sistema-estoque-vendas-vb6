# Arquitetura e banco de dados

[Início](../README.md) · [Mapa de criação](#mapa) · [DER](#der) · [Dicionário](#dicionario) · [Inventário](#inventario)

```mermaid
flowchart LR
    UI[Formulários VB6] --> Visual[modInterface: tema e posicionamento]
    UI --> Controles[modControles: listas e estado da edição]
    Controles --> Dados
    UI --> Dados[modDados e modServicos: ADO]
    UI --> Acesso[modSeguranca: credenciais e sessão]
    Dados --> Conexao[modConexao: autenticação Windows]
    Conexao --> SP[Stored procedures parametrizadas]
    SP --> SQL[(SQL Server Express)]
    SQL --> Regras[Constraints, índices e triggers]
```

A interface coleta dados e apresenta resultados. O banco valida sessão, perfil e regras operacionais. As procedures calculam os preços a partir dos cadastros. Valores enviados pela tela não substituem essa validação. Os recordsets de consulta são devolvidos desconectados pelo módulo ADO.

## Camadas

1. Formulários VB6 coletam e validam entradas, chamam os módulos e exibem resultados. [modControles](../codigo-fonte/modulos/modControles.bas) guarda a lógica comum das listas e da detecção de alterações. Quando o usuário recusa o descarte, `RestaurarSelecao` reposiciona a lista pelo código do registro e bloqueia o evento `Click` durante a troca.
2. `modDados.Consultar` executa procedures com parâmetros ADO e devolve recordsets desconectados. O módulo ajusta GUIDs e o tamanho de NVARCHAR(MAX) para o driver OLE DB 19. A inclusão de serviço usa [modServicos](../codigo-fonte/modulos/modServicos.bas) para definir precisão e escala do preço e ler o parâmetro de saída `@ServicoID`. O backup também usa comando próprio, com tempo limite de 600 segundos e caminho de saída em `@ArquivoBackup`.
3. `modSeguranca` deriva senhas com PBKDF2-HMAC-SHA256, 600 mil iterações, salt aleatório de 16 bytes e saída de 32 bytes. Utiliza a API BCrypt do Windows. A entrada da senha é UTF-16LE. O formato salvo é `saltHex:hashHex`.
4. SQL Server valida sessão/perfil, regras de negócio, constraints e transações. O preço enviado pela tela não determina o valor gravado: a procedure obtém o preço atual do cadastro.

Autenticação gera um token de sessão com validade de 12 horas. Cinco falhas de autenticação bloqueiam temporariamente o usuário por cinco minutos. Fechar o aplicativo remove sua sessão. O token é mantido apenas em memória. A conexão local usa autenticação Windows e criptografia obrigatória com confiança no certificado local, conforme a configuração existente.

## Regras centrais

- Produto movimenta estoque. Serviço não. Valores e descrições dos itens são copiados para preservar o histórico.
- Finalizar venda, registrar pagamento, baixar estoque e movimentar caixa formam uma única transação.
- Produtos são bloqueados em ordem de código. Uma unidade não pode ser vendida duas vezes se estoque negativo estiver desabilitado.
- O PDV preserva o GUID em `%LOCALAPPDATA%\SEV` antes da chamada ADO. Mantém uma trava por usuário do aplicativo no perfil Windows e confere servidor e banco ao reabrir.
- A finalização compara usuário e resumo do caixa, cliente, desconto e XML sob `sp_getapplock`. A consulta de recuperação toma a mesma trava e encerra chaves sem registro. O carrinho não é persistido.
- `modConexao` valida `sev.ini` e centraliza o log técnico. `modInterface` organiza as telas. Recursos `.frx` acompanham os formulários e devem ser versionados juntos.
- Pagamentos precisam somar exatamente o total. Troco só existe em dinheiro. Valores financeiros usam DECIMAL(12,2) no SQL e Currency no VB6.
- Cancelamento não exclui a venda. Altera status e cria movimentos inversos. Não pode ser repetido.
- Sangria e estorno em dinheiro respeitam o saldo disponível.
- Fechamento calcula dinheiro esperado, dinheiro contado e diferença. PIX e cartões são contabilizados separadamente do numerário.
- Cadastros usam rowversion para impedir que uma edição antiga sobrescreva uma nova.
- Auditoria de cadastros usa triggers na mesma transação. Operações de caixa/venda/usuário têm auditoria nas procedures.

## Decisões técnicas

### 1. Regras operacionais no SQL Server

As [procedures de operação](../banco-de-dados/migracoes/003_Operacoes.sql) concentram validação e persistência. Isso permite confirmar ou desfazer conjuntamente venda, pagamentos e movimentos, enquanto os formulários cuidam da interação. O compromisso é acoplar parte relevante do domínio ao SQL Server. Mudanças de comportamento exigem evolução coordenada do VB6 e do T-SQL.

### 2. Atomicidade, repetição e concorrência são problemas diferentes

`usp_FinalizarVenda` abre uma transação com `XACT_ABORT` e tratamento TRY/CATCH. Uma falha de regra ou persistência desfaz os efeitos transacionais. Isso não garante que uma resposta chegue ao cliente após o commit.

Para uma tentativa cujo resultado ficou incerto, a interface conserva a chave de operação. A procedure usa `sp_getapplock` associado à transação e procura a venda existente antes de inserir. A chave deve ser reutilizada para a mesma tentativa. Não é uma autorização para editar o carrinho e reenviar outra venda com o mesmo identificador.

Bloqueios de atualização e retenção protegem verificações de saldo. Os produtos são obtidos em ordem crescente de código para reduzir o risco de deadlocks, não para afirmar que todo deadlock é impossível. Isso é separado da concorrência otimista dos cadastros, que usa `rowversion` para rejeitar edições baseadas em uma versão antiga.

### 3. Preservar fatos comerciais

Itens guardam descrição, preço e custo da venda. Alterar o cadastro posteriormente não reescreve o histórico. Serviços integram o total, mas não geram baixa de estoque. Cancelamentos mudam o estado da venda e registram movimentos inversos. A justificativa permanece auditável.

Dinheiro, PIX e cartões são discriminados para que pagamentos eletrônicos não aumentem o dinheiro físico esperado no caixa. O troco é permitido apenas em dinheiro. O registro de estorno no sistema não realiza devolução bancária automática.

### 4. Relatórios com cardinalidade explícita

Uma venda pode ter vários itens e vários pagamentos. Somar depois de juntar essas duas coleções diretamente pode multiplicar valores. A [consulta por período](../banco-de-dados/consultas/VendasPorPeriodo.sql) mantém consultas separadas para totais de vendas e totais de itens, sem juntar pagamentos aos itens. O exemplo demonstra a decisão de modelagem da consulta, sem alegar medição de desempenho.

### 5. Acesso e limites de segurança

[modSeguranca](../codigo-fonte/modulos/modSeguranca.bas) usa PBKDF2-HMAC-SHA256, salt aleatório e 600 mil iterações. A senha é codificada em UTF-16LE para essa implementação. As procedures validam sessão e perfil. Ocultar ou desabilitar um botão não é a única barreira de autorização.

A conexão usa a identidade Windows. Uma pessoa com privilégios administrativos no SQL Server pode acessar os dados diretamente, independentemente do perfil do aplicativo. `Trust Server Certificate=True` facilita a conexão local, mas não valida a cadeia do certificado do servidor. Uma implantação compartilhada exige desenho de permissões mínimas, certificados e distribuição do aplicativo. Não é apresentada como pronta para esse cenário.

### 6. Evoluir a interface preservando os eventos

[modInterface](../codigo-fonte/modulos/modInterface.bas) aplica tema, tipografia e posicionamento nos formulários existentes. Painel, PDV e cadastros têm disposições próprias. Telas auxiliares usam uma organização comum. Os atalhos chamam os eventos já existentes e respeitam controles habilitados. O uso de controles nativos evita adicionar uma biblioteca visual paga, mas mantém limitações de aparência e de DPI do VB6.

### 7. Reprodutibilidade com escopo explícito

O instalador recusa um destino existente. O script de testes utiliza um banco temporário com identificador único e dados fictícios. O projeto versiona definições de esquema e de módulos, não um snapshot de dados reais. Os testes são manuais e locais. Não há pipeline CI, benchmark ou validação de recuperação após queda de energia.

## Continuidade do projeto

Foram preservados `modConexao.AbrirConexao`, `modServicos.InserirServico`, o formulário principal e o formulário de serviços. O cadastro de serviços ganhou pesquisa, edição e inativação. A procedure original `usp_ServicoInserir` mantém nome e parâmetros existentes e recebe um parâmetro adicional de sessão. O histórico do Git preserva a implementação anterior.

<a id="mapa"></a>

## 🗄️ Mapa de criação

Os procedimentos, gatilhos e visões são definidos nas próprias migrações. A migração 004 é a fonte de `usp_ServicoInserir`. A ordem de execução respeita as dependências entre sessões e cadastros.

A pasta `migracoes/` reúne a estrutura inicial (`001`) e as alterações `002` a `007`. Preserve os números publicados e siga a ordem da tabela. O [instalador SQLCMD](../banco-de-dados/InstalarBanco.sql) apenas chama esses arquivos. Reserve os prefixos numéricos para scripts com ordem de execução, dependência ou versão obrigatória. Consultas, diagnósticos e testes independentes usam nomes descritivos sem numeração.

### Ordem de instalação

| Ordem | Arquivo | Responsabilidade |
|---|---|---|
| 1 | [001_EstruturaInicial.sql](../banco-de-dados/migracoes/001_EstruturaInicial.sql) | CREATE DATABASE, 16 tabelas iniciais, chaves, constraints, índices e registros de configuração |
| 2 | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) | Tabela de sessões e procedures de autenticação, estoque, caixa e venda |
| 3 | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) | Evolução de cadastros, rowversion e procedures de manutenção |
| 4 | [004_IntegrarServicoExistente.sql](../banco-de-dados/migracoes/004_IntegrarServicoExistente.sql) | Procedure de serviço compatível com a sessão autenticada |
| 5 | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) | Cinco triggers de auditoria |
| 6 | [006_PainelRelatorios.sql](../banco-de-dados/migracoes/006_PainelRelatorios.sql) | View de vendas finalizadas e procedures de indicadores/relatórios |
| 7 | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) | Histórico, reconciliação, painel, caixa, paginação e funções SQL |

**003 antecede 002 por dependência de sessão**, não por ordenação numérica. Prefira o [instalador PowerShell](../banco-de-dados/Instalar-Banco.ps1), que codifica essa sequência. A estrutura possui sua própria transação. As migrações seguintes são agrupadas em outra transação. A criação do banco não é desfeita automaticamente caso uma etapa falhe.

### As 19 tabelas

| Domínio | Tabelas | Finalidade |
|---|---|---|
| Acesso | Perfis, Usuarios, SessoesAplicacao | Permissões, credenciais derivadas e sessão temporária |
| Cadastros | Clientes, Categorias, Fornecedores, Produtos, Servicos | Entidades comerciais e atributos atuais |
| Caixa | TerminaisCaixa, Caixas, MovimentosCaixa | Terminal, ciclos de abertura/fechamento e movimentações |
| Venda | Vendas, ItensVenda, PagamentosVenda | Cabeçalho, composição e distribuição financeira |
| Estoque | MovimentacoesEstoque | Histórico das entradas e saídas por produto |
| Administração | Configuracoes, Auditoria | Preferências operacionais e rastreabilidade |
| Sustentação | HistoricoMigracoes, ChavesEncerradas | Versões e bloqueio de envios atrasados |

A estrutura inicial cria 16 tabelas. A 003 inclui sessões e a 007 acrescenta duas tabelas de controle. Veja os campos no [dicionário](#dicionario), os vínculos no [DER](#der) e as definições completas no SQL, sem depender de capturas de tela do SSMS.

### Integridade e índices

- PKs identificam as entidades; FKs preservam as referências entre cadastros e operações.
- CHECKs delimitam estados, valores e a associação de um item a produto ou serviço.
- Colunas calculadas representam totais e troco conforme as expressões do esquema.
- Índices únicos e filtrados protegem regras específicas, além das validações nas procedures.
- Os índices da estrutura devem ser avaliados com planos de execução e volume real antes de qualquer promessa de desempenho.

O [diagnóstico somente leitura](../banco-de-dados/diagnostico/ConferirEstrutura.sql) lista objetos, CHECKs, FKs e índices. Ele não instala nem corrige estruturas.

### Dados iniciais e dados de operação

A instalação insere **três perfis, um terminal de caixa e uma configuração**. Não cadastra clientes, produtos, vendas ou usuário administrador. O administrador é criado no primeiro acesso com credencial própria. As dados fictícios ficam restritas ao banco temporário de testes.

### Atualização de uma base existente

A migração 007 cria `HistoricoMigracoes` e `ChavesEncerradas` após as 17 tabelas anteriores. Amplia `Vendas` e separa as funções `sev_operacao` e `sev_backup`. Para passar de 006 a 007, siga o [guia de atualização](MANUTENCAO_E_TESTES.md#atualizacao). A ordem da linha de base é 001, 003, 002, 004, 005, 006.

<a id="der"></a>

## Diagrama entidade-relacionamento

```mermaid
erDiagram
    Usuarios ||--o{ ChavesEncerradas : reconcilia
    HistoricoMigracoes {
        int Ordem PK
        varchar ScriptSQL UK
        datetime2 RegistradoEm
    }
    Perfis ||--o{ Usuarios : define
    Usuarios ||--o{ SessoesAplicacao : possui
    Usuarios ||--o{ Vendas : realiza
    Clientes o|--o{ Vendas : identifica
    Categorias o|--o{ Produtos : classifica
    Fornecedores o|--o{ Produtos : fornece
    TerminaisCaixa ||--o{ Caixas : recebe
    Usuarios ||--o{ Caixas : abre_fecha
    Caixas ||--o{ Vendas : registra
    Vendas ||--|{ ItensVenda : contem
    Produtos o|--o{ ItensVenda : produto
    Servicos o|--o{ ItensVenda : servico
    Vendas ||--o{ PagamentosVenda : recebe
    Produtos ||--o{ MovimentacoesEstoque : movimenta
    Vendas o|--o{ MovimentacoesEstoque : origina
    Caixas ||--o{ MovimentosCaixa : movimenta
    Vendas o|--o{ MovimentosCaixa : origina
    Usuarios o|--o{ Auditoria : executa
```

`ItensVenda.TipoItem` distingue P (produto) de S (serviço). Cada linha aponta para exatamente um produto ou serviço, conforme as constraints da estrutura existente. Preço, custo e descrição do item vendido representam a data da venda. Configuracoes é um registro único com código 1. Não há exclusão de cadastros pela interface. A inativação mantém os relacionamentos históricos.

<a id="dicionario"></a>

## Dicionário de dados

Metadados da base de validação com complemento da migração 007 conforme o DDL.

### Complemento 007

| Tabela | Campos | Uso |
|---|---|---|
| HistoricoMigracoes | Ordem int PK, ScriptSQL varchar(80) único, RegistradoEm datetime2 | Ordem de dependência e data de reconhecimento da versão |
| ChavesEncerradas | Chave uniqueidentifier PK, UsuarioID int FK, EncerradaEm datetime2 | Bloqueio de tentativas sem venda após reconciliação |
| Vendas | ResumoOperacao binary(32) nulo | Resumo do pedido para comparar repetições. Vendas legadas permanecem com NULL |

### Auditoria

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| AuditoriaID | bigint | Não | Identificador automático |
| UsuarioID | int | Sim |  |
| Acao | nvarchar(100) | Não |  |
| Entidade | nvarchar(100) | Sim |  |
| RegistroID | bigint | Sim |  |
| Detalhes | nvarchar(MAX) | Sim |  |
| DataAcao | datetime2 | Não |  |

### Caixas

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| CaixaID | int | Não | Identificador automático |
| TerminalCaixaID | int | Não |  |
| UsuarioAberturaID | int | Não |  |
| UsuarioFechamentoID | int | Sim |  |
| DataAbertura | datetime2 | Não |  |
| DataFechamento | datetime2 | Sim |  |
| SaldoInicial | decimal(12,2) | Não |  |
| SaldoEsperadoFechamento | decimal(12,2) | Sim |  |
| SaldoConferidoFechamento | decimal(12,2) | Sim |  |
| Status | varchar(10) | Não |  |

### Categorias

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| CategoriaID | int | Não | Identificador automático |
| Nome | nvarchar(100) | Não |  |
| Ativo | bit | Não |  |
| Versao | timestamp | Não | Controle de edição simultânea |

### Clientes

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| ClienteID | int | Não | Identificador automático |
| Nome | nvarchar(100) | Não |  |
| CPF_CNPJ | varchar(20) | Sim |  |
| Telefone | varchar(20) | Sim |  |
| Email | nvarchar(254) | Sim |  |
| Endereco | nvarchar(250) | Sim |  |
| DataCadastro | datetime2 | Não |  |
| Ativo | bit | Não |  |
| Versao | timestamp | Não | Controle de edição simultânea |

### Configuracoes

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| ConfiguracaoID | int | Não |  |
| NomeEstabelecimento | nvarchar(150) | Não |  |
| PermitirEstoqueNegativo | bit | Não |  |
| PastaBackup | nvarchar(500) | Sim |  |

### Fornecedores

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| FornecedorID | int | Não | Identificador automático |
| NomeRazao | nvarchar(150) | Não |  |
| CNPJ | varchar(20) | Sim |  |
| Telefone | varchar(20) | Sim |  |
| Email | nvarchar(254) | Sim |  |
| Ativo | bit | Não |  |
| Versao | timestamp | Não | Controle de edição simultânea |

### ItensVenda

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| ItemVendaID | int | Não | Identificador automático |
| VendaID | int | Não |  |
| TipoItem | char(1) | Não |  |
| ProdutoID | int | Sim |  |
| ServicoID | int | Sim |  |
| DescricaoItem | nvarchar(150) | Não |  |
| Quantidade | int | Não |  |
| PrecoUnitario | decimal(12,2) | Não |  |
| CustoUnitario | decimal(12,2) | Sim |  |
| SubTotal | decimal(12,2) | Sim | Calculado pelo banco |

### MovimentacoesEstoque

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| MovimentacaoID | int | Não | Identificador automático |
| ProdutoID | int | Não |  |
| VendaID | int | Sim |  |
| UsuarioID | int | Não |  |
| TipoMovimento | char(1) | Não |  |
| Quantidade | int | Não |  |
| Motivo | nvarchar(250) | Não |  |
| DataMovimento | datetime2 | Não |  |

### MovimentosCaixa

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| MovimentoID | int | Não | Identificador automático |
| CaixaID | int | Não |  |
| VendaID | int | Sim |  |
| UsuarioID | int | Não |  |
| TipoMovimento | varchar(12) | Não |  |
| FormaPagamento | varchar(10) | Não |  |
| Valor | decimal(12,2) | Não |  |
| Descricao | nvarchar(250) | Sim |  |
| DataMovimento | datetime2 | Não |  |

### PagamentosVenda

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| PagamentoID | int | Não | Identificador automático |
| VendaID | int | Não |  |
| FormaPagamento | varchar(10) | Não |  |
| Valor | decimal(12,2) | Não |  |
| ValorRecebido | decimal(12,2) | Não |  |
| Troco | decimal(12,2) | Sim | Calculado pelo banco |

### Movimentar o caixa

Para acrescentar dinheiro, escolha **Suprimento**. Para retirar, escolha **Sangria**. Informe valor e motivo, confirme o lançamento e atualize o resumo. Confira o dinheiro físico separadamente de PIX e cartões. No fechamento, informe a quantia contada e investigue diferenças antes de encerrar o turno.

## Perfis

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| PerfilID | int | Não | Identificador automático |
| Nome | nvarchar(50) | Não |  |
| PercentualMaximoDesconto | decimal(5,2) | Não |  |
| PodeCancelarVenda | bit | Não |  |
| PodeAjustarEstoque | bit | Não |  |
| Ativo | bit | Não |  |

### Produtos

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| ProdutoID | int | Não | Identificador automático |
| CodigoBarras | varchar(50) | Sim |  |
| Nome | nvarchar(150) | Não |  |
| CategoriaID | int | Sim |  |
| FornecedorID | int | Sim |  |
| PrecoCusto | decimal(12,2) | Não |  |
| PrecoVenda | decimal(12,2) | Não |  |
| EstoqueAtual | int | Não |  |
| EstoqueMinimo | int | Não |  |
| Ativo | bit | Não |  |
| Versao | timestamp | Não | Controle de edição simultânea |

### Servicos

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| ServicoID | int | Não | Identificador automático |
| Nome | nvarchar(150) | Não |  |
| Descricao | nvarchar(500) | Sim |  |
| Preco | decimal(12,2) | Não |  |
| DuracaoEstimadaMinutos | int | Sim |  |
| Ativo | bit | Não |  |
| DataCadastro | datetime2 | Não |  |
| Versao | timestamp | Não | Controle de edição simultânea |

### SessoesAplicacao

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| Token | uniqueidentifier | Não |  |
| UsuarioID | int | Não |  |
| ExpiraEm | datetime2 | Não |  |

### TerminaisCaixa

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| TerminalCaixaID | int | Não | Identificador automático |
| Nome | nvarchar(100) | Não |  |
| Ativo | bit | Não |  |

### Usuarios

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| UsuarioID | int | Não | Identificador automático |
| Nome | nvarchar(100) | Não |  |
| Usuario | nvarchar(50) | Não |  |
| SenhaHashCodificada | varchar(512) | Não | Salt e derivação PBKDF2. Não é senha em texto puro |
| PerfilID | int | Não |  |
| Ativo | bit | Não |  |
| DataCadastro | datetime2 | Não |  |
| TentativasLogin | int | Não |  |
| BloqueadoAte | datetime2 | Sim |  |

### Vendas

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| VendaID | int | Não | Identificador automático |
| NumeroVenda | varchar(20) | Não |  |
| ClienteID | int | Sim |  |
| UsuarioID | int | Não |  |
| CaixaID | int | Não |  |
| DataVenda | datetime2 | Não |  |
| SubTotal | decimal(12,2) | Não |  |
| Desconto | decimal(12,2) | Não |  |
| TotalVenda | decimal(12,2) | Sim | Calculado pelo banco |
| Status | varchar(12) | Não |  |
| UsuarioCancelamentoID | int | Sim |  |
| DataCancelamento | datetime2 | Sim |  |
| MotivoCancelamento | nvarchar(250) | Sim |  |
| ChaveOperacao | uniqueidentifier | Sim |  |

<a id="inventario"></a>

## Inventário SQL

Inventário pelos fontes até 007 com **48 procedures, 5 triggers e 1 view**. Todas têm fonte correspondente. Não contém exportação de dados.

| Objeto | Tipo | Fonte |
|---|---|---|
| `dbo.usp_AbrirCaixa` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_AutenticarUsuario` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_BackupCriar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_CaixaResumo` | P | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) |
| `dbo.usp_CaixasListar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_CancelarVenda` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_CategoriasListar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_CategoriasObter` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_CategoriasSalvar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_CategoriasSituacao` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ClientesListar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ClientesObter` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ClientesSalvar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ClientesSituacao` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ConfiguracoesObter` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_ConfiguracoesSalvar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_ConsultaOperacional` | P | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) |
| `dbo.usp_EstoqueMovimentar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_FecharCaixa` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_Diagnostico` | P | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) |
| `dbo.usp_FinalizarVenda` | P | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) |
| `dbo.usp_PainelDias` | P | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) |
| `dbo.usp_ReconciliarVenda` | P | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) |
| `dbo.usp_FornecedoresListar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_FornecedoresObter` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_FornecedoresSalvar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_FornecedoresSituacao` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_LoginPreparar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_LoginSalt` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_MovimentarCaixa` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_PainelResumo` | P | [006_PainelRelatorios.sql](../banco-de-dados/migracoes/006_PainelRelatorios.sql) |
| `dbo.usp_PerfisListar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_PrimeiroAdministrador` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_ProdutosListar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ProdutosObter` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ProdutosSalvar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ProdutosSituacao` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_RelatorioItens` | P | [006_PainelRelatorios.sql](../banco-de-dados/migracoes/006_PainelRelatorios.sql) |
| `dbo.usp_Sair` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_ServicoInserir` | P | [004_IntegrarServicoExistente.sql](../banco-de-dados/migracoes/004_IntegrarServicoExistente.sql) |
| `dbo.usp_ServicosAtualizar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ServicosListar` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ServicosObter` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_ServicosSituacao` | P | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) |
| `dbo.usp_TerminaisListar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_UsuariosListar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_UsuariosSalvar` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.usp_ValidarSessao` | P | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) |
| `dbo.trg_Categorias_Auditoria` | TR | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) |
| `dbo.trg_Clientes_Auditoria` | TR | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) |
| `dbo.trg_Fornecedores_Auditoria` | TR | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) |
| `dbo.trg_Produtos_Auditoria` | TR | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) |
| `dbo.trg_Servicos_Auditoria` | TR | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) |
| `dbo.vw_VendasFinalizadas` | V | [006_PainelRelatorios.sql](../banco-de-dados/migracoes/006_PainelRelatorios.sql) |

Legenda: **P** = stored procedure; **TR** = trigger; **V** = view. As 19 tabelas e sua ordem de criação estão no [mapa de criação SQL](#mapa).

## Roteiro de demonstração

Use este roteiro para explicar decisões e demonstrar o código, sem afirmar experiência de operação em produção que não ocorreu.

1. **Problema de negócio:** produto e serviço participam da mesma venda, mas só produto possui estoque. Mostre as constraints de ItensVenda e o histórico de preço/custo.
2. **Atomicidade:** em `usp_FinalizarVenda`, explique BEGIN TRANSACTION, TRY/CATCH, XACT_ABORT e o rollback de todos os efeitos quando uma regra falha.
3. **Concorrência:** mostre o bloqueio dos produtos em ordem de código e a verificação de saldo dentro da transação. Diferencie isso do `rowversion`, usado na edição dos cadastros.
4. **Repetição de requisição:** mostre ChaveOperacao, índice único e `sp_getapplock`. Uma falha de conexão não deve provocar uma segunda venda ao repetir a mesma tentativa.
5. **Integridade:** explique PK, FK, CHECK, índices filtrados e inativação de cadastros. Diferencie uma constraint estrutural de uma regra operacional validada por procedure.
6. **Cancelamento:** a venda não é apagada. Estoque e caixa recebem movimentos inversos, e a auditoria mantém a justificativa.
7. **Financeiro:** DECIMAL/Currency evitam uso de ponto flutuante binário para dinheiro. O troco não aumenta a receita. Pagamentos eletrônicos não entram no dinheiro físico do fechamento.
8. **Auditoria:** triggers registram antes/depois dos cadastros na mesma transação. Procedures registram as operações sensíveis.
9. **Consultas:** mostre JOINs e agregações de vendas por período/vendedor. Não junte itens e pagamentos antes de somar, pois isso pode multiplicar valores.
10. **Testes:** execute o script de testes num banco descartável e explique uma rejeição esperada, como estoque insuficiente ou edição com rowversion antiga.

O [inventário](#inventario) contém links para os arquivos exatos. Não é necessário exportar dados reais para demonstrar nenhuma dessas decisões.

### Limitações a explicar

Os perfis internos não restringem um administrador do SQL Server. O projeto não integra emissão fiscal, pagamentos bancários ou ordem de serviço. As quantidades são inteiras, as listagens possuem limites documentados e a interface modernizada mantém controles nativos do VB6. Esses limites fazem parte do escopo atual.
