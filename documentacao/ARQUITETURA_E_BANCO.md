# 🗄️ Arquitetura e banco de dados · SEV 1.3

[Início](../README.md) · [Decisões](#decisoes) · [Criação](#mapa) · [DER](#der) · [Dicionário](#dicionario) · [Inventário SQL](#inventario)

## 🧩 Arquitetura do aplicativo

Os formulários coletam os dados e apresentam os resultados. O SQL Server verifica a sessão, consulta os preços vigentes e aplica as regras de negócio dentro das transações.

```mermaid
flowchart LR
    UI["Formulários VB6"] --> Visual["modInterface"]
    UI --> Controles["modControles"]
    UI --> Acesso["modSeguranca"]
    UI --> Dados["modDados e modServicos"]
    Controles --> Dados
    Dados --> Conexao["modConexao"]
    Conexao --> SP["Procedimentos parametrizados"]
    SP --> SQL[(SQL Server Express)]
```

| Módulo | Responsabilidade |
|---|---|
| [modInterface](../codigo-fonte/modulos/modInterface.bas) | Aplica tema, fontes e posicionamento. Os controles nativos preservam os eventos VB6 e impõem limites de aparência e escala. |
| [modControles](../codigo-fonte/modulos/modControles.bas) | Gerencia listas e detecta alterações. Ao recusar um descarte, `RestaurarSelecao` recupera a linha pelo código e evita processar `Click` novamente. |
| [modSeguranca](../codigo-fonte/modulos/modSeguranca.bas) | Inicia o acesso, deriva a credencial e mantém a identificação da sessão em memória. |
| [modDados](../codigo-fonte/modulos/modDados.bas) | `Consultar` ajusta GUIDs e o tamanho de `NVARCHAR(MAX)` para o provedor ADO. Devolve conjuntos de registros desconectados. O backup usa comando próprio com limite de 600 segundos e saída `@ArquivoBackup`. |
| [modServicos](../codigo-fonte/modulos/modServicos.bas) | `InserirServico` define a precisão e a escala do preço e lê o identificador de saída `@ServicoID`. |
| [modConexao](../codigo-fonte/modulos/modConexao.bas) | Valida `sev.ini`, abre a conexão Windows, identifica o banco usado na recuperação da venda e registra falhas técnicas. |

O projeto preserva `modConexao.AbrirConexao`, `modServicos.InserirServico` e os formulários originais do painel e de serviços. A [migração 004](../banco-de-dados/migracoes/004_IntegrarServicoExistente.sql) mantém os parâmetros originais de `usp_ServicoInserir` e acrescenta a sessão. O cadastro também permite pesquisar, editar e inativar serviços.

<a id="decisoes"></a>

## ⚙️ Decisões técnicas e regras de negócio

### Transações, concorrência e idempotência

A definição vigente de [`dbo.usp_FinalizarVenda`](../banco-de-dados/migracoes/007_Confiabilidade.sql) está na migração **007**. Centralizar as regras no servidor permite confirmar venda, pagamentos, estoque e caixa juntos. Mudanças de comportamento exigem coordenação entre o VB6 e o T-SQL.

| Risco | Como o SEV trata o caso |
|---|---|
| Falha durante a gravação | `XACT_ABORT` e `TRY/CATCH` permitem reverter os efeitos da transação. A confirmação pode se perder depois do `COMMIT`. |
| Duas vendas da última unidade | O servidor bloqueia os produtos por ordem crescente de código com `UPDLOCK` e `HOLDLOCK` e confere o saldo. A ordem reduz o risco de impasses. A configuração determina se o estoque pode ficar negativo. |
| Edição simultânea | Categorias, clientes, fornecedores, produtos e serviços usam `rowversion` para rejeitar alterações baseadas em uma versão antiga. |
| Repetição da venda | A chave da operação tem índice único. Sob `sp_getapplock`, o procedimento compara o usuário e o resumo do pedido, que inclui caixa, cliente, desconto e conteúdo XML. Uma repetição compatível retorna a venda existente. |

Antes de enviar a venda, o PDV grava o banco e a chave em `%LOCALAPPDATA%\SEV`. Há uma trava por usuário do aplicativo no perfil do Windows. Ao reabrir, o PDV confere o servidor e a base. O arquivo de pendência não contém o carrinho.

[`dbo.usp_ReconciliarVenda`](../banco-de-dados/migracoes/007_Confiabilidade.sql) usa a mesma trava da finalização. Se a venda existir, devolve a situação. Caso contrário, encerra a chave em `ChavesEncerradas` para impedir um envio tardio. Consulte o [procedimento para recuperar uma tentativa](MANUTENCAO_E_TESTES.md#suporte).

### Histórico comercial, caixa e auditoria

- **Itens** — A venda conserva descrição, preço e custo da época. Somente produtos movimentam estoque.
- **Pagamentos** — O VB6 usa `Currency` e o banco usa `decimal(12,2)` para valores monetários. A soma aplicada deve coincidir com o total. Só dinheiro gera troco. Pix e cartões ficam separados do dinheiro esperado no fechamento.
- **Cancelamento** — O servidor preserva a venda e a justificativa, inverte movimentos e impede novo cancelamento. Sangria e estorno em espécie respeitam o saldo disponível. A devolução bancária é externa.
- **Auditoria** — Os [cinco gatilhos](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) registram alterações dos cadastros na própria transação. Os procedimentos registram operações sensíveis de venda, caixa e usuários.
- **Relatórios** — Uma venda com dois itens e dois pagamentos pode gerar quatro linhas em uma junção direta. A [consulta por período](../banco-de-dados/consultas/VendasPorPeriodo.sql) soma vendas e itens separadamente para evitar duplicidade.

### Autenticação e autorização

O cliente usa a API BCrypt do Windows e PBKDF2-HMAC-SHA256 com 600 mil iterações, senha em UTF-16LE, `salt` aleatório de 16 bytes e saída de 32 bytes. O formato armazenado é `saltHex:hashHex`.

A sessão vale por 12 horas. Cinco falhas de autenticação bloqueiam o usuário por cinco minutos. No encerramento normal, o cliente solicita a remoção da sessão. Os procedimentos conferem a sessão e as permissões mesmo quando a interface restringe os botões.

A conexão usa a identidade Windows e exige criptografia. Com o servidor local `.`, o cliente aceita o certificado sem validar a cadeia. Em rede, configure certificados e permissões mínimas. Administradores do SQL Server podem acessar dados independentemente do perfil do SEV.

### Validação e limites

A [suíte automatizada](MANUTENCAO_E_TESTES.md#testes) cria bases descartáveis com dados fictícios e verifica regras SQL, atualização e recuperação. Os ensaios do executável e a [conferência manual das telas](MANUTENCAO_E_TESTES.md#pendencias) são etapas separadas. Não há integração contínua configurada, ensaio prolongado de carga ou validação de queda de energia.

<a id="mapa"></a>

## 🗄️ Mapa de criação

A pasta `migracoes/` reúne a estrutura inicial e as alterações versionadas. Preserve os números publicados. Consultas, diagnósticos e testes independentes usam nomes sem prefixo numérico. O [instalador PowerShell](../banco-de-dados/Instalar-Banco.ps1) e o [instalador SQLCMD](../banco-de-dados/InstalarBanco.sql) seguem a ordem abaixo. **003 precede 002** porque os cadastros dependem da validação de sessão.

| Ordem | Arquivo | Responsabilidade |
|---|---|---|
| 1 | [001_EstruturaInicial.sql](../banco-de-dados/migracoes/001_EstruturaInicial.sql) | CREATE DATABASE, 16 tabelas iniciais, chaves, restrições, índices e registros de configuração |
| 2 | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) | Tabela de sessões e procedimentos de autenticação, estoque, caixa e venda |
| 3 | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) | Evolução de cadastros, rowversion e procedimentos de manutenção |
| 4 | [004_IntegrarServicoExistente.sql](../banco-de-dados/migracoes/004_IntegrarServicoExistente.sql) | Inclusão de serviço compatível com a sessão autenticada |
| 5 | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) | Cinco gatilhos de auditoria |
| 6 | [006_PainelRelatorios.sql](../banco-de-dados/migracoes/006_PainelRelatorios.sql) | Visão de vendas finalizadas e procedimentos de indicadores/relatórios |
| 7 | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) | Histórico, reconciliação, painel, caixa, paginação e papéis de acesso |

No PowerShell, a estrutura inicial tem transação própria. As demais migrações são agrupadas em outra transação. Uma falha pode deixar a base criada para diagnóstico. Para passar de 006 a 007, siga o [guia de atualização](MANUTENCAO_E_TESTES.md#atualizacao).

A instalação cria três perfis, um terminal de caixa e uma configuração. O primeiro acesso cria o administrador. O instalador não inclui dados de clientes, produtos ou vendas.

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

A 001 cria 16 tabelas. A 003 acrescenta as sessões e a 007 inclui duas tabelas de controle, amplia `Vendas` e separa os papéis `sev_operacao` e `sev_backup`.

Chaves primárias e estrangeiras identificam os registros e preservam os vínculos. Restrições `CHECK` limitam estados e valores. Índices únicos e filtrados protegem regras específicas. O [diagnóstico de estrutura](../banco-de-dados/diagnostico/ConferirEstrutura.sql) lista objetos, restrições e índices sem modificar dados. Avalie planos e carga representativa antes de propor novos índices.

<a id="der"></a>

## 🔗 Diagrama entidade-relacionamento (DER)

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
    Usuarios ||--o{ Caixas : abre
    Usuarios o|--o{ Caixas : fecha
    Usuarios o|--o{ Vendas : cancela
    Usuarios ||--o{ MovimentacoesEstoque : registra
    Usuarios ||--o{ MovimentosCaixa : registra
    Configuracoes {
        int ConfiguracaoID PK
    }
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

`ItensVenda.TipoItem` distingue P (produto) de S (serviço). Cada linha aponta para exatamente um produto ou serviço, conforme as restrições do banco. Preço, custo e descrição do item vendido representam a data da venda. `Configuracoes` é um registro único com código 1. Não há exclusão de cadastros pela interface. A inativação mantém os relacionamentos históricos.

<a id="dicionario"></a>

## 📖 Dicionário de dados

Cada tabela mostra os campos vigentes até a migração 007. A coluna **Nulo** indica se o banco admite `NULL`. O tipo `rowversion` também aparece como `timestamp` nos metadados do SQL Server.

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
| Versao | rowversion | Não | Controle de edição simultânea |

### ChavesEncerradas

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| Chave | uniqueidentifier | Não | Chave primária da tentativa encerrada sem venda |
| UsuarioID | int | Não | Referência a Usuarios |
| EncerradaEm | datetime2 | Não | Momento da reconciliação |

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
| Versao | rowversion | Não | Controle de edição simultânea |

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
| Versao | rowversion | Não | Controle de edição simultânea |

### HistoricoMigracoes

| Campo | Tipo | Nulo | Observação |
|---|---|---|---|
| Ordem | int | Não | Chave primária na ordem de execução |
| ScriptSQL | varchar(80) | Não | Identificador único do script |
| RegistradoEm | datetime2 | Não | Data de reconhecimento da versão |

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

### Perfis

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
| Versao | rowversion | Não | Controle de edição simultânea |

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
| Versao | rowversion | Não | Controle de edição simultânea |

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
| ResumoOperacao | binary(32) | Sim | Resumo para comparar repetições. Vendas legadas podem ter `NULL` |

<a id="inventario"></a>

## 🧾 Inventário SQL

Cada link aponta para a última definição na ordem de instalação. Há **48 procedimentos (P), 5 gatilhos (TR) e 1 visão (V)**. A 007 substitui as definições de `usp_FinalizarVenda`, `usp_CaixaResumo` e `usp_ConsultaOperacional` da 003.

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

## 🎓 Roteiro de demonstração

1. Use o [DER](#der) para explicar uma venda mista e por que apenas produtos baixam o estoque.
2. Mostre a [finalização e a reconciliação](../banco-de-dados/migracoes/007_Confiabilidade.sql). Compare a disputa pela última unidade com a perda da resposta após a gravação.
3. Acompanhe o cancelamento nos movimentos inversos e na auditoria. Compare os totais do relatório antes e depois.
4. Execute os [testes isolados](MANUTENCAO_E_TESTES.md#testes) e explique uma rejeição por estoque insuficiente ou edição desatualizada. Use apenas dados fictícios.
