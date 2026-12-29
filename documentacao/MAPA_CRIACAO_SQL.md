# 🗄️ Mapa de criação do banco

Este documento relaciona os arquivos necessários para reconstruir o schema a partir do código-fonte. Não contém exportação de registros de usuários ou de operações comerciais.

## Ordem de instalação

| Ordem | Arquivo | Responsabilidade |
|---|---|---|
| 1 | [001_EstruturaInicial.sql](../banco-de-dados/estrutura/001_EstruturaInicial.sql) | CREATE DATABASE, 16 tabelas iniciais, chaves, constraints, índices e registros de configuração |
| 2 | [003_Operacoes.sql](../banco-de-dados/migracoes/003_Operacoes.sql) | Tabela de sessões e procedures de autenticação, estoque, caixa e venda |
| 3 | [002_Cadastros.sql](../banco-de-dados/migracoes/002_Cadastros.sql) | Evolução de cadastros, rowversion e procedures de manutenção |
| 4 | [004_IntegrarServicoExistente.sql](../banco-de-dados/migracoes/004_IntegrarServicoExistente.sql) | Procedure de serviço compatível com a sessão autenticada |
| 5 | [005_AuditoriaCadastros.sql](../banco-de-dados/migracoes/005_AuditoriaCadastros.sql) | Cinco triggers de auditoria |
| 6 | [006_PainelRelatorios.sql](../banco-de-dados/migracoes/006_PainelRelatorios.sql) | View de vendas finalizadas e procedures de indicadores/relatórios |
| 7 | [007_Confiabilidade.sql](../banco-de-dados/migracoes/007_Confiabilidade.sql) | Histórico, reconciliação, painel, caixa, paginação e funções SQL |

**003 antecede 002 por dependência de sessão**, não por ordenação numérica. Prefira o [instalador PowerShell](../banco-de-dados/Instalar-Banco.ps1), que codifica essa sequência. A estrutura possui sua própria transação; as migrações seguintes são agrupadas em outra transação. A criação do banco não é desfeita automaticamente caso uma etapa falhe.

## As 19 tabelas

| Domínio | Tabelas | Finalidade |
|---|---|---|
| Acesso | Perfis, Usuarios, SessoesAplicacao | Permissões, credenciais derivadas e sessão temporária |
| Cadastros | Clientes, Categorias, Fornecedores, Produtos, Servicos | Entidades comerciais e atributos atuais |
| Caixa | TerminaisCaixa, Caixas, MovimentosCaixa | Terminal, ciclos de abertura/fechamento e movimentações |
| Venda | Vendas, ItensVenda, PagamentosVenda | Cabeçalho, composição e distribuição financeira |
| Estoque | MovimentacoesEstoque | Histórico das entradas e saídas por produto |
| Administração | Configuracoes, Auditoria | Preferências operacionais e rastreabilidade |
| Sustentação | HistoricoMigracoes, ChavesEncerradas | Versões e bloqueio de envios atrasados |

A estrutura inicial cria 16 tabelas. A 003 inclui sessões e a 007 acrescenta duas tabelas de controle. Veja os campos no [dicionário](DICIONARIO.md), os vínculos no [DER](DER.md) e as definições completas no SQL, sem depender de screenshots do SSMS.

## Integridade e índices

- PKs identificam as entidades; FKs preservam as referências entre cadastros e operações.
- CHECKs delimitam estados, valores e a associação de um item a produto ou serviço.
- Colunas calculadas representam totais e troco conforme as expressões do schema.
- Índices únicos e filtrados protegem regras específicas, além das validações nas procedures.
- Os índices da estrutura devem ser avaliados com planos de execução e volume real antes de qualquer promessa de desempenho.

O [diagnóstico somente leitura](../banco-de-dados/diagnostico/001_ConferirEstrutura.sql) lista objetos, CHECKs, FKs e índices. Ele não instala nem corrige estruturas.

## Dados iniciais e dados de operação

A instalação insere **três perfis, um terminal de caixa e uma configuração**. Não cadastra clientes, produtos, vendas ou usuário administrador. O administrador é criado no primeiro acesso com credencial própria. As fixtures do runner ficam restritas ao banco temporário de testes.

## Instalar não é atualizar

A migração 007 cria `HistoricoMigracoes` e `ChavesEncerradas` após as 17 tabelas anteriores. Amplia `Vendas` e separa as funções `sev_operacao` e `sev_backup`. Para passar de 006 a 007, siga o [guia de atualização](ATUALIZACAO.md). A ordem da linha de base é 001, 003, 002, 004, 005, 006.
