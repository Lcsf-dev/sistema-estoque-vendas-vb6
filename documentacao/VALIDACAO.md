# Validação

## SEV 1.3

- Compilação VB6 em `compilacao\SistemaEstoqueVendas.exe` com sucesso. Os recursos binários contêm imagens de 16, 32 e 48 px.
- Instalação nova em banco temporário com 19 tabelas, 48 procedures, 5 triggers, 1 view e zero usuários. O primeiro acesso criou o administrador fictício. O PDV bloqueou a finalização sem caixa.
- O runner aplicou a base até 006 e cadastrou dados de teste. O atualizador gerou backup com checksum, verificou a mídia, aplicou 007 e ignorou a reexecução. A restauração em outra base passou por DBCC CHECKDB e preservou o saldo. Corrigida uma conexão ociosa que impedia remover a cópia do ensaio.
- Testes SQL concluídos com sessão, permissões, operador diferente, conteúdo diferente, chave encerrada, trava concorrente, recuperação após commit, venda mista, estorno por meio de pagamento, paginação, caixa, auditoria, rowversion e conciliação.
- Instalação com atalho em pasta de teste, configuração local, login, mostrar/ocultar senha, painel e diagnóstico conferidos em área de trabalho isolada. Inspeção das capturas das 13 telas. Nas 11 janelas secundárias, o ensaio verificou ESC, limites e interseções dos controles de entrada em janela normal e maximizada. Em Categorias, recusar o descarte em Novo manteve a edição. Confirmar em ESC fechou a janela.
- No ensaio externo ao runner, o executável operou apenas em `SEV_TESTES_<GUID>` com pasta de pendências isolada. Foram introduzidas pausas temporárias somente na procedure da base descartável, antes de iniciar a transação e logo após o commit, antes da resposta. O processo foi encerrado com a chave persistida. Ao reabrir, a primeira tentativa foi encerrada sem venda e a segunda recuperou a venda finalizada. A consulta por chave retornou respectivamente zero e uma venda. As pausas foram removidas. Não se simulou falta de energia ou falha de disco.

### Planos de execução

Medição local com `SET STATISTICS XML ON` em tabela temporária de sessão no tempdb, chave primária agrupada em ProdutoID, 10.000 produtos ativos com nomes de Produto 0000 a Produto 9999, sem índice em Nome. Ordenação por Nome e ProdutoID.

| Consulta | Retorno | Linhas lidas na varredura | Leituras lógicas da varredura |
|---|---:|---:|---:|
| TOP (500) com CHARINDEX de 99 no nome | 280 | 10.000 | 65 |
| TOP (1000) sem filtro textual | 1.000 | 10.000 | 65 |
| OFFSET 9000 e FETCH NEXT 500 | 500 | 10.000 | 65 |

Todos os planos incluíram Clustered Index Scan e Sort. A amostra simplificada não representa a distribuição real, outras colunas nem a carga de gravações. Nenhum índice de desempenho foi adicionado. Antes de propor um índice, reproduzir a carga em base de testes representativa e comparar leituras, CPU, tempo e custo de manutenção.

Em coleta separada com Query Store na base descartável do runner, a consulta diária do painel sem vendas teve uma execução de 76 microssegundos e zero leituras lógicas. A consulta paginada de vendas teve duas execuções, uma linha por página, cinco leituras lógicas e 178 microssegundos em média. São amostras pequenas, sem comparação de ganho ou extrapolação de carga.

### Conferência complementar em cópia isolada

- Verificar marca, foco, tabulação, ESC e descarte nas 13 telas em janela e maximizadas, com escala de 100%, 125% e 150%. Conferir barra de tarefas e Alt+Tab.
- Validar login inicial e existente, visibilidade da senha, perfis, cinco cadastros, usuários, configurações, diagnóstico e painel sem movimento.
- Conferir caixa, previsão de estoque, pesquisa, F2/F3/F4/F9, venda mista, pagamentos parciais, troco, estorno, detalhes da venda e CSV.
- Simular encerramento antes e depois do commit, retomar com o mesmo usuário e conferir uma única venda por chave. Validar em separado o retorno à versão anterior.

## Evidências históricas das versões anteriores — 18/09/2026

## Ambiente e método

Visual Basic 6, referência ADO 2.8, driver MSOLEDBSQL19 de 32 bits e SQL Server Express 17. Testes executados em SEV_QA_20260918; restauração ensaiada em SEV_RESTAURACAO_QA_20260918. Nenhum cadastro fictício foi gravado no SEV_DB principal.

## Resultados confirmados

- Compilação da versão final sem erros.
- Derivação PBKDF2 produzida no VB6 comparada com hashlib do Python: resultado idêntico.
- Login e sessão via ADO 32 bits; parâmetros opcionais e recordset desconectado.
- Cadastro e edição pela tela, incluindo rowversion.
- Carga das telas de clientes, fornecedores, produtos, serviços, usuários, configurações, estoque, consultas e caixa.
- Pesquisa de produto por código de barras na tela do PDV.
- Venda mista real pela rotina de eventos VB6; XML parametrizado transmitido como NVARCHAR(MAX).
- Produto R$ 20 + serviço R$ 15: total R$ 35; somente o produto baixa estoque.
- Pagamento em dinheiro + PIX e troco calculados corretamente.
- Repetição da chave da venda não duplica registros.
- Venda somente de serviço mantém estoque inalterado.
- Rejeição de estoque insuficiente, desconto não permitido, soma de pagamentos incorreta e venda com caixa fechado.
- Cancelamento repõe produtos e estorna valores; repetição é recusada.
- Suprimento, sangria e recusa de retirada acima do dinheiro disponível.
- Fechamento calculou diferença negativa de R$ 1 em cenário proposital e diferença zero pelo fluxo VB6.
- Edição com rowversion antiga recusada; auditoria registra valores anteriores.
- Vendedor impedido de alterar cadastros e estoque; sessão encerrada não permite consulta autenticada.
- Duas vendas concorrentes da última unidade, em caixas diferentes: uma aceita, uma recusada, saldo final zero.
- Backup criado pelo VB6, verificado e restaurado em banco separado; DBCC CHECKDB concluído sem erro.
- Revisão visual do menu/painel e PDV em execução dentro do VB6.

## Limitações da validação

Não houve operação real de loja, integração bancária, periféricos ou emissão fiscal — essas integrações estão fora do escopo. Não foi feito teste de carga prolongado, queda de energia ou revisão independente de segurança. As rotinas críticas foram exercitadas com dados fictícios; isso não substitui a conferência operacional inicial pelo responsável da loja.

O Smart App Control bloqueou uma versão do executável de QA. A execução do fonte dentro do ambiente VB6 permitiu continuar a validação, sem mudar proteções do Windows. A liberação de um EXE novo depende das políticas de confiança/assinatura da máquina.

## Verificação após implantação

O SEV_DB principal passou por DBCC CHECKDB sem erros: 17 tabelas, 45 procedures e 5 triggers. Usuários e vendas permaneceram vazios, e a procedure de primeiro acesso retornou 1. O executável final instalado em `bin\SistemaEstoqueVendas.exe` foi iniciado com sucesso e apresentou a janela **SEV - Acesso**. O bloqueio do executável instrumentado de QA não ocorreu na versão final. Nenhuma proteção do Windows foi alterada.
