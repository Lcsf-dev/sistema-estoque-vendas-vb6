# Manutenção e testes · SEV 1.3

[Início](../README.md) · [Atualização](#atualizacao) · [Recuperação](#recuperacao) · [Testes](#testes)

## Preparação

Execute os comandos na raiz do repositório, em PowerShell 7. Use o runtime VB6, ADO 2.8 e MSOLEDBSQL19 de 32 bits e uma instância SQL Server Express compatível com os scripts. O VB6 é necessário para compilar. O instalador local não redistribui componentes. Não altere proteções do Windows.

Para banco novo, use `banco-de-dados\Instalar-Banco.ps1`. Para banco existente, confirme que a base 1.2 inclui até 006, sem mudanças locais incompatíveis nas procedures. A atualização verifica objetos essenciais e registra 001, 003, 002, 004, 005 e 006 como linha de base. A data registrada é a conferência. Ela não comprova a data histórica de aplicação.

### Compilar e configurar

1. No Windows, instale o ambiente VB6 licenciado, confira a referência **Microsoft ActiveX Data Objects 2.8 Library** e o provedor x86. A instância usada nos ensaios foi SQL Server Express 17.
2. Crie `compilacao` na raiz caso ainda não exista. Abra [SistemaEstoqueVendas.vbp](../codigo-fonte/SistemaEstoqueVendas.vbp) e use o menu **File → Make SistemaEstoqueVendas.exe**. Os caminhos do projeto são relativos. Preserve os pares `.frm` e `.frx`.
3. Confira [sev.exemplo.ini](../sev.exemplo.ini). Se necessário, copie o modelo para `compilacao\sev.ini`, sem substituir uma configuração local. Preencha `Servidor`, `Instancia` e `Nome`. O executável lê o arquivo ao lado dele. Na IDE, confira a configuração na pasta do projeto antes de pressionar F5.
4. Execute `.\Instalar-SEV.ps1`. O instalador verifica os componentes de 32 bits, copia a aplicação para `%LOCALAPPDATA%\Programas\SEV\1.3` e cria o atalho **SEV 1.3**. Se encontrar o executável ou atalho de destino, ele interrompe a instalação. Use `-Destino` e `-PastaAtalho` para uma instalação paralela.

### Banco novo

Na raiz do repositório, execute `./banco-de-dados/Instalar-Banco.ps1`. O padrão é `.\SQLEXPRESS` e `SEV_DB_1.3`, com autenticação Windows. O instalador recusa qualquer banco de destino já existente. Pode-se informar `-Servidor` e `-BancoDestino`. Ao usar outro nome, ajuste também a conexão do aplicativo.

O instalador PowerShell executa [001_EstruturaInicial.sql](../banco-de-dados/migracoes/001_EstruturaInicial.sql) antes de abrir a transação para as demais migrações. Se alguma falhar, o banco pode permanecer disponível para diagnóstico. Confira o [mapa de criação](ARQUITETURA_E_BANCO.md#mapa). O arquivo [InstalarBanco.sql](../banco-de-dados/InstalarBanco.sql) destina-se ao modo SQLCMD na raiz e usa o nome histórico `SEV_DB`. Para a instalação versionada, use o PowerShell.

Antes de abrir o aplicativo, confira as permissões de operação e a conexão descritas nos passos 4 a 6 da atualização. Siga o [guia do usuário](GUIA_DO_USUARIO.md) para cadastrar o primeiro administrador.

<a id="atualizacao"></a>

## Atualização de uma base 1.2

1. Ensaie em cópia isolada, restaurada por um administrador. Preserve a instalação anterior e o arquivo de configuração. Confira os saldos, vendas, cadastros e caixas antes e depois. O script de testes testa a migração SQL em base descartável. O ensaio completo usa `-EnsaiarAtualizacao` e restaura o backup em outra base temporária.
2. Resolva tentativas de venda antigas, feche o SEV em todas as estações e suspenda gravações. Use uma conta Windows de manutenção autorizada. No servidor, confirme a pasta de backup e a permissão de escrita da conta do serviço SQL. A consulta abaixo usa a pasta padrão da instância local.
3. O exemplo pressupõe que o destino já se chama `SEV_DB_1.3`. Confirme o nome e a versão antes de executar. Em caso de renomeação, faça backup antes da troca e confira o banco referenciado por `dbo.usp_BackupCriar`. Execute apenas após autorizar a atualização do destino. O comando local abaixo usa criptografia obrigatória. A opção `-C` aceita o certificado da instância local. Em rede, remova essa opção e valide a cadeia e o nome DNS.

```powershell
$servidor = '.\SQLEXPRESS'
$pasta = sqlcmd -S $servidor -E -N -C -b -h -1 -W -Q "SET NOCOUNT ON; SELECT CONVERT(nvarchar(500),SERVERPROPERTY('InstanceDefaultBackupPath'))"
if ($LASTEXITCODE -ne 0 -or !$pasta -or $pasta -eq 'NULL') { throw 'Confira a pasta de backup.' }
.\banco-de-dados\Atualizar-Banco.ps1 -Servidor $servidor -BancoDestino 'SEV_DB_1.3' -PastaBackup $pasta.Trim()
```

O script usa autenticação Windows, `COPY_ONLY`, `CHECKSUM` e `RESTORE VERIFYONLY` antes da transação. Guarde o caminho anunciado. A verificação de mídia não substitui um ensaio de restauração. Se falhar, pare, confira o histórico e o erro. Nunca execute a estrutura inicial sobre a base existente. A migração aplica somente 007. Uma base já registrada como 007 é ignorada.

4. O DBA deve associar a conta operacional Windows mapeada no banco a `sev_operacao`. A função permite executar as procedures da aplicação e não concede acesso direto a tabelas. Remova privilégios herdados indevidos em mudança separada e autorizada. A conta de instalação fica separada. `sev_backup` permite executar a procedure de backup e ainda exige perfil Administrador no aplicativo e direitos SQL para backup e verificação. Não conceda sysadmin à conta operacional.
5. Abra `compilacao\SistemaEstoqueVendas.exe` ou execute `.\Instalar-SEV.ps1` para copiar o EXE e criar um novo atalho do usuário. Confira `sev.ini` ao lado do EXE. O padrão sem arquivo é `.\SQLEXPRESS` e `SEV_DB_1.3`. O exemplo aceita servidor, instância nomeada e banco, sem credenciais. Para rede, use o nome DNS presente no certificado, cadeia confiável e certificado válido no SQL Server. O aplicativo exige criptografia e só confia sem validar a cadeia ao usar ponto como servidor local. A confiança local limita a autenticação da identidade do servidor.
6. Antes de liberar gravações, confira esquema 007 no diagnóstico, contagens e saldos. Execute `banco-de-dados/diagnostico/Conciliar.sql` no banco correto com leitor autorizado, sem escrita concorrente.

## Retorno

Em falha antes do commit, confira se a transação foi revertida e mantenha a versão anterior. Após commit, preserve o esquema 007 e as vendas. Resolva pendências na 1.3 antes de testar o EXE anterior em cópia da base atualizada. A 1.2 não lê o arquivo de recuperação. Só retome com ela após validar os fluxos e a compatibilidade. Não reverta o banco por cima de vendas novas. Se precisar de restauração, preserve também o estado atual, restaure em outro banco e concilie os lançamentos posteriores com autorização e auditoria. Veja [backup e restauração](MANUTENCAO_E_TESTES.md#recuperacao).

<a id="recuperacao"></a>

## Backup e restauração

### Criar backup

Entre como administrador e abra **Configurações e backup → Criar e verificar backup**. O aplicativo executa `BACKUP DATABASE ... WITH COPY_ONLY, CHECKSUM`, verifica o arquivo com `RESTORE VERIFYONLY` e registra a operação na auditoria.

Aguarde a conclusão. O caminho completo é exibido na tela. O serviço SQL Server precisa ter acesso à pasta. O Explorer pode exigir privilégios administrativos para copiar o arquivo dessa pasta. A conta Windows que usa o aplicativo precisa de permissão de backup no banco.

### Recuperar para conferência, preservando o banco principal

Abra o PowerShell na raiz do projeto no computador do banco. Execute o script da pasta do projeto:

```powershell
.\banco-de-dados\Restaurar-SEV.ps1 `
    -ArquivoBackup 'C:\caminho\SEV_DB_1.3_arquivo.bak'
```

Substitua somente o caminho do `.bak` pelo arquivo real. O script cria um banco `SEV_Recuperado_DATA_HORA`, valida a origem, verifica o backup e executa `DBCC CHECKDB`. Não sobrescreve um banco de destino existente. No SSMS, confira as tabelas, os últimos registros e as datas. O aplicativo continua usando o SEV_DB_1.3 original.

O arquivo deve estar acessível ao serviço SQL Server. Não é necessário que o PowerShell leia seu conteúdo: a leitura é feita pelo próprio SQL Server.

Para um backup anterior à mudança de nome, informe `-OrigemEsperada` com o nome registrado no arquivo e restaure em um novo destino para conferência. Verifique a versão do esquema e a referência na procedure de backup antes de usar a cópia. O nome de uma pasta ou de um arquivo não garante a versão do esquema.

### Substituir o principal após conferir

Feche o SEV em todos os computadores. A substituição retorna o banco ao momento do backup e remove do banco ativo as alterações posteriores. O utilitário cria antes um backup preventivo do estado atual.

```powershell
.\banco-de-dados\Restaurar-SEV.ps1 `
    -ArquivoBackup 'C:\caminho\SEV_DB_1.3_arquivo.bak' `
    -BancoDestino SEV_DB_1.3 `
    -SubstituirPrincipal
```

O script solicita que você digite **RESTAURAR SEV_DB_1.3**. Sem essa confirmação, não substitui nada. Se a criação/verificação do backup preventivo falhar, a substituição não começa. O procedimento encerra conexões do banco somente depois da confirmação e do backup preventivo.

Depois da restauração, as sessões do aplicativo são removidas. Entre novamente. As senhas e cadastros serão os existentes no backup restaurado. Guarde o caminho do backup preventivo exibido no terminal.

Se o Windows impedir a execução de scripts por política da organização, solicite a execução ao administrador responsável. Este utilitário não muda a política de execução nem as proteções do sistema.

## 🛠️ Sustentação

### Triagem

Anote horário, estação, tela, versão, ação e resultado esperado. No painel, abra Diagnóstico. O tempo medido inclui conexão, preparação ADO e consulta. Administradores podem abrir a pasta de suporte. O log `%LOCALAPPDATA%\SEV\suporte.log` gira ao atingir 1 MiB e conserva uma cópia. A escrita é de melhor esforço. O acesso direto à pasta depende das permissões do perfil Windows. Não encaminhe arquivos de pendência, tokens, senhas, dados pessoais ou backups em chamados públicos.

### Chamado simulado 1 — conexão perdida ao finalizar

1. Pare a venda e mantenha o mesmo usuário, estação, perfil Windows e banco. Não exclua `venda_<id>.pendente`. Não refaça o pedido em outro terminal.
2. Compare horário, rotina, etapa, código ADO/SQL e GUID no log. Quando o processo é encerrado abruptamente, pode haver apenas o arquivo pendente. A primeira linha identifica o banco e a segunda guarda a chave.
3. Após restabelecer a conexão, use Finalizar ou reabra o PDV. A procedure de reconciliação aguarda a trava da venda. Se não existir registro, encerra a chave para recusar envios tardios. Não reenvia os dados.
4. Para investigação autorizada, vincule `@Chave` como uniqueidentifier à consulta abaixo na base de origem. Execute também [a conciliação](../banco-de-dados/diagnostico/Conciliar.sql).

```sql
SELECT VendaID, NumeroVenda, Status, TotalVenda,
       COUNT(*) OVER () AS RegistrosDaChave
FROM dbo.Vendas
WHERE ChaveOperacao = @Chave;
```

Um registro finalizado e pagamentos conciliados são compatíveis com perda da confirmação após commit. Informe o número ao operador e não repita a venda. Uma venda cancelada requer conferência do estorno. Zero linhas na consulta isolada não descarta processamento em andamento. Aguarde a reconciliação do PDV. Só após a indicação de ausência confira ou redigite o carrinho e confirme nova operação. O índice único protege a mesma chave, não uma venda redigitada com outra chave.

### Chamado simulado 2 — divergência de estoque

Execute a conciliação sem lançamentos concorrentes. Use venda, produto e origem para conferir itens, saída e retorno. Diferencie serviços de produtos. Verifique o histórico e o motivo do cancelamento. Investigue lançamentos externos antes de concluir a causa. Se confirmada uma inconsistência, preserve evidências e exija autorização, backup verificado, transação e registro da correção. Reexecute a conferência e valide os saldos. O diagnóstico não altera registros.

### Chamado simulado 3 — falha ao abrir o painel

Confira a instância e o nome do banco em `sev.ini`, serviço, driver x86, certificado, versão do esquema e permissão de execução. Se a causa for base 006, mantenha os operadores na instalação anterior até concluir a [atualização](MANUTENCAO_E_TESTES.md#atualizacao). Valide o esquema e o painel antes de liberar o PDV.

<a id="testes"></a>

## 🧪 Testes automatizados

Execute `./banco-de-dados/testes/Executar-Testes.ps1` a partir do repositório. Pode informar `-Servidor '.\SQLEXPRESS'`. São usados apenas dados fictícios num banco novo cujo nome começa com `SEV_TESTES_` e termina com um GUID.

O script instala até a 006 e testa a atualização para a 007 com dados fictícios. Uma falha lança uma exceção e encerra com erro. A limpeza no bloco `finally` remove exclusivamente o banco criado pelo script de testes. Use `-ConservarBanco` para inspecionar o resultado no SSMS.

As credenciais são fictícias. Os testes de serviço em [TestarValidacoesServico.sql](../banco-de-dados/testes/TestarValidacoesServico.sql) criam uma sessão e desfazem cada tentativa dentro da própria transação. A derivação de senha no VB6 é uma verificação separada.

### Cobertura da versão 1.3

O script de testes reserva a opção `-BaseTeste12` para bancos `SEV_TESTES_<GUID>`, popula a base anterior e aplica o SQL 007 dentro de uma transação. Valida preservação do estoque, permissões, reconciliação, bloqueio concorrente, identidade do operador e divergência de conteúdo. O modo padrão não chama o atualizador com backup. O ensaio gráfico do executável é separado. Confira os [resultados desta revisão](#resultados).

```powershell
.\banco-de-dados\testes\Executar-Testes.ps1 -Servidor '.\SQLEXPRESS' -EnsaiarAtualizacao -MedirConsultas
```

`-EnsaiarAtualizacao` usa a pasta de backup da instância, testa a reexecução e restaura a cópia em `SEV_RESTAURACAO_<GUID>`. Essa cópia é removida após o teste. O arquivo de backup de teste fica no servidor para limpeza controlada. `-MedirConsultas` habilita Query Store exclusivamente na base descartável e resume as instruções de painel e paginação. A coleta opcional usa STRING_AGG e requer SQL Server 2017 ou mais recente.

O relatório por período usa a data do servidor. A suíte confere duas vendas finalizadas no total de R$ 50,00, incluindo uma com pagamento dividido. Após o cancelamento, só deve restar o serviço de R$ 15,00. Se o ensaio atravessar a meia-noite do servidor, confira as datas antes de interpretar uma divergência. A verificação da auditoria exige os dois nomes na alteração da mesma categoria.

<a id="resultados"></a>

## Resultados de 29/12/2026

| Verificação | Evidência da revisão |
|---|---|
| Fontes | 13 formulários e 6 módulos referenciados. Os 13 arquivos FRX conferem com a versão anterior à organização. |
| VB6 | O compilador gerou o executável 1.3 com código 0. Um ensaio temporário no VB6 comparou 19 entradas de preço com a versão anterior e verificou a seleção de dois registros, um código ausente e uma lista vazia. |
| Instalação nova | O instalador preparou uma base vazia até 007. O executável criou o administrador fictício, abriu o painel e registrou uma sessão nessa base. |
| Atualização | Base 006 com dados fictícios, backup verificado, aplicação e reexecução de 007, restauração independente com verificação de integridade e saldo preservado. |
| Operações | Venda mista de R$ 35, troco de R$ 30 no cenário de pagamento dividido, serviço sem baixa, estoque insuficiente, cancelamento, estorno, fechamento, autorização, auditoria e paginação passaram. |
| Concorrência e diagnóstico | A reconciliação aguardou a transação e recuperou a venda. A repetição não duplicou a venda. As consultas de estrutura, vendas e conciliação executaram na base temporária. |

A suíte passou em 45 verificações no modo padrão e em 47 no ensaio completo. Os dois modos compartilham cenários. A execução final com `-EnsaiarAtualizacao -MedirConsultas` terminou com a mensagem `INTEGRAÇÃO SQL CONCLUÍDA`. As bases temporárias foram removidas. A coleta do Query Store serve como amostra local. Os testes abaixo descrevem ensaios anteriores. Nesta revisão, o ensaio do aplicativo cobriu o primeiro acesso e a abertura do painel. A inspeção visual completa das 13 telas pertence à etapa anterior.

## Evidências anteriores da versão 1.3

- Compilação VB6 com sucesso. Os recursos binários contêm imagens de 16, 32 e 48 px.
- Instalação nova em banco temporário com 19 tabelas, 48 procedures, 5 triggers, 1 view e zero usuários. O primeiro acesso criou o administrador fictício. O PDV bloqueou a finalização sem caixa.
- O script de testes aplicou a base até 006 e cadastrou dados de teste. O atualizador gerou backup com checksum, verificou a mídia, aplicou 007 e ignorou a reexecução. A restauração em outra base passou por DBCC CHECKDB e preservou o saldo. Corrigida uma conexão ociosa que impedia remover a cópia do ensaio.
- Testes SQL concluídos com sessão, permissões, operador diferente, conteúdo diferente, chave encerrada, trava concorrente, recuperação após commit, venda mista, estorno por meio de pagamento, paginação, caixa, auditoria, rowversion e conciliação.
- Instalação com atalho em pasta de teste, configuração local, acesso, mostrar/ocultar senha, painel e diagnóstico conferidos em área de trabalho isolada. Inspeção das capturas das 13 telas. Nas 11 janelas secundárias, o ensaio verificou ESC, limites e interseções dos controles de entrada em janela normal e maximizada. Em Categorias, recusar o descarte em Novo manteve a edição. Confirmar em ESC fechou a janela.
- No ensaio externo ao script de testes, o executável operou apenas em `SEV_TESTES_<GUID>` com pasta de pendências isolada. Foram introduzidas pausas temporárias somente na procedure da base descartável, antes de iniciar a transação e logo após o commit, antes da resposta. O processo foi encerrado com a chave persistida. Ao reabrir, a primeira tentativa foi encerrada sem venda e a segunda recuperou a venda finalizada. A consulta por chave retornou respectivamente zero e uma venda. As pausas foram removidas. Não se simulou falta de energia ou falha de disco.

### Planos de execução

Medição local com `SET STATISTICS XML ON` em tabela temporária de sessão no tempdb, chave primária agrupada em ProdutoID, 10.000 produtos ativos com nomes de Produto 0000 a Produto 9999, sem índice em Nome. Ordenação por Nome e ProdutoID.

| Consulta | Retorno | Linhas lidas na varredura | Leituras lógicas da varredura |
|---|---:|---:|---:|
| TOP (500) com CHARINDEX de 99 no nome | 280 | 10.000 | 65 |
| TOP (1000) sem filtro textual | 1.000 | 10.000 | 65 |
| OFFSET 9000 e FETCH NEXT 500 | 500 | 10.000 | 65 |

Todos os planos incluíram Clustered Index Scan e Sort. A amostra simplificada não representa a distribuição real, outras colunas nem a carga de gravações. Nenhum índice de desempenho foi adicionado. Antes de propor um índice, reproduzir a carga em base de testes representativa e comparar leituras, CPU, tempo e custo de manutenção.

Em coleta separada com Query Store na base descartável do script de testes, a consulta diária do painel sem vendas teve uma execução de 76 microssegundos e zero leituras lógicas. A consulta paginada de vendas teve duas execuções, uma linha por página, cinco leituras lógicas e 178 microssegundos em média. São amostras pequenas, sem comparação de ganho ou extrapolação de carga.

### Conferência complementar em cópia isolada

- Verificar marca, foco, tabulação, ESC e descarte nas 13 telas em janela e maximizadas, com escala de 100%, 125% e 150%. Conferir barra de tarefas e Alt+Tab.
- Validar acesso inicial e existente, visibilidade da senha, perfis, cinco cadastros, usuários, configurações, diagnóstico e painel sem movimento.
- Conferir caixa, previsão de estoque, pesquisa, F2/F3/F4/F9, venda mista, pagamentos parciais, troco, estorno, detalhes da venda e CSV.
- Simular encerramento antes e depois do commit, retomar com o mesmo usuário e conferir uma única venda por chave. Validar em separado o retorno à versão anterior.

## Histórico de 18/09/2026

### Ambiente e método

Visual Basic 6, referência ADO 2.8, driver MSOLEDBSQL19 de 32 bits e SQL Server Express 17. Testes executados em SEV_QA_20260918. Restauração ensaiada em SEV_RESTAURACAO_QA_20260918. Nenhum cadastro fictício foi gravado no SEV_DB principal.

### Resultados confirmados

- Compilação da versão final sem erros.
- Derivação PBKDF2 produzida no VB6 comparada com hashlib do Python: resultado idêntico.
- Acesso e sessão via ADO 32 bits. Parâmetros opcionais e recordset desconectado.
- Cadastro e edição pela tela, incluindo rowversion.
- Carga das telas de clientes, fornecedores, produtos, serviços, usuários, configurações, estoque, consultas e caixa.
- Pesquisa de produto por código de barras na tela do PDV.
- Venda mista real pela rotina de eventos VB6; XML parametrizado transmitido como NVARCHAR(MAX).
- Produto R$ 20 + serviço R$ 15: total R$ 35. Somente o produto baixa estoque.
- Pagamento em dinheiro + PIX e troco calculados corretamente.
- Repetição da chave da venda não duplica registros.
- Venda somente de serviço mantém estoque inalterado.
- Rejeição de estoque insuficiente, desconto não permitido, soma de pagamentos incorreta e venda com caixa fechado.
- Cancelamento repõe produtos e estorna valores. Repetição é recusada.
- Suprimento, sangria e recusa de retirada acima do dinheiro disponível.
- Fechamento calculou diferença negativa de R$ 1 em cenário proposital e diferença zero pelo fluxo VB6.
- Edição com rowversion antiga recusada. Auditoria registra valores anteriores.
- Vendedor impedido de alterar cadastros e estoque. Sessão encerrada não permite consulta autenticada.
- Duas vendas concorrentes da última unidade, em caixas diferentes: uma aceita, uma recusada, saldo final zero.
- Backup criado pelo VB6, verificado e restaurado em banco separado; DBCC CHECKDB concluído sem erro.
- Revisão visual do menu/painel e PDV em execução dentro do VB6.

### Limitações da validação

Não houve operação real de loja, integração bancária, periféricos ou emissão fiscal — essas integrações estão fora do escopo. Não foi feito teste de carga prolongado, queda de energia ou revisão independente de segurança. As rotinas críticas foram exercitadas com dados fictícios. Isso não substitui a conferência operacional inicial pelo responsável da loja.

O Smart App Control bloqueou uma versão do executável de QA. A execução do fonte dentro do ambiente VB6 permitiu continuar a validação, sem mudar proteções do Windows. A liberação de um EXE novo depende das políticas de confiança/assinatura da máquina.

O ambiente principal daquela versão passou por `DBCC CHECKDB` com 17 tabelas, 45 procedimentos e 5 gatilhos. A instalação abriu a tela de acesso sem usuários ou vendas cadastrados.

## Contribuição

Use uma ramificação curta por mudança. Preserve Windows-1252 e CRLF nos fontes VB6, UTF-8 nos documentos e scripts SQL e os recursos binários do designer. Faça commits por responsabilidade e guarde configurações, dados, backups, credenciais e executáveis fora do Git.

Para alterar o banco, acrescente uma migração, confira as dependências dos procedimentos, atualize o inventário e teste a instalação e a atualização em cópias descartáveis. Para alterar a interface, compile, valide os eventos e confira as telas em janela normal e maximizada, com teclado e escalas de exibição diferentes.
