# 🛠️ Manutenção e testes · SEV 1.3

[Início](../README.md) · [Instalação](#preparacao) · [Atualização](#atualizacao) · [Backup](#recuperacao) · [Suporte](#suporte) · [Testes](#testes) · [Resultados](#resultados) · [Pendências](#pendencias)

<a id="preparacao"></a>

## ⚙️ Preparação e instalação

Execute os comandos na raiz do repositório, em **PowerShell 7**, com uma conta Windows autorizada. Os ensaios usaram SQL Server Express 17. O cliente requer Windows, runtime VB6, ADO 2.8 e Microsoft OLE DB Driver 19 de 32 bits (`MSOLEDBSQL19`). A compilação requer o ambiente VB6 licenciado. O instalador não distribui esses componentes.

### Qual banco será usado?

**`SEV_DB` e `SEV_DB_1.3` são nomes distintos.** A versão efetiva depende do esquema instalado. Trocar o nome no arquivo de configuração apenas muda o destino da conexão.

| Ponto de entrada | Destino e comportamento |
|---|---|
| [Instalar-Banco.ps1](../banco-de-dados/Instalar-Banco.ps1) | Cria `SEV_DB_1.3` por padrão. Substitui `SEV_DB` pelo destino nos lotes em memória, inclusive no procedimento de backup. Recusa um destino existente. |
| [InstalarBanco.sql](../banco-de-dados/InstalarBanco.sql) | No modo SQLCMD, inclui os scripts originais, que usam o nome histórico `SEV_DB`. A estrutura inicial recusa um banco com tabelas de usuário. Use apenas em instalação nova. |
| [Atualizar-Banco.ps1](../banco-de-dados/Atualizar-Banco.ps1) | Exige `-BancoDestino` e `-PastaBackup`. Aplica a 007 à base 006 indicada, sem criar ou renomear bancos. |
| [Aplicativo](../codigo-fonte/modulos/modConexao.bas) | Sem `sev.ini`, conecta a `.\SQLEXPRESS` e `SEV_DB_1.3`. Se o arquivo existir, preencha todos os campos. Para uma instalação SQLCMD em `SEV_DB`, use `Nome=SEV_DB`. |

### Criar uma base nova

Para o destino padrão, execute o comando abaixo. Se a base já existir, confira o [fluxo de atualização](#atualizacao).

```powershell
.\banco-de-dados\Instalar-Banco.ps1 -Servidor '.\SQLEXPRESS' -BancoDestino 'SEV_DB_1.3'
```

O PowerShell executa [001_EstruturaInicial.sql](../banco-de-dados/migracoes/001_EstruturaInicial.sql) antes da transação das demais migrações. Em caso de erro, confira a base que pode ter permanecido para diagnóstico. Não reaplique a estrutura inicial. Consulte a [ordem das migrações](ARQUITETURA_E_BANCO.md#mapa).

### Compilar e instalar o cliente

1. Crie `compilacao` na raiz se necessário. Abra [SistemaEstoqueVendas.vbp](../codigo-fonte/SistemaEstoqueVendas.vbp), confira **Microsoft ActiveX Data Objects 2.8 Library** e selecione **File → Make SistemaEstoqueVendas.exe**. Gere o arquivo em `compilacao`.
2. Confira [sev.exemplo.ini](../sev.exemplo.ini). Se necessário, copie o modelo para `compilacao\sev.ini` sem substituir uma configuração local. Ajuste `Servidor`, `Instancia` e `Nome`. Não grave credenciais. Antes de usar **F5** na IDE, confira a configuração na pasta do projeto.
3. Execute `.\Instalar-SEV.ps1`. O [instalador do cliente](../Instalar-SEV.ps1) verifica os componentes de 32 bits, copia o executável para `%LOCALAPPDATA%\Programas\SEV\1.3` e cria o atalho **SEV 1.3**. Ele interrompe a instalação se encontrar o executável ou o atalho de destino. Use `-Destino` e `-PastaAtalho` para uma instalação paralela.
4. Confira `sev.ini` ao lado do executável instalado. Se já existir, o instalador o preserva. Caso contrário, copia a configuração de origem ou o modelo. Verifique as permissões abaixo e siga o [primeiro acesso](GUIA_DO_USUARIO.md).

### Permissões e conexão

- Separe as contas de manutenção e operação. O administrador do banco deve mapear a conta Windows operacional para `sev_operacao`. Esse papel permite executar os procedimentos da aplicação sem conceder leitura direta das tabelas. Confira privilégios herdados e evite `sysadmin` para operação.
- `sev_backup` concede execução de `dbo.usp_BackupCriar`. A operação também exige perfil Administrador no SEV e permissões SQL para backup e verificação.
- O aplicativo exige criptografia. Com o servidor local `.`, aceita o certificado sem validar a cadeia. Em rede, use o nome DNS presente no certificado e uma cadeia confiável.

<a id="atualizacao"></a>

## 🔄 Atualização da versão 1.2 para a 1.3

### Antes da atualização

1. Confirme que a base 1.2 contém as migrações até 006 e verifique alterações locais nos procedimentos. Ensaie em uma cópia isolada. Preserve a instalação anterior e o arquivo de configuração. Registre os saldos, vendas, cadastros e caixas para comparação.
2. Resolva vendas pendentes, feche todas as estações e suspenda gravações. Confira a pasta de backup e a permissão de escrita da conta do serviço SQL Server.
3. Confirme o nome real do banco e a definição de [`dbo.usp_BackupCriar`](../banco-de-dados/migracoes/003_Operacoes.sql). A 007 não redefine esse procedimento. Em uma base restaurada ou renomeada, o comando `BACKUP DATABASE` pode continuar apontando para a origem.

### Executar a atualização autorizada

O exemplo pressupõe uma base **já existente** chamada `SEV_DB_1.3`. Informe `SEV_DB` apenas se esse for o destino conferido. O parâmetro do atualizador aceita o nome versionado `SEV_DB_1.3` e identificadores simples sem ponto. `SEV_DB_1.2` não atende a essa validação. Para ensaiar uma cópia da 1.2, use um destino separado compatível com o script.

O exemplo usa `sqlcmd` para consultar a pasta padrão da instância local. A opção `-N` exige criptografia e `-C` aceita o certificado local. Em rede, retire `-C` e valide o nome DNS e a cadeia.

```powershell
$servidor = '.\SQLEXPRESS'
$consulta = "SET NOCOUNT ON; SELECT CONVERT(nvarchar(500), SERVERPROPERTY('InstanceDefaultBackupPath'))"
$pasta = sqlcmd -S $servidor -E -N -C -b -h -1 -W -Q $consulta
if ($LASTEXITCODE -ne 0 -or !$pasta -or $pasta -eq 'NULL') {
    throw 'Confira a pasta de backup.'
}
.\banco-de-dados\Atualizar-Banco.ps1 `
    -Servidor $servidor `
    -BancoDestino 'SEV_DB_1.3' `
    -PastaBackup $pasta.Trim()
```

O atualizador verifica objetos essenciais, cria backup com `COPY_ONLY` e `CHECKSUM` e executa `RESTORE VERIFYONLY` antes da transação. Guarde o caminho exibido. Se qualquer etapa falhar, interrompa a liberação e confira o erro e o histórico.

A 007 registra a linha de base na ordem `001 → 003 → 002 → 004 → 005 → 006`. A data indica quando os scripts foram reconhecidos. Se `HistoricoMigracoes` já existe e a maior ordem é 7, o atualizador encerra sem reaplicar a versão. Outra ordem máxima interrompe a execução.

### Conferência e retorno

- **Antes de liberar gravações**, confira as permissões, o destino em `sev.ini` e o esquema 007 em **Diagnóstico**. Compare contagens e saldos. Execute [Conciliar.sql](../banco-de-dados/diagnostico/Conciliar.sql) com leitura autorizada e sem gravações concorrentes.
- **Falha antes da confirmação** — Confira a reversão da transação e mantenha a instalação anterior.
- **Após a confirmação** — Preserve o esquema 007 e as vendas novas. Resolva pendências na 1.3, pois a 1.2 não lê o arquivo de recuperação. Teste a versão anterior em cópia da base atualizada antes de retomar o uso. Se precisar restaurar, preserve também o estado atual e concilie os lançamentos posteriores com autorização e auditoria.

<a id="recuperacao"></a>

## 💾 Backup e restauração

### Criar backup

Entre como administrador e abra **Configurações e backup → Criar e verificar backup**. O aplicativo executa `BACKUP DATABASE ... WITH COPY_ONLY, CHECKSUM`, verifica o arquivo com `RESTORE VERIFYONLY` e registra a operação na auditoria.

Aguarde a conclusão. O caminho completo é exibido na tela. O serviço SQL Server precisa ter acesso à pasta. O Explorer pode exigir privilégios administrativos para copiar o arquivo dessa pasta. A conta Windows que usa o aplicativo precisa de permissão de backup no banco.

### Restaurar em uma base separada

Execute [Restaurar-SEV.ps1](../banco-de-dados/Restaurar-SEV.ps1) com um caminho absoluto acessível ao serviço SQL Server. O arquivo deve conter um único backup completo da origem esperada.

```powershell
.\banco-de-dados\Restaurar-SEV.ps1 `
    -ArquivoBackup 'C:\caminho\SEV_DB_1.3_arquivo.bak'
```

Substitua somente o caminho do `.bak` pelo arquivo real. O script valida a origem, verifica o backup, restaura em `SEV_Recuperado_yyyyMMdd_HHmmss` e executa `DBCC CHECKDB`. Não sobrescreve um banco de destino existente. No SSMS, confira as tabelas, os últimos registros e as datas. A configuração do aplicativo permanece a mesma.

O valor padrão de `-OrigemEsperada` é `SEV_DB_1.3`. Para um backup do nome histórico, acrescente `-OrigemEsperada 'SEV_DB'` e restaure em um novo destino. Confira o esquema e a origem usada pelo procedimento de backup. A verificação de mídia não substitui a restauração de teste.

### Substituir o principal somente após a conferência

> **Risco de perda de dados.** O procedimento abaixo substitui a base ativa. O destino deve ser `SEV_DB` ou `SEV_DB_1.3` e corresponder à origem esperada.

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

<a id="suporte"></a>

## 🩺 Diagnóstico e sustentação

### Triagem

Anote horário, estação, tela, versão, ação e resultado esperado. No painel, abra Diagnóstico. O tempo medido inclui conexão, preparação ADO e consulta. Administradores podem abrir a pasta de suporte. O arquivo de log `%LOCALAPPDATA%\SEV\suporte.log` é renomeado ao atingir 1 MiB. O sistema conserva uma cópia anterior em `suporte.log.1`. Uma falha na gravação do log pode deixar o incidente sem registro. O acesso direto à pasta depende das permissões do perfil Windows. Não encaminhe arquivos de pendência, tokens, senhas, dados pessoais ou backups em chamados públicos.

### Chamado simulado 1 — conexão perdida ao finalizar

1. Pare a venda e mantenha o mesmo usuário, estação, perfil Windows e banco. Não exclua `venda_<id>.pendente`. Não refaça o pedido em outro terminal.
2. Compare horário, rotina, etapa, código ADO/SQL e GUID no log. Quando o processo é encerrado abruptamente, pode haver apenas o arquivo pendente. A primeira linha identifica o banco e a segunda guarda a chave.
3. Após restabelecer a conexão, use **Consultar venda [F9]** ou reabra o PDV. A procedure de reconciliação aguarda a trava da venda. Se não existir registro, encerra a chave para recusar envios tardios. Não reenvia os dados.
4. Para investigação autorizada, vincule `@Chave` como `uniqueidentifier` à consulta abaixo na base de origem. Execute também [a conciliação](../banco-de-dados/diagnostico/Conciliar.sql).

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

Confira a instância e o nome do banco em `sev.ini`, serviço, driver x86, certificado, versão do esquema e permissão de execução. Se a causa for base 006, mantenha os operadores na instalação anterior até concluir a [atualização](#atualizacao). Valide o esquema e o painel antes de liberar o PDV.

<a id="testes"></a>

## 🧪 Testes automatizados

O [script de integração](../banco-de-dados/testes/Executar-Testes.ps1) usa uma base `SEV_TESTES_<GUID>` com dados fictícios. A opção interna `-BaseTeste12` instala até 006 antes da atualização. Os [testes de serviço](../banco-de-dados/testes/TestarValidacoesServico.sql) criam uma sessão por tentativa, conferem os erros de nome, preço e duração e desfazem a transação.

### Modo padrão

```powershell
.\banco-de-dados\testes\Executar-Testes.ps1 -Servidor '.\SQLEXPRESS'
```

Aplica a 007 em uma transação e valida regras de operação, autorização, concorrência e recuperação. Uma falha interrompe a execução. O bloco `finally` remove a base criada. Para inspecioná-la no SSMS, use `-ConservarBanco` e planeje a remoção posterior.

### Atualização, restauração e medição

```powershell
.\banco-de-dados\testes\Executar-Testes.ps1 `
    -Servidor '.\SQLEXPRESS' `
    -EnsaiarAtualizacao `
    -MedirConsultas
```

| Opção | O que acrescenta |
|---|---|
| `-EnsaiarAtualizacao` | Executa o atualizador com backup, testa a reexecução e restaura em `SEV_RESTAURACAO_<GUID>`. A cópia é removida ao final. O arquivo de backup fica no servidor para limpeza controlada. |
| `-MedirConsultas` | Ativa o Query Store apenas na base de teste e resume consultas de painel e paginação. Usa `STRING_AGG` e requer SQL Server 2017 ou superior. |

A suíte confere duas vendas finalizadas no total de R$ 50,00, uma com pagamento dividido. Após o cancelamento, resta o serviço de R$ 15,00. O relatório usa a data do servidor. Se o ensaio atravessar a meia-noite, confira as datas antes de interpretar divergências. A auditoria precisa mostrar os nomes anterior e novo na mesma alteração de categoria.

<a id="resultados"></a>

## ✅ SEV 1.3 · Resultados registrados em 29/12/2026

O modo padrão passou em **45 verificações** e o completo em **47**. Os modos compartilham cenários. A execução completa terminou com `INTEGRAÇÃO SQL CONCLUÍDA`. As bases temporárias foram removidas. A compilação e os ensaios do executável foram realizados separadamente da suíte SQL.

| Verificação | Evidência da revisão |
|---|---|
| Fontes | 13 formulários e 6 módulos referenciados. Os 13 arquivos FRX conferem com a versão anterior à organização. |
| VB6 | O compilador gerou o executável 1.3 com código 0. Um ensaio temporário no VB6 comparou 19 entradas de preço com a versão anterior e verificou a seleção de dois registros, um código ausente e uma lista vazia. |
| Instalação nova | O instalador preparou uma base vazia até 007. O executável criou o administrador fictício, abriu o painel e registrou uma sessão nessa base. |
| Atualização | Base 006 com dados fictícios, backup verificado, aplicação e reexecução de 007, restauração independente com verificação de integridade e saldo preservado. |
| Operações | Venda mista de R$ 35, troco de R$ 30 no cenário de pagamento dividido, serviço sem baixa, estoque insuficiente, cancelamento, estorno, fechamento, autorização, auditoria e paginação passaram. |
| Concorrência e diagnóstico | A reconciliação aguardou a transação e recuperou a venda. A repetição não duplicou a venda. As consultas de estrutura, vendas e conciliação executaram na base temporária. |

<a id="pendencias"></a>

## 📋 Verificações manuais pendentes

Na etapa mais recente, o ensaio do aplicativo cobriu o primeiro acesso e a abertura do painel. Para concluir a revisão da interface e dos fluxos após a refatoração, use uma cópia isolada.

- [ ] Conferir as 13 telas em janela normal e maximizada, nas escalas de 100%, 125% e 150%. Verificar marca, foco, tabulação, Esc, descarte, barra de tarefas, Alt+Tab e outros monitores.
- [ ] Revalidar o acesso de usuários existentes, a exibição da senha, os perfis, os cinco cadastros comerciais, usuários, configurações, diagnóstico e painel sem movimento.
- [ ] Conferir caixa, previsão de estoque, pesquisa, [atalhos por tela](GUIA_DO_USUARIO.md#interface-e-teclado), venda mista, pagamentos parciais, troco, estorno, detalhes da venda e CSV.
- [ ] Simular encerramento antes e depois do `COMMIT`. Retomar com o mesmo usuário e conferir uma única venda por chave. Ensaiar separadamente o retorno à versão anterior.

## 🗂️ Evidências históricas

### Ensaios anteriores da versão 1.3

- **Instalação** — Base nova com 19 tabelas, 48 procedimentos, 5 gatilhos, 1 visão e zero usuários. O PDV bloqueou a finalização sem caixa. O ensaio de restauração com `DBCC CHECKDB` preservou o saldo. Uma conexão ociosa que impedia remover a cópia foi corrigida.
- **Interface** — Foram conferidos o atalho, a configuração local, a visibilidade da senha, o painel e o diagnóstico. Houve inspeção de capturas das 13 telas. Nas 11 janelas secundárias, foram verificados Esc, limites e sobreposições em janela normal e maximizada. Em Categorias, recusar o descarte manteve a edição. O ambiente visual registrado foi de 2.560 × 1.440 a 100%. Os recursos incluíam ícones de 16, 32 e 48 pixels.
- **Interrupção da venda** — Em uma base descartável com pasta de pendências isolada, pausas temporárias permitiram encerrar o processo antes da transação e depois do `COMMIT`, antes da resposta. Ao reabrir, a primeira chave foi encerrada sem venda e a segunda recuperou uma única venda. As pausas foram removidas.

### Validação de 18/09/2026

Os ensaios usaram `SEV_QA_20260918` e `SEV_RESTAURACAO_QA_20260918`. Nenhum cadastro fictício foi gravado no `SEV_DB` principal. Naquela versão, a verificação de integridade da base principal passou com 17 tabelas, 45 procedimentos e 5 gatilhos. A tela de acesso abriu sem usuários ou vendas cadastrados.

| Área | Evidência histórica |
|---|---|
| Cliente | Compilação, acesso ADO de 32 bits, parâmetros opcionais e registros desconectados. A derivação PBKDF2 do VB6 coincidiu com o resultado de `hashlib` do Python. |
| Interface | Abertura das telas comerciais e administrativas, edição com `rowversion`, pesquisa por código de barras e inspeção do painel e do PDV no VB6. |
| Venda | Eventos do VB6 transmitiram XML como `NVARCHAR(MAX)`. Produto de R$ 20,00 e serviço de R$ 15,00, com dinheiro e Pix. Só o produto teve baixa. Repetição, cancelamento, troco e estorno foram conferidos. |
| Concorrência | Duas vendas disputaram a última unidade em caixas distintos. Uma foi aceita, a outra recusada e o saldo terminou em zero. |
| Caixa e permissões | Suprimento, sangria e rejeição de retirada excessiva. Fechamento com diferença proposital de −R$ 1,00 e com diferença zero no VB6. O vendedor teve ações administrativas recusadas e a sessão encerrada perdeu acesso. |
| Recuperação | Backup criado no VB6, verificado e restaurado em outra base. `DBCC CHECKDB` terminou sem erro. |

### Amostras históricas de desempenho

Medição local com `SET STATISTICS XML ON` em tabela temporária de sessão no tempdb, chave primária agrupada em ProdutoID, 10.000 produtos ativos com nomes de Produto 0000 a Produto 9999, sem índice em Nome. Ordenação por Nome e ProdutoID.

| Consulta | Retorno | Linhas lidas na varredura | Leituras lógicas da varredura |
|---|---:|---:|---:|
| TOP (500) com CHARINDEX de 99 no nome | 280 | 10.000 | 65 |
| TOP (1000) sem filtro textual | 1.000 | 10.000 | 65 |
| OFFSET 9000 e FETCH NEXT 500 | 500 | 10.000 | 65 |

Todos os planos incluíram Clustered Index Scan e Sort. A amostra simplificada não representa a distribuição real, outras colunas nem a carga de gravações. Nenhum índice de desempenho foi adicionado. Antes de propor um índice, reproduza a carga em uma base representativa e compare leituras, CPU, tempo e custo de manutenção.

Em coleta separada com Query Store na base descartável do script de testes, a consulta diária do painel sem vendas teve uma execução de 76 microssegundos e zero leituras lógicas. A consulta paginada de vendas teve duas execuções, uma linha por página, cinco leituras lógicas e 178 microssegundos em média. São amostras pequenas, sem comparação de ganho ou extrapolação de carga.

## ⚠️ Limites da validação

Não houve operação comercial em produção, teste prolongado de carga, simulação de falta de energia ou falha de disco, nem revisão independente de segurança. Os ensaios com dados fictícios não comprovam integração bancária, emissão fiscal ou compatibilidade com periféricos.

O Smart App Control bloqueou uma compilação de teste anterior. A validação prosseguiu dentro do VB6 sem alterar as proteções do Windows. A execução de novos binários depende das políticas de confiança e assinatura da máquina. Se a política bloquear um script, solicite apoio ao administrador.

## 🤝 Contribuição

Use uma ramificação curta por mudança. Preserve Windows-1252 e CRLF nos fontes VB6, UTF-8 nos documentos e scripts SQL e os recursos binários do designer. Faça commits por responsabilidade e guarde configurações, dados, backups, credenciais e executáveis fora do Git.

Para alterar o banco, acrescente uma migração, confira as dependências dos procedimentos, atualize o inventário e teste a instalação e a atualização em cópias descartáveis. Para alterar a interface, compile, valide os eventos e confira as telas em janela normal e maximizada, com teclado e escalas de exibição diferentes.
