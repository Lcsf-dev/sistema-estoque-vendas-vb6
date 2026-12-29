# Sustentação do SEV 1.3

## Triagem

Anote horário, estação, tela, versão, ação e resultado esperado. No painel, abra Diagnóstico. O tempo medido inclui conexão, preparação ADO e consulta. Administradores podem abrir a pasta de suporte. O log `%LOCALAPPDATA%\SEV\suporte.log` gira ao atingir 1 MiB e conserva uma cópia. A escrita é de melhor esforço. O acesso direto à pasta depende das permissões do perfil Windows. Não encaminhe arquivos de pendência, tokens, senhas, dados pessoais ou backups em chamados públicos.

## Chamado simulado 1 — conexão perdida ao finalizar

1. Pare a venda e mantenha o mesmo usuário, estação, perfil Windows e banco. Não exclua `venda_<id>.pendente`. Não refaça o pedido em outro terminal.
2. Compare horário, rotina, etapa, código ADO/SQL e GUID no log. Quando o processo é encerrado abruptamente, pode haver apenas o arquivo pendente. A primeira linha identifica o banco e a segunda guarda a chave.
3. Após restabelecer a conexão, use Finalizar ou reabra o PDV. A procedure de reconciliação aguarda a trava da venda. Se não existir registro, encerra a chave para recusar envios tardios. Não reenvia os dados.
4. Para investigação autorizada, vincule `@Chave` como uniqueidentifier à consulta abaixo na base de origem. Execute também [a conciliação](../banco-de-dados/diagnostico/002_Conciliar.sql).

```sql
SELECT VendaID, NumeroVenda, Status, TotalVenda,
       COUNT(*) OVER () AS RegistrosDaChave
FROM dbo.Vendas
WHERE ChaveOperacao = @Chave;
```

Um registro finalizado e pagamentos conciliados são compatíveis com perda da confirmação após commit. Informe o número ao operador e não repita a venda. Uma venda cancelada requer conferência do estorno. Zero linhas na consulta isolada não descarta processamento em andamento. Aguarde a reconciliação do PDV. Só após a indicação de ausência confira ou redigite o carrinho e confirme nova operação. O índice único protege a mesma chave, não uma venda redigitada com outra chave.

## Chamado simulado 2 — divergência de estoque

Execute a conciliação sem lançamentos concorrentes. Use venda, produto e origem para conferir itens, saída e retorno. Diferencie serviços de produtos. Verifique o histórico e o motivo do cancelamento. Investigue lançamentos externos antes de concluir a causa. Se confirmada uma inconsistência, preserve evidências e exija autorização, backup verificado, transação e registro da correção. Reexecute a conferência e valide os saldos. O diagnóstico não altera registros.

## Chamado simulado 3 — falha ao abrir o painel

Confira a instância e o nome do banco em `sev.ini`, serviço, driver x86, certificado, versão do schema e permissão de execução. Se a causa for base 006, mantenha os operadores na instalação anterior até concluir a [atualização](ATUALIZACAO.md). Valide o schema e o painel antes de liberar o PDV.
