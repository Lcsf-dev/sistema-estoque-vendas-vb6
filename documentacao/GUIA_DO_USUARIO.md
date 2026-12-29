# Guia do usuário · SEV 1.3

[Início](../README.md) · [Perfis](#perfis) · [Teclado](#interface-e-teclado)

## Começar

1. Abra o atalho **SEV 1.3** e confira o estado da conexão.
2. No primeiro acesso, informe seu nome, um nome de usuário e uma senha de **8 a 128 caracteres**. Confirme a senha e clique em **Criar administrador**. Não existe senha padrão.
3. Em **Configurações e backup**, informe o nome do estabelecimento e os limites de desconto dos perfis. Os limites iniciais são zero. Estoque negativo fica desabilitado.
4. Cadastre categorias e fornecedores. Depois produtos, serviços e clientes.
5. Em **Entrada / ajuste de estoque**, registre a quantidade inicial de cada produto, com motivo. Serviços não têm estoque.
6. Em **Abrir / movimentar / fechar caixa**, selecione o terminal principal e informe o dinheiro inicial.
7. Em **PDV**, escolha produto ou serviço, pesquise por nome ou código de barras, selecione o resultado, informe a quantidade e clique em **Adicionar**.
8. Informe os pagamentos. **Valor do pagamento (R$)** é o valor aplicado ao total; **Valor recebido** é o dinheiro entregue. Em uma venda de R$ 35,00 paga com R$ 50,00 em dinheiro, o troco é R$ 15,00. Em PIX/cartão o recebido é preenchido pelo sistema com o valor do pagamento.
9. Clique em **Finalizar venda**. Após a confirmação, use **Nova venda**.
10. Ao encerrar o dia, confira fisicamente o dinheiro e feche o caixa. A tela informa a diferença entre o saldo esperado e o contado.

## Painel e navegação

O painel mostra os indicadores dos últimos sete dias e as vendas recentes. Use os atalhos para abrir caixa, estoque, histórico ou PDV. Em caso de falha, teste a conexão e anote a versão da estrutura e o horário para o suporte.

## Uso dos cadastros

Clique em um registro da lista para editar; **Novo** (ou **Limpar**, em serviços) inicia outra inclusão. **Ativar / desativar** preserva o histórico. Se outro operador alterar o registro, a gravação é recusada e você deve pesquisar novamente.

Nas pesquisas são mostrados até 500 cadastros. Refine o texto para encontrar outros registros. As listas auxiliares de clientes/categorias/fornecedores também usam esse limite. Consultas operacionais detalhadas mostram até 1000 linhas. Os resumos e totais consideram o período completo. A exportação contém o resultado da consulta exibida. Quantidades são unidades inteiras. Venda fracionada não faz parte desta versão. O carrinho comporta 200 linhas e 20 pagamentos.

O leitor de código de barras pode preencher o campo de pesquisa como um teclado. Enter pesquisa. Selecione o resultado e clique em Adicionar. O sistema não cobra PIX nem cartão: registra uma operação cujo recebimento é conferido pelo operador.

## Movimentar o caixa

Para acrescentar dinheiro, escolha **Suprimento**. Para retirar, escolha **Sangria**. Informe valor e motivo, confirme o lançamento e atualize o resumo. Confira o dinheiro físico separadamente de PIX e cartões. No fechamento, informe a quantia contada e investigue diferenças antes de encerrar o turno.

## Perfis

| Perfil | Permissões |
|---|---|
| Administrador | Todos os módulos, usuários, configurações e backup |
| Gerente | Cadastros, estoque, caixa, vendas, cancelamento e consultas |
| Vendedor | Vendas, seu caixa e consultas permitidas. Sem alteração de cadastros, usuários ou configurações |

O limite de desconto é configurado por perfil. Cada caixa pertence ao usuário que o abriu. Gerente/administrador pode intervir. O SQL Server valida a sessão e as permissões nas procedures. Administradores do Windows/SQL Server continuam tendo acesso administrativo direto ao banco. Os perfis do aplicativo não substituem essas permissões.

## Recuperação de falhas

- Após falha, use **Consultar venda [F9]** ou reabra o PDV com o mesmo usuário para consultar a tentativa. Se já existir venda, não repita. Se não houver registro, confira os dados e confirme uma nova tentativa. ESC preserva a pendência.
- Se fechar o programa ou iniciar outra venda, consulte primeiro o histórico para confirmar o resultado. O carrinho não é persistido após encerrar o programa.
- Uma rejeição por preço atualizado exige conferir o cadastro e iniciar novamente o carrinho, após consultar o histórico. Os preços são recalculados no servidor.
- Para cancelar, use **Histórico**, informe o código interno da venda, escolha um caixa aberto e descreva o motivo. A devolução real de PIX/cartão é feita externamente. O caixa precisa ter dinheiro para a parte em espécie.

## Backup e restauração

Crie o backup em **Configurações e backup**. O caminho aparece na tela. A pasta padrão pertence ao serviço SQL Server. Guarde cópias em outro dispositivo com as permissões necessárias. Um backup somente no mesmo disco não protege contra falha do disco.

Veja [como recuperar a base](MANUTENCAO_E_TESTES.md#recuperacao). A restauração normalmente cria um banco separado para conferência. Substituir o principal exige confirmação explícita e backup preventivo.

## Limites do escopo

Sem emissão fiscal, NFC-e, impressão, TEF, API bancária, PIX real, integração externa ou ordem de serviço. Os valores registrados dependem da conferência do operador. A versão foi validada com dados fictícios em banco separado. Confira o fluxo operacional da sua loja antes de iniciar registros reais.

## Interface e teclado

Maximize a janela para ampliar a área das listas e campos. O painel aumenta fontes e espaçamentos com limite. Os controles continuam nativos do VB6. F2 salva cadastros, F3 pesquisa, F4 inicia novo cadastro ou adiciona item no PDV. F9 abre o PDV no painel e finaliza a venda dentro do PDV, mantendo a confirmação existente. Tab percorre os campos. ESC fecha a janela secundária e pede confirmação para descartar edições. A troca de cadastro também protege campos alterados.

Em Histórico, escolha o tipo de consulta e o período e pressione F3. Vendas, estoque, caixa e auditoria exibem até 1.000 linhas por página. O CSV exporta a página atual com os valores completos. Ao alterar filtros, pesquise novamente. Selecione uma venda e clique em Ver itens / pagamentos para conferir a composição. Para totais do período todo, escolha RESUMO. Use um intervalo sem lançamentos simultâneos ao comparar páginas.

O visual foi avaliado em 2560 × 1440 com escala de 100%. Outras escalas de DPI e monitores não foram verificadas. O PDV utiliza uma janela mínima de aproximadamente 1120 × 800 pixels lógicos para preservar a legibilidade.
