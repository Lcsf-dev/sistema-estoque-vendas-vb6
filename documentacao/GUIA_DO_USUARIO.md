# 👤 Guia do usuário · SEV 1.3

[Início](../README.md) · [Perfis](#perfis) · [Caixa](#caixa) · [Venda](#venda) · [Falhas](#falhas) · [Atalhos](#interface-e-teclado)

## 🚀 Primeiro acesso

1. Abra o atalho **SEV 1.3** e confira o estado da conexão.
2. Em uma base sem usuários, informe nome, usuário e senha de **8 a 128 caracteres**. Confirme a senha e selecione **Criar administrador**. Não há senha padrão.
3. Em **Configurações e backup**, informe o estabelecimento e defina os limites de desconto por perfil. A configuração inicial usa desconto máximo zero e desabilita o estoque negativo.
4. Cadastre categorias e fornecedores antes dos produtos. Inclua os serviços e clientes.
5. Em **Entrada / ajuste de estoque**, registre a quantidade inicial de cada produto e o motivo. Abra o caixa antes de vender.

O painel mostra os últimos sete dias e as vendas recentes. Se houver falha, abra **Diagnóstico** e anote o horário e a versão da estrutura do banco para o suporte.

<a id="perfis"></a>

## 🔐 Perfis e permissões

| Perfil | Acesso |
|---|---|
| Administrador | Todos os módulos, inclusive usuários, configurações e backup |
| Gerente | Cadastros comerciais, estoque, caixa, vendas, cancelamento e consultas |
| Vendedor | Vendas, operações no próprio caixa e consultas permitidas. Sem edição dos cadastros, ajustes de estoque ou acesso à auditoria |

Cada caixa pertence ao usuário que o abriu. Gerentes e administradores podem intervir. O SQL Server valida a sessão e as permissões da operação. Os privilégios administrativos do servidor são independentes dos perfis do SEV.

## 🗂️ Cadastros e estoque

- **Editar** — Selecione o registro na lista. Se outro operador já tiver alterado a versão, pesquise novamente e confira os dados antes de salvar.
- **Incluir** — Use **Novo** ou, em Serviços, **Limpar**. A inativação preserva o histórico e permite reativar o registro.
- **Pesquisar** — As pesquisas comerciais e listas auxiliares de clientes, categorias e fornecedores retornam até 500 registros. Refine a busca quando necessário.
- **Ajustar estoque** — Selecione o produto, escolha entrada ou saída, informe uma quantidade inteira positiva e justifique o movimento. Confira o saldo previsto antes de gravar. Serviços não movimentam estoque.

<a id="caixa"></a>

## 💵 Movimentar o caixa

1. Em **Abrir / movimentar / fechar caixa**, selecione o terminal e informe o dinheiro inicial.
2. Para acrescentar dinheiro, escolha **Suprimento**. Para retirar, escolha **Sangria**. Informe o valor e o motivo, confirme o lançamento e atualize o resumo.
3. No fechamento, conte o dinheiro físico separadamente de Pix e cartões. Informe a quantia contada e confira a diferença em relação ao saldo esperado antes de encerrar o turno.

<a id="venda"></a>

## 🛒 Venda no PDV

1. No painel, use **Nova venda** ou **F9**. Escolha o caixa e, se necessário, o cliente.
2. Escolha produto ou serviço. Pesquise pelo nome ou, para produtos, pelo código de barras. Um leitor que emula o teclado pode preencher o campo de busca. **Enter** pesquisa nesse campo.
3. Selecione o resultado, informe a quantidade inteira e clique em **Adicionar**. O carrinho admite até 200 linhas. Aplique o desconto dentro do limite do perfil.
4. Adicione até 20 pagamentos. A soma dos valores aplicados precisa coincidir com o total da venda.
5. Confira o total, selecione **Finalizar venda** e confirme. Depois de receber a confirmação, use **Nova venda** para o próximo atendimento.

**Exemplo de troco** — Em uma venda de R$ 35,00 paga com uma nota de R$ 50,00, informe R$ 35,00 em **Valor do pagamento** e R$ 50,00 em **Valor recebido**. O troco é R$ 15,00. Para Pix e cartões, o sistema usa o valor aplicado como recebido. Confira o recebimento no meio de pagamento antes de registrá-lo.

<a id="falhas"></a>

## 🔄 Se a confirmação da venda falhar

**Não refaça a cobrança enquanto houver dúvida.** Use **Consultar venda [F9]** ou reabra o PDV com o mesmo usuário, na mesma estação, perfil do Windows e banco. A consulta verifica a tentativa anterior pela chave gravada. Fechar a tela com **Esc** preserva a pendência.

| Resultado | Como proceder |
|---|---|
| Venda localizada | Confira o número e a situação no histórico. Se estiver cancelada, confira o estorno. |
| Tentativa encerrada sem venda | Revise os itens e pagamentos antes de confirmar uma nova tentativa. Ao sair do programa, o carrinho é perdido. |
| Consulta indisponível | Mantenha a pendência e siga a [triagem de suporte](MANUTENCAO_E_TESTES.md#suporte). |

O servidor recalcula os preços. Se houver rejeição por divergência, confira o histórico e o cadastro antes de remontar o carrinho.

## 📊 Histórico, relatórios e cancelamento

- Escolha o tipo e o período e pressione **F3**. Pesquise novamente ao mudar os filtros. Vendas, estoque, caixa e auditoria exibem até 1.000 linhas por página. Evite lançamentos simultâneos ao comparar páginas.
- Selecione uma venda e clique em **Ver itens / pagamentos**. O CSV contém os valores completos da página atual. Para totais do período, escolha **RESUMO**.
- Para cancelar, informe o código interno da venda, escolha um caixa aberto e descreva o motivo. É preciso saldo para o estorno em dinheiro. O sistema repõe os produtos e registra os movimentos inversos. A devolução de Pix e cartão é externa.

<a id="interface-e-teclado"></a>

## ⌨️ Atalhos por tela

Use as teclas de função sem modificadores. O comando precisa estar habilitado. No PDV, a finalização exige caixa selecionado, itens no carrinho e pagamentos que somem o total.

| Tela ou situação | Tecla | Ação |
|---|---|---|
| Painel | **F9** | Abre o PDV pelo botão **Nova venda** |
| PDV com **Finalizar venda** | **F9** | Solicita confirmação da venda |
| PDV com **Consultar venda** | **F9** | Consulta a tentativa pendente sem reenviar a venda |
| Demais telas | **F9** | Sem ação atribuída |
| Categorias, clientes, fornecedores, produtos e serviços | **F2**, **F3**, **F4** | Salvar, pesquisar e iniciar cadastro. Em Serviços, F4 aciona **Limpar** |
| Usuários | **F2**, **F4** | Salvar e iniciar cadastro |
| Configurações e backup | **F2** | Salvar configurações |
| Estoque e histórico | **F3** | Pesquisar |
| PDV | **F3**, **F4** | Pesquisar e adicionar item |
| Painel | **Esc** | Ocultar o diagnóstico |
| Janelas secundárias | **Esc** | Solicitar fechamento, com confirmação de descarte quando aplicável |
| Campos | **Tab** | Avançar o foco |

Maximize a janela para ampliar as listas. O PDV usa uma área mínima aproximada de 1.120 × 800 pixels lógicos. Consulte as [escalas de exibição pendentes de validação](MANUTENCAO_E_TESTES.md#pendencias).

## 💾 Backup e limites de uso

Em **Configurações e backup**, selecione **Criar e verificar backup**. Anote o caminho exibido no servidor e guarde uma cópia protegida em outro dispositivo. A [restauração para conferência](MANUTENCAO_E_TESTES.md#recuperacao) cria uma base separada. Substituir a principal exige confirmação explícita e backup preventivo.

O SEV foi validado com dados fictícios. Emissão de NFC-e, impressão de comprovantes, processamento bancário e ordens de serviço ficam fora do escopo. Confira o fluxo da loja antes de usar dados reais.
